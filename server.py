"""
server.py — Serveur Flask qui fait le pont entre msurvey_agent_tso.html et agent0.py
======================================================================================
Lance avec :  python server.py
L'interface HTML est alors disponible sur http://localhost:5000

Endpoints :
  GET  /                          → sert msurvey_agent_tso.html
  POST /api/load                  → charge l'Excel, retourne la liste des tickets + décisions
  POST /api/run/<ref>             → lance fill_msurvey() sur UN ticket (streaming logs SSE)
  GET  /api/status                → état courant de l'agent (idle / running / done)
"""

import json
import os
import queue
import threading
import time
from pathlib import Path

from flask import Flask, Response, jsonify, render_template_file, request, send_file
from flask_cors import CORS

# ── Import du moteur agent ────────────────────────────────────────────────────
# agent0.py doit être dans le même répertoire que server.py
import sys
sys.path.insert(0, str(Path(__file__).parent))
import agent0 as agent

app = Flask(__name__, static_folder=".", template_folder=".")
CORS(app)  # autorise les requêtes cross-origin depuis le HTML ouvert en file://

# ── État global de l'agent ────────────────────────────────────────────────────
_state = {
    "status": "idle",          # idle | running | done | error
    "message": "En attente",
    "tickets": [],             # liste de dicts sérialisés des TicketData
    "excel_path": None,
}
_log_queue: queue.Queue = queue.Queue()
_playwright_thread: threading.Thread | None = None


# ─────────────────────────────────────────────────────────────────────────────
# Helpers
# ─────────────────────────────────────────────────────────────────────────────

def ticket_to_dict(t: agent.TicketData) -> dict:
    """Convertit un TicketData en dict JSON-sérialisable pour le frontend."""
    return {
        "ref":         t.ref_support,
        "eds":         t.eds_actif,
        "supporte":    t.ticket_supporte,
        "tiers":       t.ref_tiers,
        "oi_age":      t.oi_activation_days,
        "last_action": t.last_action_date.strftime("%d/%m/%Y") if t.last_action_date else "—",
        "last_action_days": t.last_action_days,
        "dpr":         bool(t.dpr),
        "dpr_val":     t.dpr or "",
        "dpr_depasse": t.dpr_depasse_days,
        "cs_attente":  t.cs_sortant_days > 0,
        "cs_days":     t.cs_sortant_days,
        "is_derco":    t.is_derco,
        "is_sfr":      t.is_sfr_xp_fibre,
        "has_sav3":    t.has_sav3,
        "ticket_clos": t.ticket_supporte_clos,
        "motif":       t.motif,
        "motif_label": t.motif_label,
        "sub_motif":   t.sub_motif,
        "message":     t.message,
        "goeland_days": t.last_goeland_days,
        "dernier_oi":  t.dernier_commentaire_oi[:200] if t.dernier_commentaire_oi else "",
    }


def _push_log(msg: str, cls: str = "log-read"):
    """Pousse un message de log dans la queue SSE."""
    _log_queue.put(json.dumps({"msg": msg, "cls": cls}))


# ─────────────────────────────────────────────────────────────────────────────
# Routes
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    """Sert le fichier HTML principal."""
    html_path = Path(__file__).parent / "msurvey_agent_tso.html"
    if html_path.exists():
        return send_file(str(html_path))
    return "msurvey_agent_tso.html introuvable — placez-le dans le même répertoire que server.py", 404


@app.route("/api/load", methods=["POST"])
def api_load():
    """
    Reçoit le fichier Excel (multipart/form-data, champ 'excel'),
    le parse avec agent0.load_excel() + decide(), et retourne les tickets.
    
    Exemple fetch côté HTML :
        const fd = new FormData();
        fd.append('excel', fileInput.files[0]);
        const res = await fetch('/api/load', { method: 'POST', body: fd });
        const { tickets } = await res.json();
    """
    if "excel" not in request.files:
        return jsonify({"error": "Champ 'excel' manquant"}), 400

    file = request.files["excel"]
    if not file.filename.endswith((".xlsx", ".xls")):
        return jsonify({"error": "Format non supporté — utilisez .xlsx ou .xls"}), 400

    # Sauvegarde temporaire
    tmp_path = Path("/tmp") / file.filename
    file.save(str(tmp_path))
    _state["excel_path"] = str(tmp_path)

    try:
        tickets = agent.load_excel(str(tmp_path))
        for t in tickets:
            agent.decide(t)
        _state["tickets"] = tickets
        return jsonify({
            "ok": True,
            "count": len(tickets),
            "tickets": [ticket_to_dict(t) for t in tickets],
        })
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/run/<ref>", methods=["POST"])
def api_run(ref: str):
    """
    Lance fill_msurvey() pour le ticket identifié par <ref> dans un thread séparé.
    Les logs sont streamés via SSE sur /api/logs.
    
    Body JSON optionnel :
        { "headless": true }   # lancer le navigateur sans interface graphique
    """
    global _playwright_thread

    if _state["status"] == "running":
        return jsonify({"error": "Agent déjà en cours d'exécution"}), 409

    # Trouver le ticket dans l'état courant
    ticket = next((t for t in _state["tickets"] if t.ref_support == ref), None)
    if ticket is None:
        return jsonify({"error": f"Ticket {ref!r} introuvable — avez-vous chargé l'Excel ?"}), 404

    if ticket.motif == 0:
        return jsonify({"error": f"Motif 0 — escalade non applicable : {ticket.motif_label}"}), 400

    body = request.get_json(silent=True) or {}
    headless = body.get("headless", False)

    def _run():
        _state["status"] = "running"
        _state["message"] = f"Traitement {ref}…"
        _push_log(f"🚀 Démarrage agent pour {ref}", "log-nav")
        try:
            from playwright.sync_api import sync_playwright
            with sync_playwright() as pw:
                browser = pw.chromium.launch(
                    headless=headless,
                    slow_mo=80,
                    args=["--window-size=1280,900"],
                )
                ctx  = browser.new_context(viewport={"width": 1280, "height": 900})
                page = ctx.new_page()
                _push_log(f"🌐 Navigation vers MSURVEY…", "log-nav")
                agent.fill_msurvey(page, ticket)
                _push_log(f"✅ Formulaire rempli — {ref} / Motif {ticket.motif}", "log-done")
                _state["status"] = "done"
                _state["message"] = f"Formulaire prêt — {ref}"
                time.sleep(30)   # laisser l'opérateur vérifier avant fermeture
                browser.close()
        except Exception as e:
            _push_log(f"❌ Erreur : {e}", "log-fill")
            _state["status"] = "error"
            _state["message"] = str(e)

    _playwright_thread = threading.Thread(target=_run, daemon=True)
    _playwright_thread.start()
    return jsonify({"ok": True, "ref": ref, "motif": ticket.motif})


@app.route("/api/status")
def api_status():
    """Retourne l'état courant de l'agent."""
    return jsonify({
        "status":  _state["status"],
        "message": _state["message"],
    })


@app.route("/api/logs")
def api_logs():
    """
    SSE — Server-Sent Events.
    Le HTML écoute sur cette route pour recevoir les logs en temps réel.
    
    Exemple côté HTML :
        const es = new EventSource('/api/logs');
        es.onmessage = e => { const d = JSON.parse(e.data); appendLog(d.msg, d.cls); };
    """
    def _stream():
        while True:
            try:
                item = _log_queue.get(timeout=25)
                yield f"data: {item}\n\n"
            except queue.Empty:
                yield "data: {\"msg\":\"\",\"cls\":\"ping\"}\n\n"  # keep-alive

    return Response(
        _stream(),
        mimetype="text/event-stream",
        headers={
            "Cache-Control": "no-cache",
            "X-Accel-Buffering": "no",
        },
    )


@app.route("/api/decide", methods=["POST"])
def api_decide():
    """
    Applique uniquement le moteur de décision (sans Playwright) sur un dict ticket.
    Utile pour pré-visualiser la décision depuis le HTML sans relancer l'Excel.
    
    Body JSON : les champs d'un TicketData (cf ticket_to_dict).
    """
    body = request.get_json(silent=True) or {}
    t = agent.TicketData(
        ref_support           = body.get("ref", ""),
        eds_actif             = body.get("eds", ""),
        ticket_supporte       = body.get("supporte", ""),
        ref_tiers             = body.get("tiers", ""),
        oi_activation_days    = int(body.get("oi_age", 0)),
        last_action_days      = int(body.get("last_action_days", 0)),
        dpr                   = body.get("dpr_val") or None,
        dpr_depasse_days      = int(body.get("dpr_depasse", 0)),
        cs_sortant_days       = int(body.get("cs_days", 0)),
        last_goeland_days     = int(body.get("goeland_days", 0)),
        is_derco              = bool(body.get("is_derco", False)),
        is_sfr_xp_fibre       = bool(body.get("is_sfr", False)),
        has_sav3              = bool(body.get("has_sav3", False)),
        ticket_supporte_clos  = bool(body.get("ticket_clos", False)),
    )
    agent.decide(t)
    return jsonify(ticket_to_dict(t))


# ─────────────────────────────────────────────────────────────────────────────
# Lancement
# ─────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    print("=" * 60)
    print("  MSURVEY Agent — Serveur Flask")
    print("  Interface : http://localhost:5000")
    print("=" * 60)
    app.run(host="0.0.0.0", port=5000, debug=False, threaded=True)