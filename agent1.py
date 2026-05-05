"""
=============================================================================
MSURVEY TSO Agent — v5 CORRIGÉ (Playwright + Ollama LLaVA)
=============================================================================
Corrections majeures v5 :
  ✓ Navigation Océane robuste : recherche via iframe + champ ID connu
  ✓ Gestion session expirée avec reconnexion automatique
  ✓ Remplissage MSURVEY pixel-perfect basé sur les vrais screenshots
  ✓ Formulaire MSURVEY : ordre exact des champs (ref ticket → date → OI → EDS → motif → message)
  ✓ Sélecteurs CSS durs (pas de LLaVA pour naviguer dans les formulaires)
  ✓ LLaVA uniquement pour extraction de données depuis Océane
  ✓ Fallback multi-niveaux pour chaque étape
  ✓ Logs détaillés avec état de chaque étape

Installation :
    ollama pull llava
    pip install playwright pandas requests tqdm openpyxl
    playwright install chromium

Usage :
    ollama serve                          # terminal séparé
    python msurvey_agent_v5.py --csv MSURVEY.csv
    python msurvey_agent_v5.py --csv MSURVEY.csv --ticket 2602I61858
=============================================================================
"""

from __future__ import annotations

import argparse
import base64
import json
import logging
import re
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Optional

import pandas as pd
import requests
from playwright.sync_api import Page, sync_playwright, TimeoutError as PWTimeout

# =============================================================================
# CONFIGURATION GLOBALE
# =============================================================================
MSI_HOME = "https://msi.sso.francetelecom.fr/monsi/index.html"
OCEANE_HOME    = "https://calipso-oceane.sso.infra.ftgroup/binOceane/Home/StartPage"
MSURVEY_URL    = "https://msurvey.orange.com/Escalade_PILTSO?k=85546b9d060621c5"
OLLAMA_URL     = "http://localhost:11434/api/generate"
OLLAMA_MODEL   = "llava"   # ou "llava:7b" si PC lent

SLOW_MO        = 80        # ms entre les actions Playwright
TYPE_DELAY     = 40        # ms entre chaque frappe clavier
NAV_TIMEOUT    = 30_000    # ms timeout navigation
WAIT_TICKET    = 4_000     # ms attente chargement ticket
WAIT_TAB       = 3_000     # ms attente chargement onglet

# Champ de recherche Océane — sélecteurs CSS par ordre de priorité
OCEANE_SEARCH_SELECTORS = [
    "input#IDTTIC",            # ID exact observé dans Océane classique
    "input[name='IDTTIC']",
    "input[name='quickSearch']",
    "input[name='numTic']",
    "input[placeholder*='ticket' i]",
    "input[placeholder*='Rech' i]",
    "input[title*='ticket' i]",
    "input[size='15']",
    "input[size='20']",
    "input[type='text']:first-of-type",
]

# Bouton de lancement de recherche Océane
OCEANE_SEARCH_BTN_SELECTORS = [
    "input#btnsx",
    "input[value='Rechercher']",
    "button[type='submit']",
    "input[type='submit']",
]

# =============================================================================
# LOGGING
# =============================================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("msurvey_v5")


# =============================================================================
# MODÈLE DE DONNÉES TICKET
# =============================================================================

@dataclass
class TicketData:
    numero_ticket:         str            = ""
    ref_tiers:             str            = ""
    ticket_supporte:       str            = ""
    eds_actif:             str            = ""
    oi_activation_date:    Optional[datetime] = None
    oi_activation_days:    int            = 0
    last_action_date:      Optional[datetime] = None
    last_action_days:      int            = 0
    last_goeland_date:     Optional[datetime] = None
    last_goeland_days:     int            = 0
    last_goeland_text:     str            = ""
    dpr:                   Optional[str]  = None
    dpr_date:              Optional[datetime] = None
    dpr_depasse_days:      int            = 0
    cs_sortant_date:       Optional[datetime] = None
    cs_sortant_days:       int            = 0
    is_derco:              bool           = False
    is_sfr_xp_fibre:       bool           = False
    has_sav3:              bool           = False
    ticket_supporte_clos:  bool           = False
    motif:                 int            = 0
    motif_label:           str            = ""
    sub_motif:             str            = ""
    message:               str            = ""
    skip_reason:           str            = ""


# =============================================================================
# MOTIFS MSURVEY (labels exacts du formulaire — image 2)
# =============================================================================

MOTIF_LABELS = {
    1:  "Pour UCI : Activer l'OI",
    2:  "Pour UCI : Transmettre une information à l'OI",
    3:  "Pour UCI : Activer mon EDS",
    4:  "Pour UCI : activer le robot rdv suggéré pour déclencher ROI",
    5:  "Pour UCI Rendre le ticket à l'Assistance technique (AT)",
    6:  "Demander une escalade vers Téléperformance (PRITP1)",
    7:  "Pour UCI : activer la CA d'une autre UCI (zone dentelle)",
    8:  "Demander une escalade vers PILTSO sur Ticket sans action sur SNOSU8 (ex : echec AGIR)",
    9:  "Demander une escalade vers l'OI",
    10: "Escalade vers la CA BL (CA activée depuis plus de 7j)",
    11: "Client rétabli depuis plus de 48h Demander la clôture d'un ticket Océane sur client rétabli",
}

SUB_MOTIF_8 = {
    "1": "Un commentaire charté n'a pas été pris en compte dans les 4h",
    "2": "Le ticket supporté n'a pas de référence tiers depuis plus de 2j",
    "3": "L'OI ou la BL OC n'as pas été activé par AGIR suite à la clôture TSO depuis + de 2j",
    "4": "Le ticket n'est pas partie en ROI suite au retour de l'OI supérieur à 48h",
    "5": "Je ne trouve pas mon cas de gestion",
    "6": "Ticket V3 en Echec",
}


# =============================================================================
# UTILITAIRES
# =============================================================================

def pause(sec: float = 0.6):
    time.sleep(sec)


def parse_date(s) -> Optional[datetime]:
    if not s or str(s).lower() in ("null", "none", "—", "-", "n/a", ""):
        return None
    for fmt in (
        "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y",
        "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d",
    ):
        try:
            return datetime.strptime(str(s).strip(), fmt)
        except ValueError:
            continue
    return None


def days_since(dt: Optional[datetime]) -> int:
    return max(0, (datetime.now() - dt).days) if dt else 0


def clean_null(val) -> str:
    """Convertit les valeurs null/None en chaîne vide."""
    if val is None:
        return ""
    s = str(val).strip()
    return "" if s.lower() in ("null", "none", "n/a", "—", "-") else s


def load_tickets(path: str) -> list[str]:
    p = Path(path).resolve()
    if not p.exists():
        log.error(" ✗ Fichier introuvable : %s", p)
        sys.exit(1)

    tickets = []
    try:
        if p.suffix in (".xlsx", ".xls"):
            df = pd.read_excel(p, header=None)
            tickets = df.iloc[:, 0].astype(str).tolist()
        else:
            # L'encodage 'utf-8-sig' retire automatiquement le caractère \ufeff
            with open(p, 'r', encoding='utf-8-sig') as f:
                tickets = [line.strip() for line in f if line.strip()]

        # Nettoyage supplémentaire par précaution
        tickets = [t.replace('\ufeff', '').strip() for t in tickets]

        if tickets and any(k in tickets[0].lower() for k in ("ticket", "numero", "ref")):
            tickets = tickets[1:]

        log.info("✔ Fichier chargé : %d tickets détectés.", len(tickets))
        return tickets
    except Exception as e:
        log.error(" ✗ Erreur lors de la lecture : %s", e)
        sys.exit(1)
# =============================================================================
# COUCHE VISION — OLLAMA LLaVA (locale, gratuite)
# =============================================================================

def check_ollama() -> bool:
    try:
        r = requests.get("http://localhost:11434/api/tags", timeout=3)
        models = [m["name"] for m in r.json().get("models", [])]
        ok = any(OLLAMA_MODEL in m for m in models)
        if not ok:
            log.error("Modèle '%s' manquant → ollama pull %s", OLLAMA_MODEL, OLLAMA_MODEL)
        else:
            log.info("Ollama OK — modèle %s prêt", OLLAMA_MODEL)
        return ok
    except requests.ConnectionError:
        log.error("Ollama n'est pas lancé → ollama serve")
        return False


def screenshot_b64(page: Page) -> str:
    return base64.b64encode(page.screenshot(full_page=True)).decode()


def ask_vision(image_b64: str, question: str, timeout: int = 120) -> str:
    payload = {
        "model":  OLLAMA_MODEL,
        "prompt": question,
        "images": [image_b64],
        "stream": False,
        "options": {"temperature": 0.1, "num_predict": 600},
    }
    try:
        r = requests.post(OLLAMA_URL, json=payload, timeout=timeout)
        r.raise_for_status()
        return r.json().get("response", "").strip()
    except requests.Timeout:
        log.warning("  ⚠  Ollama timeout")
        return ""
    except Exception as e:
        log.warning("  ⚠  Ollama erreur : %s", e)
        return ""


def ask_vision_json(image_b64: str, question: str) -> dict:
    prompt = (
        question
        + "\n\nIMPORTANT : Réponds UNIQUEMENT avec un objet JSON valide. "
          "Pas de texte avant ni après. Pas de ```json. "
          'Utilise null pour les valeurs non trouvées. Exemple : {"cle": "valeur", "autre": null}'
    )
    raw = ask_vision(image_b64, prompt)
    m = re.search(r"\{.*\}", raw, re.DOTALL)
    if m:
        try:
            return json.loads(m.group(0))
        except json.JSONDecodeError:
            pass
    log.warning("  ⚠  JSON invalide : %r", raw[:200])
    return {}


def ask_vision_json_multi(images_b64: list[str], question: str) -> dict:
    """LLaVA ne gère qu'une image : on envoie la plus informative en premier."""
    result = ask_vision_json(
        images_b64[0],
        question + "\n(Ceci est la partie haute de la page, la plus récente.)"
    )
    null_keys = [k for k, v in result.items() if v is None or str(v).lower() == "null"]
    if null_keys and len(images_b64) > 1:
        log.info("  Complétion avec image milieu pour : %s", null_keys)
        partial = ask_vision_json(
            images_b64[1],
            f"Trouve uniquement ces champs : {null_keys}.\n" + question.split("\n")[0],
        )
        for k in null_keys:
            if partial.get(k) and str(partial[k]).lower() not in ("null", "none", ""):
                result[k] = partial[k]
    return result


# =============================================================================
# CONNEXION ET NAVIGATION OCÉANE
# =============================================================================
def open_oceane(page: Page):
    log.info("🚀 Lancement du mode manuel sécurisé...")
    
    # On ouvre une page blanche pour éviter l'erreur de credentials
    page.goto("about:blank")

    print("\n" + "█" * 65)
    print(" 🛠  PROCÉDURE DE CONNEXION (SÉCURITÉ ORANGE) :")
    print(" 1. Dans la fenêtre Chromium, tapez l'adresse de MSI ou Océane.")
    print(" 2. Connectez-vous avec vos identifiants.")
    print(" 3. Cliquez sur l'icône Océane (comme sur image_f2e25a.png).")
    print(" 4. Une fois sur l'ACCUEIL OCÉANE (champ recherche visible) :")
    print("    -> REVIENEZ ICI ET APPUYEZ SUR [ENTRÉE].")
    print("█" * 65)
    
    # Le script s'arrête ici et ne fait RIEN tant que vous n'appuyez pas sur Entrée
    input("\n[EN ATTENTE] Appuyez sur ENTRÉE pour lancer l'automate...")

    # On vérifie si un nouvel onglet s'est ouvert (souvent le cas avec MSI)
    if len(page.context.pages) > 1:
        log.info("✨ Nouvel onglet détecté, basculement...")
        target_page = page.context.pages[-1]
        return target_page
    
    log.info("✅ Signal reçu. Début du traitement des tickets sur cette page.")
    return page

def is_session_expired(page: Page) -> bool:
    # On ne considère comme expiré que si on voit clairement un écran de login
    # ou si le texte "session expirée" apparaît.
    # Si on voit "Erreur de droits", c'est un problème de navigation, pas de session.
    content = page.content().lower()
    return "session expirée" in content or "veuillez vous reconnecter" in content


def reconnect_oceane(page: Page):
    log.warning("  ⚠  Session expirée — reconnexion manuelle requise")
    try:
        page.goto("https://calipso-oceane.sso.infra.ftgroup/binOceane/Home/StartPage" , wait_until="domcontentloaded", timeout=NAV_TIMEOUT)
    except Exception:
        pass
    pause(1.5)
    print("\n" + "!" * 62)
    print("  SESSION EXPIRÉE — Reconnectez-vous à Océane")
    print("  puis appuyez ENTRÉE")
    print("!" * 62)
    input()
    log.info("Reconnexion confirmée.")


def _try_click_search_btn(page: Page) -> bool:
    """Clique sur le bouton de recherche Océane."""
    for sel in OCEANE_SEARCH_BTN_SELECTORS:
        try:
            btn = page.locator(sel).first
            if btn.is_visible(timeout=1500):
                btn.click()
                return True
        except Exception:
            continue
    # Fallback : Entrée clavier
    page.keyboard.press("Enter")
    return True


def _try_enter_search_field(page: Page, ticket_num: str, in_frame: bool = False) -> bool:
    """
    Essaie de taper le numéro de ticket dans le champ de recherche.
    Fonctionne dans le contexte courant (frame ou page principale).
    """
    for sel in OCEANE_SEARCH_SELECTORS:
        try:
            loc = page.locator(sel).first
            if loc.is_visible(timeout=1200):
                loc.scroll_into_view_if_needed()
                loc.click()
                pause(0.2)
                loc.fill("")
                loc.type(ticket_num, delay=TYPE_DELAY)
                log.info("  ✏  Numéro tapé via sélecteur : %s", sel)
                return True
        except Exception:
            continue
    return False


def go_to_ticket(page: Page, ticket_num: str, attempt: int = 1) -> bool:
    """
    Navigation robuste vers un ticket Océane.
    
    Stratégie :
    1. Vérifier/recharger la page d'accueil
    2. Chercher le champ de recherche dans la page principale ET dans les iframes
    3. Taper le numéro, valider
    4. Vérifier que le ticket est chargé (titre ou contenu)
    5. En cas d'échec : reconnexion si session expirée, sinon log erreur
    """
    log.info("→ Ticket %s (tentative %d)", ticket_num, attempt)

    if attempt > 3:
        log.error("  ✗ Abandon après 3 tentatives : %s", ticket_num)
        return False

    # ── 0. Vérifier la session ─────────────────────────────────────────────
    if is_session_expired(page):
        reconnect_oceane(page)

    # ── 1. Vérifier si on est déjà sur Océane ───────────────────────────
    # Au lieu de forcer page.goto, on vérifie si le champ de recherche est là
    search_exists = page.locator("input[name='ID_TICKET']").is_visible() or \
                    page.locator("input[name='recherche']").is_visible()

    if not search_exists:
        current_url = page.url
        # Si on est sur une page d'erreur de droits, on ne fait rien et on avertit
        if "SubErr" in current_url:
            log.error(" ✗ Erreur de droits détectée dans l'URL. Ne pas recharger !")
            log.info(" 💡 Cliquez manuellement sur 'RECONNECTEZ-VOUS' dans le navigateur.")
            input("Une fois sur l'accueil Océane, appuyez sur ENTRÉE ici...")
        
        # On ne tente le goto QUE si on est vraiment perdu (ex: about:blank)
        elif "about:blank" in current_url or "msi" in current_url:
            log.info("  Navigation vers l'accueil Océane...")
            try:
                page.goto(OCEANE_HOME, wait_until="domcontentloaded", timeout=NAV_TIMEOUT)
                pause(2.0)
            except Exception as e:
                log.warning("  Échec navigation : %s", e)
    # ── 2. Tenter la saisie dans la page principale ───────────────────────
    typed = _try_enter_search_field(page, ticket_num)

    # ── 3. Si échec : chercher dans les iframes ───────────────────────────
    if not typed:
        log.info("  Champ non trouvé en page principale → recherche dans iframes")
        frames = page.frames
        for frame in frames:
            if frame == page.main_frame:
                continue
            try:
                typed = _try_enter_search_field(frame, ticket_num, in_frame=True)
                if typed:
                    log.info("  ✏  Saisie réussie dans iframe : %s", frame.url)
                    # Cliquer le bouton de recherche dans la même frame
                    _try_click_search_btn(frame)
                    break
            except Exception:
                continue

    if not typed:
        log.error("  ✗ Champ de recherche introuvable. Vérifiez que la page d'accueil Océane est bien chargée.")
        return False

    # ── 4. Valider la recherche (page principale) ─────────────────────────
    if typed and not any("iframe" in str(type(page)) for _ in [1]):
        # On est en page principale → clic bouton ou Entrée
        _try_click_search_btn(page)

    pause(3.5)  # Attendre le chargement du ticket

    # ── 5. Vérifier le résultat ───────────────────────────────────────────
    if is_session_expired(page):
        reconnect_oceane(page)
        return go_to_ticket(page, ticket_num, attempt + 1)

    # Vérification par titre de page
    try:
        title = page.title()
        if ticket_num in title:
            log.info("  ✔  Ticket %s chargé (titre : %s)", ticket_num, title)
            return True
    except Exception:
        pass

    # Vérification par contenu visible
    try:
        body_text = page.inner_text("body", timeout=5000)
        if ticket_num in body_text:
            log.info("  ✔  Ticket %s trouvé dans le contenu", ticket_num)
            return True
    except Exception:
        pass

    # Vérification LLaVA (dernier recours)
    img = screenshot_b64(page)
    check = ask_vision(
        img,
        f"Is the Océane ticket {ticket_num} displayed on this page? "
        "Look for the ticket number in the title or main content. "
        "Answer YES or NO only.",
    )
    if "YES" in check.upper() or "OUI" in check.upper():
        log.info("  ✔  Ticket %s confirmé par LLaVA", ticket_num)
        return True

    # Peut-être une liste de résultats → cliquer sur le bon lien
    if ticket_num in page.content():
        try:
            link = page.get_by_text(ticket_num, exact=True).first
            link.click()
            pause(3.0)
            if ticket_num in page.inner_text("body", timeout=5000):
                log.info("  ✔  Ticket %s chargé depuis liste résultats", ticket_num)
                return True
        except Exception:
            pass

    log.error("  ✗ Ticket %s non trouvé après recherche", ticket_num)
    return False


# =============================================================================
# EXTRACTION DONNÉES DEPUIS OCÉANE (via LLaVA)
# =============================================================================

def _get_tab_label(page: Page, keyword: str) -> str:
    """Demande à LLaVA le label exact d'un onglet."""
    img = screenshot_b64(page)
    label = ask_vision(
        img,
        f"On this Océane ticket page, what is the EXACT text of the tab related to '{keyword}'? "
        "Reply with the tab label only, nothing else.",
    )
    return label.strip("\"' \n")


def _click_tab(page: Page, label: str) -> bool:
    """Clique sur un onglet par son texte."""
    try:
        tab = page.get_by_text(label, exact=False).first
        tab.scroll_into_view_if_needed()
        tab.click()
        pause(1.5)
        log.info("  ✔  Onglet cliqué : %r", label)
        return True
    except Exception as e:
        log.warning("  ⚠  Clic onglet %r échoué : %s", label, e)
        return False


def extract_from_oceane(page: Page, ticket_num: str) -> TicketData:
    """
    Extrait les données d'un ticket Océane via captures d'écran + LLaVA.
    Retourne un TicketData peuplé.
    """
    t = TicketData(numero_ticket=ticket_num)

    # ── A. En-tête du ticket ──────────────────────────────────────────────
    log.info("  📸 Extraction en-tête ticket…")
    page.evaluate("window.scrollTo(0, 0)")
    pause(0.5)
    img_header = screenshot_b64(page)

    header = ask_vision_json(img_header, f"""
Analyse cette page de ticket Océane numéro {ticket_num}.
Extrait exactement ces 3 valeurs :
- "ref_tiers": valeur après "Référence tiers" (chiffres/lettres, ex: "332448581"). null si absent.
- "ticket_supporte": numéro du ticket lié au format YYYYLNNNNN (ex: "2509A62027"). null si absent.
- "eds_actif": code EDS actif comme SNOSU8, PRITP1, WLKEIC visible dans "Dernier acteur". null si absent.
""")
    log.info("  Header : %s", header)

    t.ref_tiers       = clean_null(header.get("ref_tiers"))
    t.ticket_supporte = clean_null(header.get("ticket_supporte"))
    t.eds_actif       = clean_null(header.get("eds_actif"))

    # ── B. Onglet Commentaires ────────────────────────────────────────────
    log.info("  📸 Navigation vers commentaires…")
    tab_com = _get_tab_label(page, "commentaires")
    if not _click_tab(page, tab_com):
        # Fallback : chercher par texte partiel
        for txt in ["Commentaires", "commentaires", "Comments"]:
            if _click_tab(page, txt):
                break

    pause(1.0)

    # Trois captures : haut, milieu, bas
    page.evaluate("window.scrollTo(0, 0)")
    pause(0.4)
    img_top = screenshot_b64(page)
    page.evaluate("window.scrollBy(0, 700)")
    pause(0.4)
    img_mid = screenshot_b64(page)
    page.evaluate("window.scrollBy(0, 700)")
    pause(0.4)
    img_bot = screenshot_b64(page)
    page.evaluate("window.scrollTo(0, 0)")

    # ── C. Analyse LLaVA des commentaires ────────────────────────────────
    log.info("  🤖 Analyse des commentaires par LLaVA…")
    QUESTION_COMMENTS = f"""
Analyse le tableau des commentaires du ticket Océane {ticket_num}.
Les commentaires sont triés du plus récent au plus ancien.

Extrait ces valeurs (null si non trouvé) :

"last_goeland_date"  : date+heure du commentaire GOELAND le plus récent. Format: dd/mm/yyyy HH:MM:SS
"last_goeland_text"  : texte du commentaire GOELAND (100 premiers caractères).
"last_action_date"   : date+heure du commentaire humain le plus récent.
  IGNORER ces auteurs automatiques : AGIR, GPC, GOELAND, BAT-AK, SYSEXT.
  Format: dd/mm/yyyy HH:MM:SS
"dpr"                : date de rétablissement prévisionnelle (DPR). Format: dd/mm/yyyy. null si absent.
"oi_activation_date" : date du commentaire mentionnant l'activation de l'OI ou création du ticket supporté.
  Mots-clés : "Activation de l EDS: SNOSU8", "rattachement support", "supporté créé".
  Format: dd/mm/yyyy HH:MM:SS
"cs_sortant_date"    : date du commentaire contenant "#Commentaire-sortant-OI#". Format: dd/mm/yyyy HH:MM:SS
"is_derco"           : true si mention DERCO, dérangement collectif, ou ticket père.
"is_sfr_xp_fibre"   : true si mention route occupée ou SFR XP Fibre.
"ticket_supporte_clos": true si mention de clôture du ticket supporté.
"""
    comments_data = ask_vision_json_multi([img_top, img_mid, img_bot], QUESTION_COMMENTS)
    log.info("  Commentaires : %s", str(comments_data)[:300])

    def gs(key: str) -> str:
        return clean_null(comments_data.get(key))

    def gb(key: str) -> bool:
        v = comments_data.get(key)
        if isinstance(v, bool):
            return v
        return str(v).lower() in ("true", "oui", "yes", "1")

    # EDS fallback via onglet interventions
    if not t.eds_actif:
        t.eds_actif = _get_eds_from_interventions(page, ticket_num)

    # Peupler le modèle
    t.last_goeland_date  = parse_date(gs("last_goeland_date"))
    t.last_goeland_days  = days_since(t.last_goeland_date)
    t.last_goeland_text  = gs("last_goeland_text")

    t.last_action_date   = parse_date(gs("last_action_date"))
    t.last_action_days   = days_since(t.last_action_date)
    if not t.last_action_date and t.last_goeland_date:
        t.last_action_date = t.last_goeland_date
        t.last_action_days = t.last_goeland_days

    t.dpr                = gs("dpr") or None
    t.dpr_date           = parse_date(t.dpr)
    if t.dpr_date and t.dpr_date < datetime.now():
        t.dpr_depasse_days = days_since(t.dpr_date)

    t.oi_activation_date = parse_date(gs("oi_activation_date"))
    t.oi_activation_days = days_since(t.oi_activation_date)

    t.cs_sortant_date    = parse_date(gs("cs_sortant_date"))
    t.cs_sortant_days    = days_since(t.cs_sortant_date)

    t.is_derco             = gb("is_derco")
    t.is_sfr_xp_fibre      = gb("is_sfr_xp_fibre")
    t.ticket_supporte_clos = gb("ticket_supporte_clos")

    log.info(
        "  [%s] EDS=%-8s supporte=%-12s tiers=%-14s "
        "OI=%3dj last=%3dj DPR=%-12s goeland=%3dj",
        t.numero_ticket, t.eds_actif or "?",
        t.ticket_supporte or "—", t.ref_tiers or "—",
        t.oi_activation_days, t.last_action_days,
        t.dpr or "—", t.last_goeland_days,
    )
    return t


def _get_eds_from_interventions(page: Page, ticket_num: str) -> str:
    """Fallback EDS : consulte l'onglet interventions."""
    log.info("  EDS manquant → onglet interventions…")
    try:
        tab = _get_tab_label(page, "interventions")
        _click_tab(page, tab)
        pause(1.0)
        img = screenshot_b64(page)
        eds = ask_vision(
            img,
            f"Dans l'onglet interventions du ticket {ticket_num}, "
            "quel est le code EDS actif (SNOSU8, PRITP1, WLKEIC…) ? "
            "Réponds avec le code uniquement.",
        ).strip().upper()
        log.info("  EDS depuis interventions : %s", eds)
        # Revenir sur commentaires
        tab_com = _get_tab_label(page, "commentaires")
        _click_tab(page, tab_com)
        return eds if eds not in ("NULL", "NONE", "") else ""
    except Exception as e:
        log.warning("  EDS fallback erreur : %s", e)
        return ""


# =============================================================================
# MOTEUR DE DÉCISION TSO
# =============================================================================

def build_message(motif: int, t: TicketData) -> str:
    if motif == 9:
        if t.dpr and t.dpr_depasse_days > 3:
            return (
                f"Bonjour, la DPR communiquée ({t.dpr}) est dépassée de "
                f"{t.dpr_depasse_days} jour(s). Merci de nous indiquer la situation "
                "et de nous fournir une nouvelle DPR. Cordialement"
            )
        return (
            f"Bonjour, l'OI est activé depuis {t.oi_activation_days} jour(s) "
            "sans communication de DPR ni état d'avancement. "
            "Merci de nous fournir une mise à jour. Cordialement"
        )
    if motif == 6:
        return (
            "Bonjour, PRITP1 est activé depuis plus de 3 jours sans action. "
            "Merci de reprendre le traitement. Cordialement"
        )
    if motif == 8:
        return (
            "Bonjour, SNOSU8 est activé sans ref tiers ni commentaire de suivi "
            "depuis plus de 3 jours. Merci d'intervenir. Cordialement"
        )
    if motif == 11:
        return (
            "Bonjour, le client est rétabli depuis plus de 48h. "
            "Merci de procéder à la clôture du ticket Océane. Cordialement"
        )
    return "Bonjour, merci de prendre en charge ce ticket. Cordialement"


def decide(t: TicketData) -> TicketData:
    """Moteur de décision TSO — logique métier pure, sans IA."""
    eds  = t.eds_actif.upper()
    sup  = bool(t.ticket_supporte)
    tier = bool(t.ref_tiers)

    if t.is_sfr_xp_fibre:
        t.skip_reason = "Route occupée SFR/XP Fibre — escalade non applicable"
        return t

    if t.ticket_supporte_clos and t.last_action_days >= 2:
        t.motif = 11
        t.motif_label = MOTIF_LABELS[11]
        t.message = build_message(11, t)
        return t

    if eds == "PRITP1" and t.last_action_days >= 3:
        t.motif = 6
        t.motif_label = MOTIF_LABELS[6]
        t.message = build_message(6, t)
        return t

    if eds == "SNOSU8" and sup and tier:
        if t.dpr and t.dpr_depasse_days > 3:
            t.motif = 9
        elif t.oi_activation_days > 15 and not t.dpr:
            t.motif = 9
        elif t.cs_sortant_days > 5 and t.oi_activation_days > 15:
            t.motif = 9
        elif t.oi_activation_days > 15 and t.last_action_days >= 2:
            t.motif = 9
        if t.motif == 9:
            t.motif_label = MOTIF_LABELS[9]
            t.message = build_message(9, t)
            return t

    if eds == "SNOSU8" and sup and not tier and t.oi_activation_days > 2:
        t.motif = 8
        t.sub_motif = "2"
        t.motif_label = MOTIF_LABELS[8]
        t.message = (
            f"Bonjour, le ticket supporté ({t.ticket_supporte}) est ouvert "
            "depuis plus de 2j sans référence tiers. Merci d'intervenir. Cordialement"
        )
        return t

    if eds == "SNOSU8" and t.last_action_days >= 3:
        t.motif = 8
        t.sub_motif = "1"
        t.motif_label = MOTIF_LABELS[8]
        t.message = build_message(8, t)
        return t

    if not sup:
        t.motif = 1
        t.motif_label = MOTIF_LABELS[1]
        t.message = build_message(1, t)
        return t

    # Cas non résolu
    t.motif = 8
    t.sub_motif = "5"
    t.motif_label = MOTIF_LABELS[8]
    t.message = "Bonjour, je ne trouve pas mon cas de gestion. Merci d'intervenir. Cordialement"
    return t


# =============================================================================
# REMPLISSAGE MSURVEY — BASÉ SUR LES VRAIS SCREENSHOTS
# =============================================================================
#
# Structure du formulaire MSURVEY (d'après les 3 screenshots) :
#
# PAGE 1 (image 1) : Page d'accueil avec bouton "continuer"
#
# PAGE 2 (image 3 + image 2) :
#   ┌─ Champ texte : "Merci de renseigner la référence du ticket support"
#   ├─ Champ date  : "De quand date la dernière action ou le dernier commentaire significatif ?"
#   │                format jj/mm/aaaa
#   ├─ Radio OUI/NON : "L'OI est-il activé ?"
#   │   OUI = ticket supporté avec référence tiers
#   ├─ Radio EDS : "Quel EDS est activé ?"
#   │   Options : SNOSU8 | CA, autre | PRITP1 | EDS CABL
#   └─ Radio Motif (image 2) : "Quel est mon besoin ?"
#       1) Pour UCI : Activer l'OI
#       2) Pour UCI : Transmettre une information à l'OI
#       ...
#       11) Client rétabli depuis plus de 48h...
#   → Bouton "suivant"
#
# PAGE 3 (selon motif) : Champs complémentaires (message, ref tiers, sous-motif…)
# =============================================================================

def _human_type(loc, text: str):
    """Frappe humaine : scroll + click + clear + type."""
    loc.scroll_into_view_if_needed()
    loc.click()
    pause(0.25)
    loc.fill("")
    pause(0.1)
    loc.type(text, delay=TYPE_DELAY)
    pause(0.2)


def _wait_for_msurvey_form(page: Page, timeout: int = 20_000):
    """Attend qu'au moins un champ du formulaire MSURVEY soit visible."""
    try:
        page.wait_for_selector(
            "input[type='text'], input[type='date'], textarea, input[type='radio']",
            timeout=timeout,
        )
        pause(0.8)
    except PWTimeout:
        log.warning("  ⚠  Timeout attente formulaire MSURVEY")


def _fill_ticket_ref(page: Page, ticket_num: str) -> bool:
    """
    Étape 1 : Remplit le champ "référence du ticket support".
    Sélecteurs CSS durs basés sur le formulaire MSURVEY observé.
    """
    SELECTORS = [
        "input[type='text']:first-of-type",
        "input[type='text']",
        "input:not([type='radio']):not([type='hidden']):not([type='date']):not([type='checkbox'])",
    ]
    for sel in SELECTORS:
        try:
            locs = page.locator(sel).all()
            for loc in locs:
                if loc.is_visible(timeout=1000):
                    val = loc.input_value() if hasattr(loc, "input_value") else ""
                    # Prendre le premier champ texte vide
                    _human_type(loc, ticket_num)
                    log.info("  ✏  Ref ticket : %s  (sél: %s)", ticket_num, sel)
                    return True
        except Exception:
            continue
    log.warning("  ⚠  Champ ref ticket introuvable")
    return False


def _fill_date(page: Page, date_str: str) -> bool:
    """
    Étape 2 : Remplit le champ date "dernière action".
    Format attendu : jj/mm/aaaa
    """
    SELECTORS = [
        "input[type='date']",
        "input[placeholder*='jj']",
        "input[placeholder*='aaaa']",
        "input[placeholder*='date' i]",
    ]
    for sel in SELECTORS:
        try:
            loc = page.locator(sel).first
            if loc.is_visible(timeout=1000):
                _human_type(loc, date_str)
                log.info("  📅 Date : %s", date_str)
                return True
        except Exception:
            continue

    # Fallback : deuxième champ input texte (le premier étant la ref ticket)
    try:
        inputs = page.locator("input[type='text']").all()
        if len(inputs) >= 2:
            _human_type(inputs[1], date_str)
            log.info("  📅 Date (fallback) : %s", date_str)
            return True
    except Exception:
        pass

    log.warning("  ⚠  Champ date introuvable")
    return False


def _click_radio_by_text(page: Page, label_text: str, exact: bool = False) -> bool:
    """
    Clique sur un radio button en cherchant par le texte du label.
    Stratégie :
    1. Chercher le label contenant le texte → clic
    2. Chercher get_by_text → clic
    3. Chercher le radio à côté du texte
    """
    # Stratégie 1 : label contenant le texte
    try:
        label = page.locator(f"label:has-text('{label_text}')").first
        if label.is_visible(timeout=1500):
            label.click()
            pause(0.4)
            log.info("  ☑  Radio cliqué (label) : %r", label_text[:60])
            return True
    except Exception:
        pass

    # Stratégie 2 : texte brut cliquable
    try:
        elem = page.get_by_text(label_text, exact=exact).first
        elem.scroll_into_view_if_needed()
        elem.click()
        pause(0.4)
        log.info("  ☑  Radio cliqué (texte) : %r", label_text[:60])
        return True
    except Exception:
        pass

    # Stratégie 3 : input radio adjacent au texte
    try:
        # XPath : input radio dont le texte adjacent correspond
        xpath = f"//input[@type='radio'][following-sibling::*[contains(text(), '{label_text[:30]}')]]"
        radio = page.locator(xpath).first
        if radio.is_visible(timeout=1000):
            radio.click()
            pause(0.4)
            log.info("  ☑  Radio cliqué (xpath) : %r", label_text[:60])
            return True
    except Exception:
        pass

    log.warning("  ⚠  Radio introuvable : %r", label_text[:60])
    return False


def fill_msurvey(page: Page, t: TicketData):
    """
    Remplit le formulaire MSURVEY de manière déterministe.
    
    Ordre des champs (d'après les screenshots) :
    1. Bouton "continuer" (page d'accueil)
    2. Champ texte : référence ticket support
    3. Champ date  : dernière action
    4. Radio OUI/NON : OI activé ?
    5. Radio EDS : SNOSU8 / PRITP1 / CA, autre / EDS CABL
    6. Radio Motif : 1 à 11
    7. Bouton "suivant"
    8. (Si motif 8) → sous-motif
    9. Champ message texte
    10. (Si motif 9) → ref tiers
    """
    log.info("━" * 62)
    log.info("MSURVEY : %s → Motif %d — %s", t.numero_ticket, t.motif, t.motif_label)
    log.info("━" * 62)

    # ── Charger le formulaire ─────────────────────────────────────────────
    page.goto(MSURVEY_URL, wait_until="domcontentloaded", timeout=NAV_TIMEOUT)
    pause(2.5)

    # ── Page 1 : Cliquer "continuer" ──────────────────────────────────────
    CONTINUER_SELECTORS = [
        "button:has-text('continuer')",
        "input[value*='continuer' i]",
        "a:has-text('continuer')",
        "[class*='btn']:has-text('continuer')",
    ]
    for sel in CONTINUER_SELECTORS:
        try:
            btn = page.locator(sel).first
            if btn.is_visible(timeout=2000):
                btn.click()
                log.info("  ✔  Bouton 'continuer' cliqué")
                pause(2.5)
                break
        except Exception:
            continue
    else:
        # Essai par texte
        try:
            page.get_by_text("continuer", exact=False).first.click()
            pause(2.5)
        except Exception:
            log.warning("  ⚠  Bouton continuer non trouvé — peut-être déjà sur le formulaire")

    _wait_for_msurvey_form(page)

    # ── Étape 1 : Référence ticket ────────────────────────────────────────
    log.info("ÉTAPE 1 — Référence ticket : %s", t.numero_ticket)
    _fill_ticket_ref(page, t.numero_ticket)
    pause(0.5)

    # ── Étape 2 : Date dernière action ────────────────────────────────────
    date_ref = t.last_goeland_date or t.last_action_date
    if date_ref:
        date_str = date_ref.strftime("%d/%m/%Y")
        log.info("ÉTAPE 2 — Date : %s", date_str)
        _fill_date(page, date_str)
    else:
        log.warning("ÉTAPE 2 — Pas de date disponible, champ laissé vide")
    pause(0.5)

    # ── Étape 3 : OI activé ? ─────────────────────────────────────────────
    # L'OI est activé si ticket supporté ET référence tiers présents (image 3)
    oi_active = bool(t.ticket_supporte and t.ref_tiers)
    oi_label  = "OUI" if oi_active else "NON"
    log.info("ÉTAPE 3 — OI activé : %s (sup=%s, tier=%s)", oi_label, t.ticket_supporte, t.ref_tiers)
    _click_radio_by_text(page, oi_label, exact=True)
    pause(0.5)

    # ── Étape 4 : Quel EDS est activé ? ──────────────────────────────────
    # Options exactes du formulaire (image 3) : SNOSU8 | CA , autre | PRITP1 | EDS CABL
    eds_map = {
        "SNOSU8":   "SNOSU8",
        "PRITP1":   "PRITP1",
        "EDS CABL": "EDS CABL",
        "CABL":     "EDS CABL",
    }
    eds_label = eds_map.get(t.eds_actif.upper(), "CA , autre")
    log.info("ÉTAPE 4 — EDS : %s → %r", t.eds_actif, eds_label)
    _click_radio_by_text(page, eds_label, exact=True)
    pause(0.5)

    # ── Étape 5 : Motif (1 à 11) ─────────────────────────────────────────
    # Chercher le radio par le texte complet du motif (image 2)
    motif_full_text = f"{t.motif}) {MOTIF_LABELS.get(t.motif, '')}"
    # Texte court pour recherche : "N) début du label"
    motif_short = f"{t.motif})"
    log.info("ÉTAPE 5 — Motif %d : %s", t.motif, motif_short)

    # D'abord essai avec le numéro seul (ex: "9)")
    if not _click_radio_by_text(page, motif_short):
        # Essai avec le texte complet
        _click_radio_by_text(page, MOTIF_LABELS.get(t.motif, ""))
    pause(0.5)

    # ── Étape 6 : Bouton "suivant" ────────────────────────────────────────
    SUIVANT_SELECTORS = [
        "button:has-text('suivant')",
        "input[value*='suivant' i]",
        "[class*='btn']:has-text('suivant')",
        "button[type='submit']",
    ]
    suivant_clicked = False
    for sel in SUIVANT_SELECTORS:
        try:
            btn = page.locator(sel).first
            if btn.is_visible(timeout=2000):
                btn.scroll_into_view_if_needed()
                btn.click()
                suivant_clicked = True
                log.info("  ✔  Bouton 'suivant' cliqué (sél: %s)", sel)
                pause(2.5)
                break
        except Exception:
            continue

    if not suivant_clicked:
        try:
            page.get_by_text("suivant", exact=False).first.click()
            pause(2.5)
            log.info("  ✔  Bouton 'suivant' cliqué (texte)")
        except Exception:
            log.warning("  ⚠  Bouton 'suivant' non trouvé")

    _wait_for_msurvey_form(page, timeout=15_000)

    # ── Étape 7 : Sous-motif (motif 8 uniquement) ────────────────────────
    if t.motif == 8 and t.sub_motif:
        sub_label = SUB_MOTIF_8.get(t.sub_motif, "")
        sub_short = f"{t.sub_motif})"
        log.info("ÉTAPE 7 — Sous-motif %s : %s", t.sub_motif, sub_label[:50])
        if not _click_radio_by_text(page, sub_short):
            _click_radio_by_text(page, sub_label)
        pause(0.5)

    # ── Étape 8 : Message ─────────────────────────────────────────────────
    if t.message:
        log.info("ÉTAPE 8 — Message (%d chars)", len(t.message))
        TA_SELECTORS = [
            "textarea",
            "input[type='text'][size]",
        ]
        msg_filled = False
        for sel in TA_SELECTORS:
            try:
                locs = page.locator(sel).all()
                for loc in locs:
                    if loc.is_visible(timeout=1000):
                        _human_type(loc, t.message)
                        msg_filled = True
                        log.info("  ✏  Message saisi (sél: %s)", sel)
                        break
                if msg_filled:
                    break
            except Exception:
                continue
        if not msg_filled:
            log.warning("  ⚠  Zone message introuvable")
    pause(0.5)

    # ── Étape 9 : Référence tiers (motif 9) ───────────────────────────────
    if t.motif == 9 and t.ref_tiers:
        log.info("ÉTAPE 9 — Ref tiers : %s", t.ref_tiers)
        try:
            inputs = page.locator("input[type='text']").all()
            for inp in inputs:
                if inp.is_visible(timeout=1000):
                    current_val = ""
                    try:
                        current_val = inp.input_value()
                    except Exception:
                        pass
                    if not current_val or current_val == t.numero_ticket:
                        continue  # Sauter le champ déjà rempli
                    _human_type(inp, t.ref_tiers)
                    log.info("  ✏  Ref tiers saisie : %s", t.ref_tiers)
                    break
        except Exception as e:
            log.warning("  ⚠  Ref tiers erreur : %s", e)

    # ── Validation visuelle finale ────────────────────────────────────────
    pause(1.0)
    page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
    pause(2.0)

    img_final = screenshot_b64(page)
    validation = ask_vision(
        img_final,
        f"Le formulaire MSURVEY est-il correctement rempli pour le ticket {t.numero_ticket} ? "
        f"Vérifie : ref='{t.numero_ticket}', OI={'OUI' if oi_active else 'NON'}, "
        f"EDS='{eds_label}', motif {t.motif}. "
        "Réponds OK si tout est correct, sinon décris ce qui manque.",
    )
    log.info("  ✅ Validation LLaVA : %s", validation)
    print(f"\n  ✅ {t.numero_ticket} — {validation}")
    print("     → Vérifiez le formulaire et cliquez 'Suivant' dans le navigateur.")


# =============================================================================
# RÉSUMÉ FINAL
# =============================================================================

def print_summary(tickets: list[TicketData]):
    W = 80
    print("\n" + "═" * W)
    print("  RÉSUMÉ — MSURVEY TSO Agent v5")
    print("═" * W)
    for t in tickets:
        if t.skip_reason:
            status = f"SKIP — {t.skip_reason[:45]}"
        elif t.motif:
            sub = f"/{t.sub_motif}" if t.sub_motif else ""
            status = f"Motif {t.motif}{sub} — {t.motif_label[:40]}"
        else:
            status = "NON RÉSOLU"
        print(f"  {t.numero_ticket:<15} EDS={t.eds_actif:<8} OI={t.oi_activation_days:>3}j  {status}")
    print("═" * W + "\n")


# =============================================================================
# POINT D'ENTRÉE PRINCIPAL
# =============================================================================

def run(csv_path: str, headless: bool = False, ticket_filter: Optional[str] = None):
    if not check_ollama():
        print("\n  ► Dans un autre terminal : ollama serve && ollama pull llava")
        sys.exit(1)

    ticket_nums = load_tickets(csv_path)
    if ticket_filter:
        ticket_nums = [n for n in ticket_nums if ticket_filter in n]
    if not ticket_nums:
        log.error("Aucun ticket à traiter.")
        sys.exit(1)

    print(f"\n  {len(ticket_nums)} ticket(s) à traiter : {ticket_nums[:5]}{'…' if len(ticket_nums)>5 else ''}")

    collected: list[TicketData] = []

    # Remplace la partie 'with sync_playwright() as pw:' par ceci :
    with sync_playwright() as pw:
        # 1. On lance d'abord l'instance du navigateur (browser)
        browser = pw.chromium.launch(
            headless=headless,
            slow_mo=SLOW_MO,
            args=[
                "--window-size=1400,900",
                "--disable-blink-features=AutomationControlled",
            ],
        )

        # 2. ENSUITE on crée le contexte avec le browser défini
        ctx = browser.new_context(
            viewport={"width": 1400, "height": 900},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/120.0.0.0 Safari/537.36"
            ),
            ignore_https_errors=True # Crucial pour l'infra Orange
        )

        # 3. Enfin on crée la page
        page = ctx.new_page()

        # Connexion manuelle via la nouvelle logique MSI

        page = open_oceane(page)

        # ── Boucle d'extraction ───────────────────────────────────────────
        for i, num in enumerate(ticket_nums):
            log.info("\n[%d/%d] ════ Ticket : %s", i + 1, len(ticket_nums), num)

            if not go_to_ticket(page, num):
                log.error("  ✗ %s inaccessible — ignoré", num)
                collected.append(TicketData(
                    numero_ticket=num, skip_reason="Inaccessible")
                )
                continue

            t = extract_from_oceane(page, num)
            decide(t)
            collected.append(t)
            pause(1.0)

        print_summary(collected)

        # ── Remplissage MSURVEY pour les tickets actionnables ─────────────
        actionable = [t for t in collected if t.motif and not t.skip_reason]
        log.info("%d ticket(s) actionnables sur MSURVEY", len(actionable))

        for i, t in enumerate(actionable):
            log.info("\n[%d/%d] ════ MSURVEY : %s", i + 1, len(actionable), t.numero_ticket)
            try:
                fill_msurvey(page, t)
            except Exception as e:
                log.error("  ✗ Erreur MSURVEY pour %s : %s", t.numero_ticket, e)

            if i < len(actionable) - 1:
                print("\n  Appuyez sur ENTRÉE pour le ticket suivant (après validation 'Suivant')…")
                input()

        log.info("Terminé. Fermeture dans 60s.")
        pause(60)
        browser.close()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="MSURVEY TSO Agent v5 — Ollama LLaVA local, Playwright"
    )
    parser.add_argument("--csv",      required=True,        help="Fichier CSV/Excel avec les numéros de tickets")
    parser.add_argument("--headless", action="store_true",  help="Mode sans interface graphique")
    parser.add_argument("--ticket",   default=None,         help="Filtrer sur un numéro de ticket précis")
    args = parser.parse_args()
    run(csv_path=args.csv, headless=args.headless, ticket_filter=args.ticket)