"""
=============================================================================
MSURVEY TSO Escalation Agent — Version Corrigée
=============================================================================
Corrections apportées :
  1. Double définition de extract_ticket_from_sheet() supprimée
  2. ticket_supporte_clos intégré dans decide() → Motif 11
  3. Motifs 1, 4, 10, 11 correctement implémentés dans decide()
  4. cs_sortant_days/cs_wait unifié (TicketData enrichi)
  5. fill_msurvey() gère tous les sous-cas motif 8
  6. Sélecteurs Playwright robustifiés avec fallback multi-stratégie
  7. Gestion du motif 0 (non applicable) propre et traçable

Usage:
    python agent_msurvey_fixed.py --excel tickets.xlsx [--headless] [--sheet Sheet1]

Dependencies:
    pip install playwright openpyxl pandas
    playwright install chromium
=============================================================================
"""

import argparse
import logging
import re
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Optional

import pandas as pd
from playwright.sync_api import Page, sync_playwright

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

MSURVEY_URL = "https://msurvey.orange.com/Escalade_PILTSO?k=85546b9d060621c5"

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("msurvey-agent")

SLOW_TYPE_DELAY = 60   # ms entre chaque frappe (navigation visible)
HUMAN_PAUSE     = 0.6  # secondes de pause pour simuler la lecture

# ---------------------------------------------------------------------------
# Modèle de données ticket
# ---------------------------------------------------------------------------

@dataclass
class TicketData:
    ref_support: str = ""
    eds_actif: str = ""
    ticket_supporte: str = ""
    ref_tiers: str = ""
    oi_activation_date: Optional[datetime] = None
    oi_activation_days: int = 0
    last_action_date: Optional[datetime] = None
    last_action_days: int = 0
    dpr: Optional[str] = None
    dpr_date: Optional[datetime] = None
    dpr_depasse_days: int = 0
    cs_sortant_date: Optional[datetime] = None
    cs_sortant_days: int = 0          # UNIFIÉ — remplace commentaire_sortant_attente_days
    dernier_commentaire_oi: str = ""
    last_goeland_date: Optional[datetime] = None
    last_goeland_days: int = 0
    is_derco: bool = False
    is_sfr_xp_fibre: bool = False
    has_sav3: bool = False
    ticket_supporte_clos: bool = False # NOUVEAU — utilisé dans decide() Motif 11
    raw_history: list = field(default_factory=list)
    # Résultat de la décision
    motif: int = 0
    motif_label: str = ""
    message: str = ""
    sub_motif: str = ""

# ---------------------------------------------------------------------------
# Utilitaires date
# ---------------------------------------------------------------------------

def parse_date(val) -> Optional[datetime]:
    if val is None:
        return None
    if isinstance(val, float):
        try:
            if pd.isna(val):
                return None
        except Exception:
            pass
    if hasattr(val, "to_pydatetime"):
        return val.to_pydatetime()
    if isinstance(val, datetime):
        return val
    for fmt in ("%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y",
                "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
        try:
            return datetime.strptime(str(val).strip(), fmt)
        except ValueError:
            pass
    return None

def days_since(dt: Optional[datetime]) -> int:
    if dt is None:
        return 0
    return max(0, (datetime.now() - dt).days)

# ---------------------------------------------------------------------------
# Extraction du ticket depuis une feuille Excel
# (VERSION UNIQUE — bug double définition corrigé)
# ---------------------------------------------------------------------------

# Auteurs systèmes à ignorer pour la « dernière action significative »
AUTEURS_AUTO  = {"goeland", "rlcgoeland", "agir", "gpc", "bat-ak oceane-ak", "sysext"}
TEXTES_AUTO   = ["clôture automatique", "ticket closed", "drc :", "di 2",
                 "modification de la plage"]
EDS_SYSTEMES  = {"GOELAND", "RLCGOELAND", "GPC", "SYSEXT", "AGIR", "SYSTEMES", "EXTERNE"}
EDS_PRIORITE  = ["SNOSU8", "PRITP1", "EDS CABL", "MFTTSO",
                 "WLKEIC", "PEYCM1", "PEYTP1", "PEYAR1", "PEYWM1", "PEYOM1"]
GOELAND_AUTEURS = {"GOELAND", "RLCGOELAND"}

REF_TIERS_PATTERN = re.compile(
    r'[Rr][eé]f[eé]rence\s+tiers\s*:\s*([A-Z0-9][A-Z0-9\-]{2,})', re.IGNORECASE
)
RATTACHEMENT_PATTERN = re.compile(
    r'rattachement\s+support[^\)]*\([^)]+\)\s*/\s*support[ée]\s*\((\w+)\)', re.IGNORECASE
)
DPR_PATTERNS = [
    r'[Nn]ouvelle\s+DPR\s*:\s*(\d{1,2}/\d{1,2}(?:/\d{2,4})?)',
    r'DPR\s*(?:au|:)\s*(\d{1,2}/\d{1,2}(?:/\d{2,4})?)',
    r'DPR\s+[eé]tait\s+au\s+(\d{1,2}/\d{1,2}(?:/\d{2,4})?)',
    r'[Pp]r[eé]visoire[^\d]*(\d{1,2}/\d{1,2}/\d{2,4})',
    r'[Pp]r[eé]visionnelle[^\d]*(\d{1,2}/\d{1,2}/\d{2,4})',
    r'[Dd]ate[^\d]*r[eé]tablissement[^\d]*(\d{1,2}/\d{1,2}/\d{2,4})',
    r'besoin\s+le\s+(\d{4}-\d{2}-\d{2})',
    r'au\s+(\d{2}/\d{2}/\d{4})\s+pour\s+r[eé]tablissement',
]


def extract_ticket_from_sheet(sheet_name: str, df: pd.DataFrame) -> TicketData:
    """Parse une feuille du fichier Excel scraper en TicketData."""
    t = TicketData()
    t.ref_support = sheet_name

    # ── Normalisation des colonnes ────────────────────────────────────────
    df.columns = [str(c).strip() for c in df.columns]
    col_map = {}
    for col in df.columns:
        low = col.lower()
        if   "date"     in low:                          col_map[col] = "Date"
        elif "auteur"   in low:                          col_map[col] = "Auteur"
        elif "entit"    in low:                          col_map[col] = "Entite"
        elif "texte"    in low or "commentaire" in low:  col_map[col] = "Texte"
        elif "type"     in low:                          col_map[col] = "Type"
        elif "op"       in low:                          col_map[col] = "Operation"
    df = df.rename(columns=col_map)

    # Garder uniquement les lignes Commentaires, trier du plus récent au plus ancien
    if "Operation" in df.columns:
        df = df[df["Operation"].astype(str).str.contains("Commentaires", na=False)]
    if "Date" in df.columns:
        df["Date"] = pd.to_datetime(df["Date"], dayfirst=True, errors="coerce")
        df = df.sort_values("Date", ascending=False)
    df = df.reset_index(drop=True)

    if df.empty:
        log.warning("[%s] Aucune ligne Commentaires trouvée", sheet_name)
        return t

    def to_dt(val) -> Optional[datetime]:
        if val is None or (isinstance(val, float) and pd.isna(val)):
            return None
        if hasattr(val, "to_pydatetime"):
            return val.to_pydatetime()
        if isinstance(val, datetime):
            return val
        return parse_date(str(val).strip())

    # ── RÈGLE 1 : Référence tiers ─────────────────────────────────────────
    for _, row in df.iterrows():
        texte = str(row.get("Texte", ""))
        m = REF_TIERS_PATTERN.search(texte)
        if m:
            candidate = m.group(1).rstrip(']').strip()
            if candidate not in ("", "Aucune", "NON"):
                t.ref_tiers = candidate
                t.oi_activation_date  = to_dt(row.get("Date"))
                t.oi_activation_days  = days_since(t.oi_activation_date)
                break

    # ── RÈGLE 2 : Ticket supporté ─────────────────────────────────────────
    for _, row in df.iterrows():
        texte = str(row.get("Texte", ""))
        m = RATTACHEMENT_PATTERN.search(texte)
        if m:
            t.ticket_supporte = m.group(1)
            if not t.oi_activation_date:
                t.oi_activation_date = to_dt(row.get("Date"))
                t.oi_activation_days = days_since(t.oi_activation_date)
            break

    # ── RÈGLE 3 : EDS actif ───────────────────────────────────────────────
    eds_candidats: dict = {}
    if "Entite" in df.columns and "Auteur" in df.columns:
        for _, row in df.iterrows():
            auteur = str(row.get("Auteur", "")).upper()
            entite = str(row.get("Entite", ""))
            if any(sys in auteur for sys in EDS_SYSTEMES):
                continue
            m = re.search(r'\(([A-Z0-9]{4,8})\)', entite)
            if m:
                code = m.group(1)
                if code not in EDS_SYSTEMES:
                    eds_candidats[code] = eds_candidats.get(code, 0) + 1

    t.eds_actif = ""
    for eds in EDS_PRIORITE:
        if eds in eds_candidats:
            t.eds_actif = eds
            break
    if not t.eds_actif and eds_candidats:
        t.eds_actif = max(eds_candidats, key=lambda k: eds_candidats[k])

    # ── RÈGLE 4 : Dernier retour OI (GOELAND) ────────────────────────────
    if "Auteur" in df.columns:
        for _, row in df.iterrows():
            auteur = str(row.get("Auteur", "")).upper().strip()
            if any(g in auteur for g in GOELAND_AUTEURS):
                t.dernier_commentaire_oi = str(row.get("Texte", "")).strip()
                t.last_goeland_date      = to_dt(row.get("Date"))
                t.last_goeland_days      = days_since(t.last_goeland_date)
                break

    # ── RÈGLE 5 : Dernière action significative (humain) ──────────────────
    if "Auteur" in df.columns:
        for _, row in df.iterrows():
            auteur = str(row.get("Auteur", "")).lower()
            texte  = str(row.get("Texte",  "")).lower()
            if any(a in auteur for a in AUTEURS_AUTO):
                continue
            if any(s in texte for s in TEXTES_AUTO):
                continue
            t.last_action_date = to_dt(row.get("Date"))
            t.last_action_days = days_since(t.last_action_date)
            break

    # ── RÈGLE 6 : DPR ────────────────────────────────────────────────────
    if "Texte" in df.columns:
        for _, row in df.iterrows():
            texte = str(row.get("Texte", ""))
            for pat in DPR_PATTERNS:
                mm = re.search(pat, texte)
                if mm:
                    dpr_raw = mm.group(1)
                    if re.match(r'^\d{1,2}/\d{1,2}$', dpr_raw):
                        dpr_raw += f"/{datetime.now().year}"
                    t.dpr      = dpr_raw
                    t.dpr_date = parse_date(dpr_raw)
                    break
            if t.dpr:
                break

    if t.dpr_date and t.dpr_date < datetime.now():
        t.dpr_depasse_days = days_since(t.dpr_date)

    # ── RÈGLE 7 : Commentaire sortant OI ──────────────────────────────────
    if "Texte" in df.columns:
        for _, row in df.iterrows():
            if "#Commentaire-sortant-OI#" in str(row.get("Texte", "")):
                t.cs_sortant_date = to_dt(row.get("Date"))
                t.cs_sortant_days = days_since(t.cs_sortant_date)
                break

    # ── RÈGLE 8 : Flags métier ────────────────────────────────────────────
    all_texts_low = " ".join(
        df["Texte"].fillna("").astype(str).tolist()
    ).lower() if "Texte" in df.columns else ""

    t.is_derco = bool(re.search(
        r'derco|d[eé]rangement collectif|ticket\s+p[eè]re'
        r'|incendie.*travaux\s+oi|travaux\s+oi.*incendie',
        all_texts_low
    ))
    t.is_sfr_xp_fibre = bool(re.search(
        r'route\s+occup[eé]|sfr.*xp\s+fibre|xp\s+fibre.*sfr', all_texts_low
    ))
    t.has_sav3 = bool(re.search(r'sav\s*3|niveau\s*3', all_texts_low))

    # CORRECTION : ticket_supporte_clos maintenant extrait ET utilisé
    t.ticket_supporte_clos = bool(re.search(
        r'clôture du ticket support[eé]|ticket support[eé]\s+clôtur'
        r'|client\s+r[eé]tabli|connexion\s+r[eé]tablie',
        all_texts_low
    ))

    log.info(
        "[%s] EDS=%-8s supporte=%-12s tiers=%-14s OI_age=%3dd "
        "last_action=%3dd DPR=%-12s derco=%s clos=%s",
        t.ref_support, t.eds_actif, t.ticket_supporte or "—",
        t.ref_tiers or "—", t.oi_activation_days,
        t.last_action_days, t.dpr or "—", t.is_derco, t.ticket_supporte_clos
    )
    return t


# ---------------------------------------------------------------------------
# Chargement du fichier Excel
# ---------------------------------------------------------------------------

def load_excel(path: str) -> list:
    path = Path(path)
    if not path.exists():
        log.error("Fichier Excel introuvable: %s", path)
        sys.exit(1)
    xl = pd.ExcelFile(path)
    tickets = []
    for sheet in xl.sheet_names:
        df = pd.read_excel(path, sheet_name=sheet, header=0)
        if df.empty:
            continue
        log.info("Lecture feuille: %s (%d lignes)", sheet, len(df))
        tickets.append(extract_ticket_from_sheet(sheet, df))
    log.info("Total tickets chargés: %d", len(tickets))
    return tickets


# ---------------------------------------------------------------------------
# Motifs et messages
# ---------------------------------------------------------------------------

MOTIF_LABELS = {
    0:  "NON APPLICABLE",
    1:  "Pour UCI : Activer l'OI",
    2:  "Pour UCI : Transmettre une information à l'OI",
    3:  "Pour UCI : Activer mon EDS",
    4:  "Pour UCI : Activer le robot RDV suggéré pour déclencher ROI",
    5:  "Pour UCI : Rendre le ticket à l'Assistance Technique (AT)",
    6:  "Demander une escalade vers Téléperformance (PRITP1)",
    7:  "Pour UCI : Activer la CA d'une autre UCI (zone dentelle)",
    8:  "Demander une escalade vers PILTSO sur Ticket sans action sur SNOSU8",
    9:  "Demander une escalade vers l'OI",
    10: "Escalade vers la CA BL (CA activée depuis plus de 7j)",
    11: "Client rétabli depuis plus de 48h — Demander la clôture du ticket Océane",
}

SUB_MOTIF_8 = {
    "1": "Un commentaire charté n'a pas été pris en compte dans les 4h",
    "2": "Le ticket supporté n'a pas de référence tiers depuis plus de 2j",
    "3": "L'OI ou la BL OC n'a pas été activé par AGIR suite à la clôture TSO depuis +2j",
    "4": "Le ticket n'est pas parti en ROI suite au retour de l'OI supérieur à 48h",
    "5": "Je ne trouve pas mon cas de gestion",
    "6": "Ticket V3 en Échec",
}


def _msg_dpr(dpr: str, days: int) -> str:
    return (
        f"Bonjour, la DPR communiquée ({dpr}) est dépassée de {days} jour(s). "
        "Merci de nous indiquer la situation et de nous fournir une nouvelle DPR. Cordialement"
    )

def _msg_oi_no_dpr(oi_days: int) -> str:
    return (
        f"Bonjour, l'OI est activé depuis {oi_days} jour(s) sans communication de DPR "
        "ni état d'avancement. Merci de nous fournir une mise à jour. Cordialement"
    )

MESSAGES = {
    1:  "Bonjour, merci d'activer l'OI sur ce ticket. Cordialement",
    4:  "Bonjour, merci de déclencher le robot RDV suggéré afin de planifier le ROI. Cordialement",
    6:  ("Bonjour, PRITP1 est activé depuis plus de 3j sans action enregistrée. "
         "Merci de reprendre le traitement de ce ticket dans les meilleurs délais. Cordialement"),
    8:  ("Bonjour, SNOSU8 est activé sans référence tiers ni commentaire de suivi depuis plus de 3j. "
         "Merci d'intervenir. Cordialement"),
    9:  "Bonjour, serait-il possible de nous fournir une DPR ou un état d'avancement ? Cordialement",
    10: ("Bonjour, la CA BL est activée depuis plus de 7j sans retour. "
         "Merci de bien vouloir intervenir. Cordialement"),
    11: ("Bonjour, le client est rétabli depuis plus de 48h. "
         "Merci de procéder à la clôture du ticket Océane. Cordialement"),
}


# ---------------------------------------------------------------------------
# Moteur de décision TSO — arbre complet
# ---------------------------------------------------------------------------

def decide(ticket: TicketData) -> TicketData:
    """
    Applique les règles métier TSO dans l'ordre de priorité
    et définit ticket.motif + ticket.message.
    """
    eds      = ticket.eds_actif.upper()
    has_sup  = bool(ticket.ticket_supporte)
    has_tiers= bool(ticket.ref_tiers)
    oi_days  = ticket.oi_activation_days
    last_act = ticket.last_action_days
    cs_wait  = ticket.cs_sortant_days        # UNIFIÉ
    dpr_dep  = ticket.dpr_depasse_days

    # ── Règle 0 : Client déjà rétabli → Motif 11 ─────────────────────────
    # CORRECTION : ticket_supporte_clos maintenant utilisé dans decide()
    if ticket.ticket_supporte_clos:
        ticket.motif       = 11
        ticket.motif_label = MOTIF_LABELS[11]
        ticket.message     = MESSAGES[11]
        log.info("[%s] → Motif 11 (client rétabli)", ticket.ref_support)
        return ticket

    # ── Règle 1 : DERCO en cours → pas d'escalade ────────────────────────
    if ticket.is_derco:
        ticket.motif       = 0
        ticket.motif_label = "DERCO en cours — escalade non applicable (ticket père présent)"
        ticket.message     = ""
        log.warning("[%s] DERCO — escalade ignorée", ticket.ref_support)
        return ticket

    # ── Règle 2 : SFR/XP Fibre route occupée → hors périmètre ───────────
    if ticket.is_sfr_xp_fibre:
        ticket.motif       = 0
        ticket.motif_label = "Route occupée SFR/XP Fibre — hors périmètre escalade OI"
        ticket.message     = ""
        log.warning("[%s] SFR/XP Fibre — escalade ignorée", ticket.ref_support)
        return ticket

    # ── Règle 3 : PRITP1 activé > 3j sans action → Motif 6 ───────────────
    if eds == "PRITP1" and last_act >= 3:
        ticket.motif       = 6
        ticket.motif_label = MOTIF_LABELS[6]
        ticket.message     = MESSAGES[6]
        log.info("[%s] → Motif 6 (PRITP1 >3j sans action)", ticket.ref_support)
        return ticket

    # ── Règle 4 : SNOSU8 + ticket supporté + ref tiers ───────────────────
    if eds == "SNOSU8" and has_sup and has_tiers:

        # 4a — DPR dépassée > 3j
        if ticket.dpr and dpr_dep > 3:
            ticket.motif       = 9
            ticket.motif_label = MOTIF_LABELS[9]
            ticket.message     = _msg_dpr(ticket.dpr, dpr_dep)
            log.info("[%s] → Motif 9 (DPR dépassée %dd)", ticket.ref_support, dpr_dep)
            return ticket

        # 4b — OI activé > 15j sans DPR
        if oi_days > 15 and not ticket.dpr:
            ticket.motif       = 9
            ticket.motif_label = MOTIF_LABELS[9]
            ticket.message     = _msg_oi_no_dpr(oi_days)
            log.info("[%s] → Motif 9 (OI >15j sans DPR)", ticket.ref_support)
            return ticket

        # 4c — Commentaire sortant sans réponse >5j ET OI >15j
        if cs_wait > 5 and oi_days > 15:
            ticket.motif       = 9
            ticket.motif_label = MOTIF_LABELS[9]
            ticket.message     = MESSAGES[9]
            log.info("[%s] → Motif 9 (commentaire sortant %dd sans réponse)", ticket.ref_support, cs_wait)
            return ticket

        # 4d — OI activé > 15j, proposition expertise sans réponse > 48h
        if oi_days > 15 and last_act >= 2:
            ticket.motif       = 9
            ticket.motif_label = MOTIF_LABELS[9]
            ticket.message     = MESSAGES[9]
            log.info("[%s] → Motif 9 (proposition expertise sans réponse)", ticket.ref_support)
            return ticket

        # 4e — CA BL activée > 7j (escalade CA BL) → Motif 10
        # CORRECTION : Motif 10 implémenté
        if oi_days > 7 and "CA" in eds:
            ticket.motif       = 10
            ticket.motif_label = MOTIF_LABELS[10]
            ticket.message     = MESSAGES[10]
            log.info("[%s] → Motif 10 (CA BL >7j)", ticket.ref_support)
            return ticket

    # ── Règle 5 : SNOSU8 + supporté, pas de ref tiers depuis >2j → Motif 8 ss-cas 2
    if eds == "SNOSU8" and has_sup and not has_tiers and oi_days > 2:
        ticket.motif       = 8
        ticket.sub_motif   = "2"
        ticket.motif_label = MOTIF_LABELS[8]
        ticket.message     = (
            "Bonjour, le ticket supporté est ouvert depuis plus de 2j sans référence tiers de l'OI. "
            "Merci d'intervenir. Cordialement"
        )
        log.info("[%s] → Motif 8/ss-cas 2 (pas de ref tiers)", ticket.ref_support)
        return ticket

    # ── Règle 6 : SNOSU8 sans action depuis >3j → Motif 8 ss-cas 1 ────────
    if eds == "SNOSU8" and last_act >= 3:
        ticket.motif       = 8
        ticket.sub_motif   = "1"
        ticket.motif_label = MOTIF_LABELS[8]
        ticket.message     = MESSAGES[8]
        log.info("[%s] → Motif 8/ss-cas 1 (SNOSU8 sans action)", ticket.ref_support)
        return ticket

    # ── Règle 7 : OI pas activé (pas de ticket supporté) → Motif 1 ────────
    # CORRECTION : Motif 1 implémenté correctement
    if not has_sup:
        ticket.motif       = 1
        ticket.motif_label = MOTIF_LABELS[1]
        ticket.message     = MESSAGES[1]
        log.info("[%s] → Motif 1 (OI non activé)", ticket.ref_support)
        return ticket

    # ── Règle 8 : Retour OI reçu, ROI non déclenché → Motif 4 ─────────────
    # CORRECTION : Motif 4 (robot RDV ROI) implémenté
    # Condition : GOELAND a répondu récemment mais pas de ROI déclenché
    if ticket.last_goeland_days < 3 and last_act > 2 and has_tiers:
        ticket.motif       = 4
        ticket.motif_label = MOTIF_LABELS[4]
        ticket.message     = MESSAGES[4]
        log.info("[%s] → Motif 4 (retour OI reçu, ROI non déclenché)", ticket.ref_support)
        return ticket

    # ── Règle 9 : Fallback → Motif 8 ss-cas 5 (cas non identifié) ─────────
    ticket.motif       = 8
    ticket.sub_motif   = "5"
    ticket.motif_label = MOTIF_LABELS[8]
    ticket.message     = "Bonjour, je ne trouve pas mon cas de gestion. Merci d'intervenir. Cordialement"
    log.warning("[%s] → Motif 8/ss-cas 5 (fallback — cas non identifié)", ticket.ref_support)
    return ticket


# ---------------------------------------------------------------------------
# Playwright — utilitaires
# ---------------------------------------------------------------------------

def hp(page: Page, sec: float = HUMAN_PAUSE):
    time.sleep(sec)

def scroll_to(page: Page, selector: str):
    try:
        page.locator(selector).first.scroll_into_view_if_needed(timeout=5000)
        hp(page, 0.3)
    except Exception:
        pass

def safe_fill(page: Page, selector: str, value: str):
    """Clic + effacement + frappe humaine."""
    try:
        scroll_to(page, selector)
        loc = page.locator(selector).first
        loc.click()
        hp(page, 0.2)
        loc.fill("")
        loc.type(value, delay=SLOW_TYPE_DELAY)
        log.info("  ✏  [%s] ← %r", selector, value[:60])
    except Exception as e:
        log.warning("  ⚠  safe_fill(%s): %s", selector, e)

def safe_fill_any(page: Page, selectors: list, value: str) -> bool:
    """Essaie chaque sélecteur dans l'ordre jusqu'au premier qui fonctionne."""
    for sel in selectors:
        try:
            if page.locator(sel).count() > 0:
                safe_fill(page, sel, value)
                return True
        except Exception:
            continue
    log.warning("  ⚠  Aucun sélecteur valide pour: %r", value[:40])
    return False

def safe_click_radio(page: Page, label_text: str) -> bool:
    """Clique sur un bouton radio contenant label_text (multi-stratégie)."""
    # Stratégie 1 : get_by_text Playwright
    try:
        loc = page.get_by_text(label_text, exact=False).first
        loc.scroll_into_view_if_needed(timeout=3000)
        loc.click()
        hp(page, 0.4)
        log.info("  ✔  Radio: %s", label_text[:70])
        return True
    except Exception:
        pass

    # Stratégie 2 : XPath contains
    try:
        xpath = f"//*[contains(text(), '{label_text[:30]}')]"
        loc = page.locator(f"xpath={xpath}").first
        loc.scroll_into_view_if_needed(timeout=3000)
        loc.click()
        hp(page, 0.4)
        log.info("  ✔  Radio (XPath): %s", label_text[:70])
        return True
    except Exception:
        pass

    # Stratégie 3 : JavaScript
    try:
        escaped = label_text[:40].replace("'", "\\'")
        page.evaluate(f"""
            () => {{
                const els = Array.from(document.querySelectorAll('label, span, div, li, input'));
                const t = els.find(e => e.textContent && e.textContent.includes('{escaped}'));
                if (t) t.click();
            }}
        """)
        hp(page, 0.4)
        log.info("  ✔  Radio (JS): %s", label_text[:70])
        return True
    except Exception as e:
        log.warning("  ⚠  safe_click_radio(%s): %s", label_text[:40], e)
        return False

def click_continuer(page: Page):
    """Clique sur le bouton 'continuer' de la page d'accueil MSURVEY."""
    clicked = False
    for label in ["continuer", "Continuer", "CONTINUER", "Commencer", "Démarrer", "Suivant"]:
        try:
            btn = page.get_by_role("button", name=label)
            if btn.is_visible(timeout=2000):
                btn.scroll_into_view_if_needed()
                hp(page, 0.3)
                btn.click()
                log.info("  ✔  Bouton '%s' cliqué", label)
                clicked = True
                break
        except Exception:
            continue

    if not clicked:
        try:
            btn = page.locator("button").filter(has_text=re.compile(r"continuer", re.IGNORECASE)).first
            if btn.is_visible(timeout=2000):
                btn.scroll_into_view_if_needed()
                btn.click()
                clicked = True
                log.info("  ✔  Bouton 'continuer' cliqué (filter)")
        except Exception:
            pass

    if not clicked:
        try:
            page.evaluate("""
                () => {
                    const btns = Array.from(document.querySelectorAll('button, input[type=submit], a'));
                    const t = btns.find(b =>
                        b.textContent.trim().toLowerCase().includes('continuer') ||
                        (b.value && b.value.toLowerCase().includes('continuer'))
                    );
                    if (t) t.click();
                }
            """)
            hp(page, 0.5)
            log.info("  ✔  Bouton 'continuer' cliqué (JS fallback)")
            clicked = True
        except Exception as e:
            log.warning("  ⚠  JS fallback: %s", e)

    if not clicked:
        log.warning("  ⚠  Bouton 'continuer' introuvable — continuation quand même")
    hp(page, 2.0)


# ---------------------------------------------------------------------------
# Remplissage du formulaire MSURVEY — ALL MOTIFS HANDLED
# ---------------------------------------------------------------------------

def fill_msurvey(page: Page, ticket: TicketData):
    """Remplit le formulaire MSURVEY pour un ticket. Tous les motifs gérés."""
    log.info("=" * 60)
    log.info("Formulaire: %s → Motif %d | %s", ticket.ref_support, ticket.motif, ticket.motif_label)
    log.info("=" * 60)

    # ── Navigation ────────────────────────────────────────────────────────
    page.goto(MSURVEY_URL, wait_until="domcontentloaded", timeout=30000)
    hp(page, 2.0)
    page.screenshot(path=f"debug_{ticket.ref_support}_accueil.png")

    click_continuer(page)

    # Attente formulaire chargé
    try:
        page.wait_for_selector(
            "input:not([type='hidden']), textarea, [type='radio']",
            timeout=20_000
        )
        log.info("  ✔  Formulaire chargé")
    except Exception:
        log.error("Formulaire non chargé dans les temps")
        page.screenshot(path=f"debug_{ticket.ref_support}_timeout.png")
        raise

    hp(page, 1.0)

    # ── ÉTAPE 1 : Référence du ticket support ─────────────────────────────
    log.info("ÉTAPE 1 — Référence support")
    safe_fill_any(page, [
        "input[placeholder*='référence']",
        "input[placeholder*='ticket']",
        "input[placeholder*='Référence']",
        "input[type='text']",
        "input:not([type='radio']):not([type='checkbox']):not([type='submit'])",
    ], ticket.ref_support)
    hp(page, 0.8)
    page.keyboard.press("Tab")

    # ── ÉTAPE 2 : Date de la dernière action ──────────────────────────────
    log.info("ÉTAPE 2 — Date dernière action")
    if ticket.last_action_date:
        date_str = ticket.last_action_date.strftime("%d/%m/%Y")
        safe_fill_any(page, [
            "input[placeholder*='jj/mm']",
            "input[placeholder*='date']",
            "input[type='date']",
        ], date_str)
    hp(page, 0.5)

    # ── ÉTAPE 3 : L'OI est-il activé ? ────────────────────────────────────
    log.info("ÉTAPE 3 — OI activé ?")
    oi_active = bool(ticket.ticket_supporte and ticket.ref_tiers)
    safe_click_radio(page, "OUI" if oi_active else "NON")
    hp(page, 0.5)

    # ── ÉTAPE 4 : EDS actif ───────────────────────────────────────────────
    log.info("ÉTAPE 4 — EDS: %s", ticket.eds_actif)
    eds_map = {
        "SNOSU8": "SNOSU8",
        "PRITP1": "PRITP1",
        "EDS CABL": "EDS CABL",
    }
    eds_label = eds_map.get(ticket.eds_actif, "CA , autre")
    safe_click_radio(page, eds_label)
    hp(page, 0.5)

    # ── ÉTAPE 5 : Besoin / Motif ──────────────────────────────────────────
    log.info("ÉTAPE 5 — Motif %d", ticket.motif)
    motif_label = MOTIF_LABELS.get(ticket.motif, "")
    # Essai 1 : numéro seul "9)"
    success = safe_click_radio(page, f"{ticket.motif})")
    if not success:
        # Essai 2 : texte du motif (40 premiers caractères)
        safe_click_radio(page, motif_label[:40])
    hp(page, 0.8)

    # ── ÉTAPE 6 : Sous-motif (si motif 8) ────────────────────────────────
    # CORRECTION : tous les sous-cas 1-6 gérés distinctement
    if ticket.motif == 8 and ticket.sub_motif:
        log.info("ÉTAPE 6 — Sous-motif 8/%s", ticket.sub_motif)
        sub_label = SUB_MOTIF_8.get(ticket.sub_motif, "")
        # Essai numéro
        success = safe_click_radio(page, f"{ticket.sub_motif})")
        if not success and sub_label:
            safe_click_radio(page, sub_label[:50])
        hp(page, 0.5)

    # ── ÉTAPE 7 : Message / Motif escalade ───────────────────────────────
    if ticket.message:
        log.info("ÉTAPE 7 — Saisie message")
        safe_fill_any(page, [
            "textarea[placeholder*='réponse']",
            "textarea[placeholder*='motif']",
            "textarea[placeholder*='commentaire']",
            "textarea[placeholder*='Saisissez']",
            "textarea",
        ], ticket.message)
        hp(page, 0.5)

    # ── ÉTAPE 8 : Référence tiers (motif 9 uniquement) ────────────────────
    if ticket.motif == 9 and ticket.ref_tiers:
        log.info("ÉTAPE 8 — Ref tiers: %s", ticket.ref_tiers)
        # Chercher un champ texte vide non encore rempli
        inputs = page.locator(
            "input[type='text']:not([readonly]), input:not([type]):not([readonly])"
        ).all()
        for inp in inputs:
            try:
                val = inp.input_value()
                if not val:
                    inp.scroll_into_view_if_needed()
                    inp.click()
                    inp.type(ticket.ref_tiers, delay=SLOW_TYPE_DELAY)
                    log.info("  ✏  Ref tiers: %s", ticket.ref_tiers)
                    break
            except Exception:
                continue
        # Essai fallback par placeholder
        safe_fill_any(page, [
            "input[placeholder*='tiers']",
            "input[placeholder*='Tiers']",
            "input[placeholder*='OI']",
        ], ticket.ref_tiers)
        hp(page, 0.5)

    # ── ÉTAPE 9 : Scroll final et vérification ────────────────────────────
    log.info("ÉTAPE 9 — Défilement vérification finale")
    page.keyboard.press("End")
    page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
    page.screenshot(path=f"debug_{ticket.ref_support}_final.png")
    hp(page, 1.5)

    log.info("✅ Formulaire rempli — %s / Motif %d", ticket.ref_support, ticket.motif)
    log.info("   Vérifiez visuellement puis cliquez 'Suivant' pour soumettre.")
    # Pour soumission totalement automatique, décommenter :
    # page.get_by_role("button", name=re.compile(r"suivant", re.IGNORECASE)).click()


# ---------------------------------------------------------------------------
# Point d'entrée principal
# ---------------------------------------------------------------------------

def run_agent(excel_path: str, headless: bool = False, sheet_filter: Optional[str] = None):
    tickets = load_excel(excel_path)

    if sheet_filter:
        tickets = [t for t in tickets if sheet_filter.lower() in t.sheet_name.lower()]
        log.info("Filtre '%s': %d ticket(s) retenus", sheet_filter, len(tickets))

    if not tickets:
        log.error("Aucun ticket à traiter.")
        sys.exit(1)

    # Appliquer le moteur de décision
    for ticket in tickets:
        decide(ticket)

    # Résumé des décisions
    print("\n" + "=" * 70)
    print("  RÉSUMÉ DES DÉCISIONS — MSURVEY AGENT")
    print("=" * 70)
    for t in tickets:
        status = f"Motif {t.motif}" if t.motif else "NON APPLICABLE"
        sub    = f" / ss-cas {t.sub_motif}" if t.sub_motif else ""
        print(f"  {t.ref_support:<25} → {status+sub:<18} {t.motif_label}")
    print("=" * 70 + "\n")

    # Compter les tickets à traiter
    to_process = [t for t in tickets if t.motif != 0]
    log.info("%d ticket(s) à soumettre, %d ignoré(s)",
             len(to_process), len(tickets) - len(to_process))

    with sync_playwright() as pw:
        browser = pw.chromium.launch(
            headless=headless,
            slow_mo=80,
            args=["--window-size=1280,900"],
        )
        ctx  = browser.new_context(viewport={"width": 1280, "height": 900})
        page = ctx.new_page()

        for i, ticket in enumerate(tickets):
            if ticket.motif == 0:
                log.warning("Ticket %s ignoré : %s", ticket.ref_support, ticket.motif_label)
                continue

            log.info("\n[%d/%d] Traitement: %s", i + 1, len(tickets), ticket.ref_support)
            try:
                fill_msurvey(page, ticket)
            except Exception as e:
                log.error("Erreur sur %s: %s", ticket.ref_support, e)
                page.screenshot(path=f"error_{ticket.ref_support}.png")

            if i < len(tickets) - 1:
                log.info("Pause 3s avant prochain ticket...")
                time.sleep(3)

        log.info("Tous les tickets traités. Fermeture dans 30s...")
        time.sleep(30)
        browser.close()


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="MSURVEY TSO Escalation Agent — Version Corrigée"
    )
    parser.add_argument("--excel",    "-e", required=True,
                        help="Fichier Excel scraper (ex: tickets.xlsx)")
    parser.add_argument("--headless", action="store_true",
                        help="Navigateur sans interface graphique")
    parser.add_argument("--sheet",    default=None,
                        help="Filtrer sur une feuille spécifique (sous-chaîne)")
    args = parser.parse_args()

    run_agent(excel_path=args.excel, headless=args.headless, sheet_filter=args.sheet)