"""
MSURVEY TSO Escalation Agent — v5 (refonte complète)
=====================================================
Input  : commentaires_*.xlsx  (multi-feuilles, 1 feuille = 1 ticket)
Output : formulaire MSURVEY rempli via Playwright (navigateur visible)

Usage:
    python agent5.py --comments commentaires_20260423.xlsx
    python agent5.py --comments commentaires_20260423.xlsx --ticket 2601Z92833
"""

import argparse
import io
import logging
import re
import sys
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Optional

import numpy as np
import pandas as pd
from playwright.sync_api import sync_playwright

# =============================================================================
# LOGGING
# =============================================================================

_stream = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%H:%M:%S",
    handlers=[logging.FileHandler("agent5.log", encoding="utf-8")],
)
log = logging.getLogger("msurvey5")
log.addHandler(logging.StreamHandler(_stream))
log.propagate = False

# =============================================================================
# CONSTANTES
# =============================================================================

MSURVEY_URL = "https://msurvey.orange.com/Escalade_PILTSO?k=85546b9d060621c5"
NOW = datetime.now()

# =============================================================================
# MODÈLE DE DONNÉES
# =============================================================================

@dataclass
class Ticket:
    # Identifiant
    ref_support: str = ""           # = nom de la feuille Excel

    # Données extraites des commentaires GOELAND
    ticket_supporte: str = ""       # numéro après "supporté ("
    ref_tiers: str = ""             # référence tiers OI
    oi_activation_date: Optional[datetime] = None
    oi_activation_days: int = 0

    last_goeland_date: Optional[datetime] = None
    last_goeland_text: str = ""
    last_goeland_days: int = 0

    dpr_date: Optional[datetime] = None
    dpr_depasse_days: int = 0

    commentaire_sortant_date: Optional[datetime] = None
    commentaire_sortant_text: str = ""
    commentaire_sortant_days: int = 0   # jours ouvrés

    # DRC Téléperformance (motif 6)
    has_drc: bool = False
    drc_deadline: Optional[datetime] = None
    drc_depasse_days: int = 0           # jours ouvrés

    # KO IPSITE (motif 2 / motif 8 sous-motif 2)
    has_ko_ipsite: bool = False
    ko_ipsite_date: Optional[datetime] = None
    ko_ipsite_days: int = 0

    # EDS (lu dans interventions.xlsx ou colonne entité)
    eds_actif: str = "SNOSU8"

    # Flags d'exclusion
    is_derco: bool = False
    is_sfr_xp_fibre: bool = False

    # Client rétabli (motif 11)
    is_client_retabli: bool = False
    client_retabli_days: int = 0

    # Décision
    motif: int = 0
    sous_motif: str = ""
    message: str = ""
    skip_reason: str = ""

# =============================================================================
# UTILITAIRES
# =============================================================================

def _jours_ouvres(start: datetime, end: datetime) -> int:
    """Nombre de jours ouvrés (lun–ven) entre deux dates."""
    if start is None or end is None:
        return 0
    try:
        return max(0, int(np.busday_count(start.date(), end.date())))
    except Exception:
        return 0


def _parse_date(val) -> Optional[datetime]:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    if isinstance(val, datetime):
        return val
    for fmt in ("%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M", "%d/%m/%Y",
                "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
        try:
            return datetime.strptime(str(val).strip(), fmt)
        except ValueError:
            pass
    return None


def _is_goeland(auteur: str) -> bool:
    return bool(re.search(r"goeland|rlcgoeland", auteur, re.IGNORECASE))


def _is_consultant(auteur: str) -> bool:
    """True si l'auteur est un consultant OC (One-Pilot, Amaris-Nat, nom propre)."""
    if re.search(r"one.?pilot|amaris.?nat", auteur, re.IGNORECASE):
        return True
    # Nom Prénom : deux mots commençant par une majuscule
    return bool(re.match(r"^[A-ZÉÀÈÙÂÊÎÔÛÄËÏÖÜ][a-zéàèùâêîôûäëïöü]+ "
                         r"[A-ZÉÀÈÙÂÊÎÔÛÄËÏÖÜ][a-zéàèùâêîôûäëïöü]+$",
                         auteur.strip()))

# =============================================================================
# PARSEUR EXCEL — UN TICKET = UNE FEUILLE
# =============================================================================

def parse_ticket(sheet_name: str, df: pd.DataFrame) -> Ticket:
    """
    Extrait toutes les informations d'une feuille Excel (ticket Océane).

    Colonnes attendues (insensible à la casse) :
        Date, Type, Opération, Auteur, Entité, Texte du commentaire
    """
    t = Ticket(ref_support=sheet_name)

    # ── Normaliser les colonnes ──────────────────────────────────────────────
    df = df.copy()
    df.columns = [str(c).strip().lower() for c in df.columns]

    col_date   = next((c for c in df.columns if "date" in c), None)
    col_auteur = next((c for c in df.columns if "auteur" in c), None)
    col_texte  = next((c for c in df.columns if "texte" in c or "commentaire" in c), None)
    col_entite = next((c for c in df.columns if "entit" in c), None)
    col_action = next((c for c in df.columns if "action" in c), None)

    if not (col_date and col_auteur and col_texte):
        log.warning(f"[{sheet_name}] colonnes manquantes — ticket ignoré")
        return t

    df[col_date] = pd.to_datetime(df[col_date], dayfirst=True, errors="coerce")
    df = df.dropna(subset=[col_date]).sort_values(col_date).reset_index(drop=True)

    # ── Sous-ensemble GOELAND ────────────────────────────────────────────────
    mask_goeland = df[col_auteur].apply(lambda x: _is_goeland(str(x)))
    df_goeland   = df[mask_goeland]

    # ── 1. Dernier commentaire GOELAND ───────────────────────────────────────
    if not df_goeland.empty:
        last = df_goeland.iloc[-1]
        t.last_goeland_date = _parse_date(last[col_date])
        t.last_goeland_text = str(last[col_texte]).strip()
        if t.last_goeland_date:
            t.last_goeland_days = (NOW - t.last_goeland_date).days

    # ── 2. Ticket supporté + date OI + ref tiers ─────────────────────────────
    for _, row in df_goeland.iterrows():
        texte = str(row[col_texte])

        # "rattachement support (XXXX) / supporté (YYYY)"
        m = re.search(
            r"rattachement support\s*\(\S+\)\s*/\s*support[ée]\s*\((\w+)\)",
            texte, re.IGNORECASE)
        if m and not t.ticket_supporte:
            t.ticket_supporte = m.group(1)
            t.oi_activation_date = _parse_date(row[col_date])
            if t.oi_activation_date:
                t.oi_activation_days = (NOW - t.oi_activation_date).days

        # "Activation OI - Référence tiers : XXXXXXX"
        m2 = re.search(
            r"[Rr][eé]f[eé]rence tiers\s*[:\-]\s*([A-Za-z][A-Za-z0-9]{4,20})",
            texte)
        if m2 and not t.ref_tiers:
            t.ref_tiers = m2.group(1).strip()

        # KO IPSITE
        if re.search(r"ko\s+ipsite", texte, re.IGNORECASE):
            d = _parse_date(row[col_date])
            if d and (t.ko_ipsite_date is None or d > t.ko_ipsite_date):
                t.has_ko_ipsite = True
                t.ko_ipsite_date = d
                t.ko_ipsite_days = (NOW - d).days

    # ── 3. DPR ───────────────────────────────────────────────────────────────
    # Formats réels observés :
    #   GOELAND : "INFO : Date Prévisionnelle de Rétablissement 26/09/2023 00:00:00"
    #   AGIR    : "#Suivi client#: ...date de rétablissement prévisionnelle : 18/07/2023"
    #   Ancien  : "DPR au 18/07/2023" ou "DPR : 18/07/2023"
    _DPR_PATTERNS = [
        r"Date\s+Pr[eé]visionnelle\s+de\s+R[eé]tablissement\s+(\d{1,2}/\d{2}/\d{4})",
        r"r[eé]tablissement\s+pr[eé]visionnelle?\s*[:\-]\s*(\d{1,2}/\d{2}/\d{4})",
        r"[Dd][Pp][Rr]\s*(?:au|:)?\s*(\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4})",
    ]
    for _, row in df.iterrows():
        texte = str(row[col_texte])
        for pat in _DPR_PATTERNS:
            m = re.search(pat, texte)
            if m:
                dpr = _parse_date(m.group(1).replace("-", "/"))
                if dpr:
                    t.dpr_date = dpr
                    if dpr < NOW:
                        t.dpr_depasse_days = (NOW - dpr).days
                break
        if t.dpr_date:
            break

    # ── 4. Commentaire sortant OI (par un consultant) ────────────────────────
    for _, row in df.sort_values(col_date, ascending=False).iterrows():
        texte  = str(row[col_texte])
        auteur = str(row[col_auteur])
        if "#commentaire-sortant-oi#" in texte.lower() and _is_consultant(auteur):
            t.commentaire_sortant_date = _parse_date(row[col_date])
            t.commentaire_sortant_text = texte
            if t.commentaire_sortant_date:
                t.commentaire_sortant_days = _jours_ouvres(t.commentaire_sortant_date, NOW)
            break

    # ── 5. DRC Téléperformance (motif 6) ─────────────────────────────────────
    for _, row in df.iterrows():
        auteur = str(row[col_auteur])
        entite = str(row[col_entite]) if col_entite else ""
        texte  = str(row[col_texte])
        if ("disu-appuis-a-chaud" in auteur.lower() or
                "teleperformance" in entite.upper()):
            m = re.search(
                r"[Dd][Éé]lai\s*[:\-]\s*(\d{1,2}/\d{1,2}/\d{4}\s+\d{2}:\d{2})",
                texte)
            if m:
                drc_d = _parse_date(m.group(1))
                if drc_d:
                    t.has_drc = True
                    t.drc_deadline = drc_d
                    if drc_d < NOW:
                        t.drc_depasse_days = _jours_ouvres(drc_d, NOW)
            break

    # ── 6. Flags d'exclusion & motif 11 ─────────────────────────────────────
    all_text = " ".join(str(v) for v in df[col_texte].fillna(""))

    if re.search(r"derco|d[eé]rangement collectif|ticket p[eè]re", all_text, re.I):
        t.is_derco = True

    if re.search(r"route occup[eé]e|sfr.{0,5}xp.{0,5}fibre", all_text, re.I):
        t.is_sfr_xp_fibre = True

    # Client rétabli : signal via "Action en cours" = TSO-CLIENT EN SERVICE
    # ou via mots-clés dans les commentaires
    retabli_patterns = [
        r"client confirme.{0,40}r[eé]tablissement",
        r"ligne r[eé]tablie?",
        r"fibre\s+ok",
        r"r[eé]tablie?\s+\*{2,}",
    ]
    if col_action:
        for _, row in df.sort_values(col_date, ascending=False).iterrows():
            action_val = str(row.get(col_action, ""))
            if re.search(r"TSO-CLIENT EN SERVICE", action_val, re.I):
                d = _parse_date(row[col_date])
                if d:
                    t.is_client_retabli = True
                    t.client_retabli_days = (NOW - d).days
                break

    if not t.is_client_retabli:
        for _, row in df.sort_values(col_date, ascending=False).iterrows():
            for pat in retabli_patterns:
                if re.search(pat, str(row[col_texte]), re.I):
                    d = _parse_date(row[col_date])
                    if d:
                        t.is_client_retabli = True
                        t.client_retabli_days = (NOW - d).days
                    break
            if t.is_client_retabli:
                break

    return t


def load_eds(interv_path: Path, sheet_name: str) -> str:
    """
    Lit le fichier interventions.xlsx pour déterminer l'EDS actif
    (priorité : SNOSU8 > PRITP1 > EDS CABL > CA).
    """
    try:
        xl = pd.ExcelFile(interv_path)
        sh = sheet_name if sheet_name in xl.sheet_names else xl.sheet_names[0]
        df = xl.parse(sh)
        for _, row in df.iterrows():
            row_str = " ".join(str(v) for v in row.values if pd.notna(v)).upper()
            for eds in ("SNOSU8", "PRITP1", "EDS CABL", "CA"):
                if eds in row_str:
                    return eds
    except Exception:
        pass
    return "SNOSU8"

# =============================================================================
# MOTEUR DE DÉCISION
# =============================================================================

MESSAGES = {
    1:  "Bonjour, merci d'activer l'OI sur ce ticket. Cordialement",
    2:  "Bonjour, merci de transmettre l'information à l'OI. Cordialement",
    6:  ("Bonjour, PRITP1 est activé depuis plus de 3j sans action enregistrée. "
         "Merci de reprendre le traitement. Cordialement"),
    8:  ("Bonjour, SNOSU8 est activé sans ref tiers ni commentaire de suivi depuis plus de 3j. "
         "Merci d'intervenir. Cordialement"),
    9:  "Bonjour, serait-il possible de nous fournir une DPR ou un état d'avancement ? Cordialement",
    11: ("Bonjour, le client est rétabli depuis plus de 48h. "
         "Merci de procéder à la clôture du ticket. Cordialement"),
}


def decide(t: Ticket) -> Ticket:
    """Applique les règles métier TSO et affecte motif + message."""

    # ── Exclusions (pas de MSURVEY) ──────────────────────────────────────────
    if t.is_derco:
        t.skip_reason = "DERCO en cours — pas d'escalade individuelle"
        return t
    if t.is_sfr_xp_fibre:
        t.skip_reason = "Route occupée SFR/XP Fibre — hors périmètre"
        return t

    # ── Motif 11 : client rétabli > 48h ──────────────────────────────────────
    if t.is_client_retabli and t.client_retabli_days >= 2:
        t.motif = 11
        t.message = MESSAGES[11]
        return t

    # ── Motif 6 : PRITP1 + DRC dépassé > 3j ouvrés ──────────────────────────
    if t.has_drc and t.drc_depasse_days >= 3 and t.eds_actif == "PRITP1":
        t.motif = 6
        t.message = MESSAGES[6]
        return t

    # ── Motif 2 : KO IPSITE, ticket supporté ouvert mais pas de ref tiers > 48h
    if (t.ticket_supporte and not t.ref_tiers
            and t.has_ko_ipsite and t.ko_ipsite_days >= 2
            and t.eds_actif == "SNOSU8"):
        t.motif = 2
        t.message = MESSAGES[2]
        return t

    # ── Motif 9 : commentaire sortant sollicitation > 5j ouvrés sans retour OI
    if (t.commentaire_sortant_date and t.commentaire_sortant_days >= 5
            and (t.last_goeland_date is None
                 or t.last_goeland_date < t.commentaire_sortant_date)):
        t.motif = 9
        t.message = MESSAGES[9]
        return t

    # ── Motif 9 : DPR dépassée > 3j ─────────────────────────────────────────
    if t.dpr_date and t.dpr_depasse_days >= 3 and t.ticket_supporte and t.ref_tiers:
        t.motif = 9
        t.message = MESSAGES[9]
        return t

    # ── Motif 9 : OI activé > 15j sans DPR ──────────────────────────────────
    if (t.ticket_supporte and t.ref_tiers
            and t.oi_activation_days >= 15 and not t.dpr_date):
        t.motif = 9
        t.message = MESSAGES[9]
        return t

    # ── Motif 8 sous-motif 2 : SNOSU8 + supporté sans ref tiers > 2j ────────
    if (t.eds_actif == "SNOSU8" and t.ticket_supporte
            and not t.ref_tiers and t.oi_activation_days >= 2):
        t.motif = 8
        t.sous_motif = "2"
        t.message = MESSAGES[8]
        return t

    # ── Motif 8 sous-motif 1 : SNOSU8 sans action > 3j ──────────────────────
    if t.eds_actif == "SNOSU8" and t.last_goeland_days >= 3:
        t.motif = 8
        t.sous_motif = "1"
        t.message = MESSAGES[8]
        return t

    # ── Motif 1 : OI non activé ──────────────────────────────────────────────
    if not t.ticket_supporte or not t.ref_tiers:
        t.motif = 1
        t.message = MESSAGES[1]
        return t

    # ── Fallback ─────────────────────────────────────────────────────────────
    t.motif = 8
    t.sous_motif = "5"
    t.message = MESSAGES[8]
    return t

# =============================================================================
# REMPLISSAGE FORMULAIRE — XPATHs à compléter
# =============================================================================
#
#  Chaque valeur "xpath=TODO_..." est un PLACEHOLDER.
#  Remplacez-la par le vrai XPATH du formulaire MSURVEY (F12 → clic droit → Copier XPath)
#  ou fournissez le HTML outer et le code sera mis à jour automatiquement.
#
# =============================================================================

XPATHS = {
    # ── Champs texte ────────────────────────────────────────────────────────
    "ref_supportee":    "xpath=TODO_REF_SUPPORTEE",    # réf. ticket supporté
    "ref_tiers":        "xpath=TODO_REF_TIERS",        # réf. tiers (ref OI)
    "date_supportee":   "xpath=TODO_DATE_SUPPORTEE",   # date création supporté (jj/mm/aaaa)
    "date_last_action": "xpath=TODO_DATE_LAST_ACTION", # date dernière action  (jj/mm/aaaa)

    # ── Textarea ────────────────────────────────────────────────────────────
    "dernier_com_oi":   "xpath=TODO_DERNIER_COM_OI",   # dernier commentaire OI
    "message":          "xpath=TODO_MESSAGE",          # message d'escalade

    # ── Radios OI activé ? ──────────────────────────────────────────────────
    "oi_oui":           "xpath=TODO_OI_OUI",
    "oi_non":           "xpath=TODO_OI_NON",

    # ── Radios EDS actif ────────────────────────────────────────────────────
    "eds_snosu8":       "xpath=TODO_EDS_SNOSU8",
    "eds_pritp1":       "xpath=TODO_EDS_PRITP1",
    "eds_cabl":         "xpath=TODO_EDS_CABL",
    "eds_ca":           "xpath=TODO_EDS_CA",

    # ── Radios motif (1..11) ────────────────────────────────────────────────
    "motif_1":          "xpath=TODO_MOTIF_1",
    "motif_2":          "xpath=TODO_MOTIF_2",
    "motif_3":          "xpath=TODO_MOTIF_3",
    "motif_4":          "xpath=TODO_MOTIF_4",
    "motif_5":          "xpath=TODO_MOTIF_5",
    "motif_6":          "xpath=TODO_MOTIF_6",
    "motif_7":          "xpath=TODO_MOTIF_7",
    "motif_8":          "xpath=TODO_MOTIF_8",
    "motif_9":          "xpath=TODO_MOTIF_9",
    "motif_10":         "xpath=TODO_MOTIF_10",
    "motif_11":         "xpath=TODO_MOTIF_11",

    # ── Radios sous-motif 8 (1..6) ──────────────────────────────────────────
    "sous_motif_1":     "xpath=TODO_SOUS_MOTIF_1",
    "sous_motif_2":     "xpath=TODO_SOUS_MOTIF_2",
    "sous_motif_3":     "xpath=TODO_SOUS_MOTIF_3",
    "sous_motif_4":     "xpath=TODO_SOUS_MOTIF_4",
    "sous_motif_5":     "xpath=TODO_SOUS_MOTIF_5",
    "sous_motif_6":     "xpath=TODO_SOUS_MOTIF_6",
}

EDS_KEY = {
    "SNOSU8":   "eds_snosu8",
    "PRITP1":   "eds_pritp1",
    "EDS CABL": "eds_cabl",
    "CA":       "eds_ca",
}


def _clic(page, key: str) -> bool:
    xp = XPATHS.get(key, "")
    if "TODO" in xp:
        log.warning(f"    ⚠  XPATH manquant : '{key}' — ignoré")
        return False
    try:
        page.locator(xp).click()
        log.info(f"    ✔  clic → {key}")
        return True
    except Exception as e:
        log.error(f"    ✘  clic '{key}' : {e}")
        return False


def _saisie(page, key: str, valeur: str) -> bool:
    xp = XPATHS.get(key, "")
    if "TODO" in xp:
        log.warning(f"    ⚠  XPATH manquant : '{key}' — ignoré")
        return False
    try:
        loc = page.locator(xp)
        loc.click()
        loc.fill("")
        loc.type(valeur, delay=60)
        log.info(f"    ✔  saisie → {key} : {valeur[:70]}")
        return True
    except Exception as e:
        log.error(f"    ✘  saisie '{key}' : {e}")
        return False


def fill_form(page, t: Ticket):
    log.info(f"[{t.ref_support}] Remplissage — motif {t.motif}"
             + (f" sous-motif {t.sous_motif}" if t.sous_motif else ""))

    # Étape 1 — Référence ticket supporté
    _saisie(page, "ref_supportee", t.ticket_supporte)

    # Étape 2 — Référence tiers (ref OI)
    _saisie(page, "ref_tiers", t.ref_tiers)

    # Étape 3 — Date de création du ticket supporté
    if t.oi_activation_date:
        _saisie(page, "date_supportee", t.oi_activation_date.strftime("%d/%m/%Y"))

    # Étape 4 — Dernier commentaire OI (texte GOELAND)
    _saisie(page, "dernier_com_oi", t.last_goeland_text[:1000])

    # Étape 5 — Date de la dernière action significative
    if t.last_goeland_date:
        _saisie(page, "date_last_action", t.last_goeland_date.strftime("%d/%m/%Y"))

    # Étape 6 — L'OI est-il activé ? OUI / NON
    oi_key = "oi_oui" if (t.ticket_supporte and t.ref_tiers) else "oi_non"
    _clic(page, oi_key)

    # Étape 7 — Quel EDS est actif ?
    _clic(page, EDS_KEY.get(t.eds_actif, "eds_ca"))

    # Étape 8 — Quel est mon besoin ? (motif 1..11)
    _clic(page, f"motif_{t.motif}")

    # Étape 9 — Sous-motif (uniquement pour motif 8)
    if t.motif == 8 and t.sous_motif:
        time.sleep(0.6)   # attendre l'apparition des sous-choix
        _clic(page, f"sous_motif_{t.sous_motif}")

    # Étape 10 — Message
    _saisie(page, "message", t.message)

    # Scroll final pour revue manuelle avant soumission
    page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
    log.info(f"[{t.ref_support}] ✅ Formulaire rempli — soumission manuelle requise")

# =============================================================================
# PIPELINE PRINCIPAL
# =============================================================================

def run(comments_path: Path,
        interv_path: Optional[Path] = None,
        ticket_filter: Optional[str] = None):

    xl     = pd.ExcelFile(comments_path)
    sheets = xl.sheet_names

    if ticket_filter:
        sheets = [s for s in sheets if ticket_filter.lower() in s.lower()]

    # ── Analyse de tous les tickets ──────────────────────────────────────────
    tickets_a_escalader = []

    for sh in sheets:
        log.info(f"Analyse : {sh}")
        df = xl.parse(sh)
        t  = parse_ticket(sh, df)

        # EDS depuis interventions.xlsx si disponible
        if interv_path and interv_path.exists():
            t.eds_actif = load_eds(interv_path, sh)

        t = decide(t)

        if t.skip_reason:
            log.info(f"  → SKIP : {t.skip_reason}")
        else:
            sm_label = f" / sous-motif {t.sous_motif}" if t.sous_motif else ""
            log.info(f"  → Motif {t.motif}{sm_label}")
            tickets_a_escalader.append(t)

    if not tickets_a_escalader:
        log.info("Aucun ticket ne nécessite d'escalade MSURVEY.")
        return

    # ── Résumé ───────────────────────────────────────────────────────────────
    print("\n" + "="*65)
    print(f"  {len(tickets_a_escalader)} ticket(s) à escalader via MSURVEY")
    print("="*65)
    for t in tickets_a_escalader:
        sm = f" / ss-motif {t.sous_motif}" if t.sous_motif else ""
        oi = "OUI" if (t.ticket_supporte and t.ref_tiers) else "NON"
        print(f"  • {t.ref_support:<22} Motif {t.motif}{sm:<12} OI:{oi}  EDS:{t.eds_actif}")
    print("="*65)

    rep = input("\nProcéder au remplissage du formulaire ? (oui/non) : ").strip().lower()
    if rep not in ("oui", "o", "yes", "y"):
        log.info("Opération annulée.")
        return

    # ── Playwright — navigateur visible ──────────────────────────────────────
    with sync_playwright() as pw:
        browser = pw.chromium.launch(
            headless=False,
            slow_mo=800,
            args=["--window-size=1440,900", "--start-maximized"],
        )
        ctx  = browser.new_context(viewport={"width": 1440, "height": 900})
        page = ctx.new_page()

        for i, t in enumerate(tickets_a_escalader, 1):
            log.info(f"\n── Ticket {i}/{len(tickets_a_escalader)} : {t.ref_support} ──")

            try:
                page.goto(MSURVEY_URL, wait_until="networkidle", timeout=30_000)
                time.sleep(2)
                fill_form(page, t)
            except Exception as e:
                log.error(f"[{t.ref_support}] Erreur : {e}")

            if i < len(tickets_a_escalader):
                input(f"\n[{t.ref_support}] Vérifiez le formulaire, "
                      "puis appuyez sur Entrée pour passer au ticket suivant...")

        log.info("\n✅ Tous les tickets traités.")
        log.info("Navigateur ouvert 120 s pour revue. Ctrl+C pour fermer maintenant.")
        try:
            time.sleep(120)
        except KeyboardInterrupt:
            pass
        browser.close()


# =============================================================================
# ENTRY POINT
# =============================================================================

if __name__ == "__main__":
    ap = argparse.ArgumentParser(
        description="MSURVEY TSO Escalation Agent v5",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Exemples :
  python agent5.py --comments commentaires_20260423.xlsx
  python agent5.py --comments commentaires_20260423.xlsx --ticket 2601Z92833
  python agent5.py --comments commentaires_20260423.xlsx --interventions interventions.xlsx
""")
    ap.add_argument("--comments",      required=True,  help="Fichier commentaires_*.xlsx")
    ap.add_argument("--interventions",                  help="Fichier interventions.xlsx (optionnel)")
    ap.add_argument("--ticket",                         help="Traiter un seul ticket (filtre sur nom de feuille)")
    args = ap.parse_args()

    run(
        comments_path=Path(args.comments),
        interv_path=Path(args.interventions) if args.interventions else None,
        ticket_filter=args.ticket,
    )
