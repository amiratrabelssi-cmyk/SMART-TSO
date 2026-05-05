"""
MSURVEY TSO Escalation Agent
=============================
Reads the Excel file produced by scraper.py (one sheet = one Océane ticket),
applies TSO business rules to choose the correct escalation motif (1-11),
then drives the MSURVEY form with Playwright (visible browser so you can watch).

Usage:
    python agent.py --excel tickets.xlsx [--headless] [--sheet Sheet1]

Dependencies: playwright, openpyxl, pandas
    pip install playwright openpyxl pandas
    playwright install chromium
"""

import argparse
import logging
import re
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime, timedelta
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

# ---------------------------------------------------------------------------
# Data model
# ---------------------------------------------------------------------------

@dataclass
class TicketData:
    sheet_name: str = ""
    ref_support: str = ""           # Ex: INC-2303Z39991
    eds_actif: str = ""             # SNOSU8 / PRITP1 / CA / EDS CABL
    ticket_supporte: str = ""       # Ex: 2404X54737
    ref_tiers: str = ""             # Ex: 20240417T0663
    oi_activation_days: int = 0     # Nb jours depuis activation OI
    last_action_date: Optional[datetime] = None
    last_action_days: int = 0       # Nb jours depuis dernière action
    dpr: Optional[str] = None       # Date prévisionnelle rétablissement (str dd/mm/yyyy)
    dpr_date: Optional[datetime] = None    
    dpr_depasse_days: int = 0       # Nb jours depuis dépassement DPR
    commentaire_sortant_attente_days: int = 0  # Nb jours sans réponse OI
    dernier_commentaire_oi: str = ""
    is_derco: bool = False          # Ticket père DERCO en cours
    is_sfr_xp_fibre: bool = False   # Problème route occupée SFR/XP
    has_sav3: bool = False          # SAV niveau 3
    raw_history: list[dict] = field(default_factory=list)
    last_goeland_date: Optional[datetime] = None
    last_goeland_days: int = 0

    # Computed by decision engine
    motif: int = 0
    motif_label: str = ""
    message: str = ""
    sub_motif: str = ""             # For motif 8 sub-cases

# ---------------------------------------------------------------------------
# Excel parser
# ---------------------------------------------------------------------------

COLUMN_ALIASES = {
    "date": ["date", "horodatage", "timestamp"],
    "type": ["type", "nature"],
    "commentaire": ["commentaire", "comment", "message", "contenu", "texte"],
    "auteur": ["auteur", "author", "acteur", "de", "from"],
    "eds": ["eds", "intervenant", "destinataire", "to", "etat_eds"],
}

def _find_col(cols: list[str], aliases: list[str]) -> Optional[str]:
    cols_lower = [c.lower().strip() for c in cols]
    for alias in aliases:
        for i, c in enumerate(cols_lower):
            if alias in c:
                return cols[i]
    return None

def parse_date(val) -> Optional[datetime]:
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

def days_since(dt: Optional[datetime]) -> int:
    if dt is None:
        return 0
    return max(0, (datetime.now() - dt).days)

def extract_ticket_from_sheet(sheet_name: str, df: pd.DataFrame) -> TicketData:
    """Parse one sheet of the scraper Excel into a TicketData object."""
    ticket = TicketData(sheet_name=sheet_name)

    cols = list(df.columns)
    col_date = _find_col(cols, COLUMN_ALIASES["date"])
    col_comment = _find_col(cols, COLUMN_ALIASES["commentaire"])
    col_eds = _find_col(cols, COLUMN_ALIASES["eds"])

    rows = []
    for _, row in df.iterrows():
        entry = {
            "date": parse_date(row.get(col_date)) if col_date else None,
            "comment": str(row.get(col_comment, "")).strip() if col_comment else "",
            "eds": str(row.get(col_eds, "")).strip() if col_eds else "",
            "raw": " | ".join(str(v) for v in row.values if not pd.isna(v) if isinstance(v, str) or not pd.isna(v)),
        }
        rows.append(entry)
    ticket.raw_history = rows

    # ---- Detect ref support from sheet name or first non-empty string cell ---
    ref_match = re.search(r"(INC|TT|IW|DE|IF)[-_]?\w{6,20}", sheet_name, re.IGNORECASE)
    if ref_match:
        ticket.ref_support = ref_match.group(0).upper()
    else:
        for row in rows:
            m = re.search(r"(INC|TT|IW|DE|IF)[-_]?\w{6,20}", row["raw"], re.IGNORECASE)
            if m:
                ticket.ref_support = m.group(0).upper()
                break

    # ---- Detect EDS actif (last occurrence in eds column) ----------------
    eds_priority = ["SNOSU8", "PRITP1", "MFTTSO", "EDS CABL", "PEYCM1", "SYSEXT"]
    for row in reversed(rows):
        eds_cell = row["eds"].upper()
        comment_cell = row["comment"].upper()
        combined = eds_cell + " " + comment_cell
        for eds in eds_priority:
            if eds in combined:
                ticket.eds_actif = eds
                break
        if ticket.eds_actif:
            break
    if not ticket.eds_actif and rows:
        ticket.eds_actif = rows[-1]["eds"].split("(")[0].strip().upper() or "SNOSU8"

    # ---- Detect ticket supporté & ref tiers --------------------------------
    for row in rows:
        txt = row["comment"] + " " + row["raw"]
        # Ticket supporté (ex: 2404X54737, 2305I53786)
        sup_m = re.search(r"\b(\d{4}[A-Z]\d{5,})\b", txt)
        if sup_m and not ticket.ticket_supporte:
            ticket.ticket_supporte = sup_m.group(1)
        # Ref tiers (ex: 20240417T0663, F305268224, FREE-xxx)
        tiers_m = re.search(
            r"[Rr]ef[\s_-]?[Tt]iers\s*[:=]?\s*([A-Z0-9\-]{6,20})", txt
        ) or re.search(r"\b([A-Z]{1,4}\d{6,}\w*)\b", txt)
        if tiers_m and not ticket.ref_tiers:
            candidate = tiers_m.group(1)
            if candidate not in ("SNOSU8", "PRITP1", "MFTTSO", "AGIR"):
                ticket.ref_tiers = candidate

    # ---- Detect DPR --------------------------------------------------------
    dpr_pattern = re.compile(
        r"[Dd][Pp][Rr].*?(\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4})"
        r"|[Pp]révisionnelle.*?(\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4})"
        r"|[Pp]révu.*?le\s+(\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4})"
        r"|[Ss]emaine\s+(\d+)"
    )
    for row in rows:
        m = dpr_pattern.search(row["comment"])
        if m:
            dpr_str = next(g for g in m.groups() if g)
            ticket.dpr = dpr_str
            dpr_dt = parse_date(dpr_str)
            if dpr_dt and dpr_dt < datetime.now():
                ticket.dpr_depasse_days = days_since(dpr_dt)
            break

    # ---- OI activation date ------------------------------------------------
    oi_activation_date = None
    for row in rows:
        txt = row["comment"].lower() + row["raw"].lower()
        if "activation oi" in txt or "ticket supporté" in txt.replace("e", "é") or "activé" in txt:
            if row["date"]:
                oi_activation_date = row["date"]
                break
    if not oi_activation_date and rows:
        # Fallback: oldest row date
        dates = [r["date"] for r in rows if r["date"]]
        if dates:
            oi_activation_date = min(dates)
    ticket.oi_activation_days = days_since(oi_activation_date)

    # ---- Last meaningful action date ---------------------------------------
    skip_keywords = ["clôture automatique", "ticket closed", "suivi client"]
    for row in rows:
        if row["date"] and not any(k in row["comment"].lower() for k in skip_keywords):
            ticket.last_action_date = row["date"]
            ticket.last_action_days = days_since(row["date"])
            break

    # ---- Commentaire sortant en attente ------------------------------------
    for row in rows:
        if "commentaire-sortant" in row["comment"].lower() or "commentaire sortant" in row["comment"].lower():
            if row["date"]:
                ticket.commentaire_sortant_attente_days = days_since(row["date"])
            break

    # ---- Flags -------------------------------------------------------------
    full_text = " ".join(r["raw"] for r in rows).lower()
    ticket.is_derco = bool(re.search(r"ticket\s+père|derco|dérangement\s+collectif", full_text))
    ticket.is_sfr_xp_fibre = bool(re.search(r"route\s+occup|sfr.*xp\s+fibre|xp\s+fibre.*sfr", full_text))
    ticket.has_sav3 = bool(re.search(r"sav\s*3|niveau\s*3", full_text))

    log.info(
        "[%s] EDS=%s supporte=%s tiers=%s OI_age=%dd last_action=%dd DPR=%s",
        ticket.ref_support or sheet_name,
        ticket.eds_actif, ticket.ticket_supporte, ticket.ref_tiers,
        ticket.oi_activation_days, ticket.last_action_days, ticket.dpr
    )
    return ticket
# Auteurs systèmes à ignorer pour "dernière action significative"
SKIP_AUTEURS = {"goeland", "agir", "gpc", "bat-ak oceane-ak"}

def extract_ticket_from_sheet(sheet_name: str, df: pd.DataFrame) -> TicketData:
    t = TicketData()
    t.ref_support = sheet_name

    # ── Normalisation colonnes ─────────────────────────────────────────────
    df.columns = [str(c).strip() for c in df.columns]
    col_map = {}
    for col in df.columns:
        low = col.lower()
        if "date"    in low:                           col_map[col] = "Date"
        elif "auteur" in low:                          col_map[col] = "Auteur"
        elif "entit"  in low:                          col_map[col] = "Entite"
        elif "texte"  in low or "commentaire" in low:  col_map[col] = "Texte"
        elif "type"   in low:                          col_map[col] = "Type"
        elif "op"     in low:                          col_map[col] = "Operation"
    df = df.rename(columns=col_map)

    # Garder uniquement lignes Commentaires, trier du plus récent au plus ancien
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
        """Convertit n'importe quel format de date en datetime."""
        if val is None or (isinstance(val, float) and pd.isna(val)):
            return None
        if hasattr(val, "to_pydatetime"):
            return val.to_pydatetime()
        if isinstance(val, datetime):
            return val
        return parse_date(str(val).strip())

    # ══════════════════════════════════════════════════════════════════════
    # RÈGLES SÉMANTIQUES — chaque donnée est trouvée par son CONTENU,
    # pas par sa position dans le fichier
    # ══════════════════════════════════════════════════════════════════════

    # ── RÈGLE 1 : Référence tiers ──────────────────────────────────────────
    # Logique : chercher dans TOUS les textes la présence de "Référence tiers :"
    # C'est toujours dans un commentaire d'activation OI (AGIR ou GOELAND)
    # Format observé : "Référence tiers : F509714702]" ou "Référence tiers : INC001..."
    REF_TIERS_PATTERN = re.compile(
        r'[Rr][eé]f[eé]rence\s+tiers\s*:\s*([A-Z0-9][A-Z0-9\-]{2,})',
        re.IGNORECASE
    )
    for _, row in df.iterrows():
        texte = str(row.get("Texte", ""))
        m = REF_TIERS_PATTERN.search(texte)
        if m:
            candidate = m.group(1).rstrip(']').strip()
            if candidate not in ("", "Aucune", "NON"):
                t.ref_tiers = candidate
                # La date de ce commentaire = date d'activation OI (quand l'OI a été notifié)
                t.oi_activation_date  = to_dt(row.get("Date"))
                t.oi_activation_days  = days_since(t.oi_activation_date)
                log.debug("  ref_tiers=%s trouvé ligne auteur=%s", t.ref_tiers, row.get("Auteur"))
                break

    # ── RÈGLE 2 : Ticket supporté ──────────────────────────────────────────
    # Logique : chercher le commentaire qui décrit le rattachement hiérarchique
    # Format : "rattachement support (PARENT) / supporté (ENFANT)"
    # L'enfant = ticket OI ouvert par Orange pour l'opérateur
    RATTACHEMENT_PATTERN = re.compile(
        r'rattachement\s+support[^\)]*\([^)]+\)\s*/\s*support[ée]\s*\((\w+)\)',
        re.IGNORECASE
    )
    for _, row in df.iterrows():
        texte = str(row.get("Texte", ""))
        m = RATTACHEMENT_PATTERN.search(texte)
        if m:
            t.ticket_supporte = m.group(1)
            # Si oi_activation_date pas encore trouvée via ref_tiers, utiliser celle-ci
            if not t.oi_activation_date:
                t.oi_activation_date = to_dt(row.get("Date"))
                t.oi_activation_days = days_since(t.oi_activation_date)
            log.debug("  ticket_supporte=%s trouvé", t.ticket_supporte)
            break

    # ── RÈGLE 3 : EDS actif ────────────────────────────────────────────────
    # Logique : l'EDS actif est celui qui TRAITE le ticket, pas les systèmes auto.
    # Il apparaît dans la colonne Entite sous forme "(CODE)" entre parenthèses.
    # Priorité métier : SNOSU8 (supervision BLO) > PRITP1 (Téléperf) > autres EDS humains
    # Les entités systèmes (GOELAND, AGIR, GPC...) sont ignorées.
    EDS_SYSTEMES  = {"GOELAND", "RLCGOELAND", "GPC", "SYSEXT", "AGIR",
                     "SYSTEMES", "EXTERNE"}
    EDS_PRIORITE  = ["SNOSU8", "PRITP1", "EDS CABL", "MFTTSO",
                     "WLKEIC", "PEYCM1", "PEYTP1", "PEYAR1", "PEYWM1", "PEYOM1"]

    eds_candidats: dict[str, int] = {}  # code → nb d'occurrences

    if "Entite" in df.columns and "Auteur" in df.columns:
        for _, row in df.iterrows():
            auteur = str(row.get("Auteur", "")).upper()
            entite = str(row.get("Entite", ""))

            # Ignorer les lignes produites par des systèmes automatiques
            if any(sys in auteur for sys in EDS_SYSTEMES):
                continue

            # Extraire le code EDS entre parenthèses ex: "(SNOSU8)"
            m = re.search(r'\(([A-Z0-9]{4,8})\)', entite)
            if m:
                code = m.group(1)
                if code not in EDS_SYSTEMES:
                    eds_candidats[code] = eds_candidats.get(code, 0) + 1

    # Choisir selon priorité métier, puis par fréquence
    t.eds_actif = ""
    for eds in EDS_PRIORITE:
        if eds in eds_candidats:
            t.eds_actif = eds
            break
    if not t.eds_actif and eds_candidats:
        # Prendre le plus fréquent si aucun dans la liste de priorité
        t.eds_actif = max(eds_candidats, key=lambda k: eds_candidats[k])

    # ── RÈGLE 4 : Dernière action GOELAND (= dernier retour OI) ───────────
    # Logique : GOELAND est le robot qui transcrit les réponses de l'opérateur OI.
    # La ligne GOELAND la plus récente = ce que l'OI a communiqué en dernier.
    # On prend la 1ère occurrence (df trié décroissant = plus récent en premier).
    GOELAND_AUTEURS = {"GOELAND", "RLCGOELAND"}
    if "Auteur" in df.columns:
        for _, row in df.iterrows():
            auteur = str(row.get("Auteur", "")).upper().strip()
            if any(g in auteur for g in GOELAND_AUTEURS):
                t.dernier_commentaire_oi = str(row.get("Texte", "")).strip()
                t.last_goeland_date      = to_dt(row.get("Date"))
                t.last_goeland_days      = days_since(t.last_goeland_date)
                log.debug("  dernier GOELAND: %s → %s",
                          t.last_goeland_date, t.dernier_commentaire_oi[:60])
                break

    # ── RÈGLE 5 : Dernière action significative (humain non-système) ────────
    # Logique : ignorer tous les auteurs automatiques et les textes de clôture auto.
    # La 1ère ligne restante (la plus récente) = vraie dernière action humaine.
    AUTEURS_AUTO = {"goeland", "rlcgoeland", "agir", "gpc",
                    "bat-ak oceane-ak", "sysext"}
    TEXTES_AUTO  = ["clôture automatique", "ticket closed",
                    "drc :", "di 2", "modification de la plage"]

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
            log.debug("  last_action: %s par %s",
                      t.last_action_date, row.get("Auteur"))
            break

    # ── RÈGLE 6 : DPR (Date Prévisionnelle de Rétablissement) ─────────────
    # Logique : chercher dans tous les textes une date associée à des mots-clés
    # indiquant une prévision de résolution. Prendre la DPR la plus RÉCENTE
    # (= celle dans le commentaire le plus récent, df déjà trié décroissant).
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
    if "Texte" in df.columns:
        for _, row in df.iterrows():
            texte = str(row.get("Texte", ""))
            for pat in DPR_PATTERNS:
                mm = re.search(pat, texte)
                if mm:
                    dpr_raw = mm.group(1)
                    # Compléter l'année si absente ex: "10/11" → "10/11/2026"
                    if re.match(r'^\d{1,2}/\d{1,2}$', dpr_raw):
                        dpr_raw += f"/{datetime.now().year}"
                    t.dpr      = dpr_raw
                    t.dpr_date = parse_date(dpr_raw)
                    log.debug("  DPR=%s trouvée dans: %s", dpr_raw, texte[:60])
                    break
            if t.dpr:
                break

    if t.dpr_date and t.dpr_date < datetime.now():
        t.dpr_depasse_days = days_since(t.dpr_date)

    # ── RÈGLE 7 : Commentaire sortant OI ──────────────────────────────────
    # Logique : un commentaire sortant est explicitement marqué par le tag
    # "#Commentaire-sortant-OI#" dans le texte. C'est le dernier envoyé à l'OI.
    if "Texte" in df.columns:
        for _, row in df.iterrows():
            if "#Commentaire-sortant-OI#" in str(row.get("Texte", "")):
                t.cs_sortant_date = to_dt(row.get("Date"))
                t.cs_sortant_days = days_since(t.cs_sortant_date)
                log.debug("  cs_sortant: %s", t.cs_sortant_date)
                break

    # ── RÈGLE 8 : Flags métier ─────────────────────────────────────────────
    # Logique : détecter des situations spéciales par mots-clés dans TOUS les textes.
    # Ces flags modifient les règles de décision TSO.
    all_texts_low = " ".join(
        df["Texte"].fillna("").astype(str).tolist()
    ).lower() if "Texte" in df.columns else ""

    # DERCO = Dérangement Collectif = ticket père en cours → pas d'escalade individuelle
    t.is_derco = bool(re.search(
        r'derco|d[eé]rangement collectif|ticket\s+p[eè]re'
        r'|incendie.*travaux\s+oi|travaux\s+oi.*incendie',
        all_texts_low
    ))
    # Route occupée SFR/XP Fibre = cas exclu du périmètre escalade OI
    t.is_sfr_xp_fibre = bool(re.search(
        r'route\s+occup[eé]|sfr.*xp\s+fibre|xp\s+fibre.*sfr',
        all_texts_low
    ))
    # SAV3 = niveau d'escalade supérieur déjà activé
    t.has_sav3 = bool(re.search(r'sav\s*3|niveau\s*3', all_texts_low))
    # Ticket supporté clôturé = client rétabli
    t.ticket_supporte_clos = bool(re.search(
        r'clôture du ticket support[eé]|ticket support[eé]\s+clôtur',
        all_texts_low
    ))

    log.info(
        "[%s] EDS=%-8s supporte=%-12s tiers=%-14s OI_age=%3dd "
        "last_action=%3dd DPR=%-12s derco=%s",
        t.ref_support, t.eds_actif, t.ticket_supporte or "—",
        t.ref_tiers or "—", t.oi_activation_days,
        t.last_action_days, t.dpr or "—", t.is_derco
    )
    return t
def load_excel(path: str) -> list[TicketData]:
    """Load all sheets from the scraper Excel file."""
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
# Decision engine — TSO business rules
# ---------------------------------------------------------------------------

MOTIF_LABELS = {
    1: "Pour UCI : Activer l'OI",
    2: "Pour UCI : Transmettre une information à l'OI",
    3: "Pour UCI : Activer mon EDS",
    4: "Pour UCI : activer le robot rdv suggéré pour déclencher ROI",
    5: "Pour UCI : Rendre le ticket à l'Assistance technique (AT)",
    6: "Demander une escalade vers Téléperformance (PRITP1)",
    7: "Pour UCI : activer la CA d'une autre UCI (zone dentelle)",
    8: "Demander une escalade vers PILTSO sur Ticket sans action sur SNOSU8 (ex : echec AGIR)",
    9: "Demander une escalade vers l'OI",
    10: "Escalade vers la CA BL (CA activée depuis plus de 7j)",
    11: "Client rétabli depuis plus de 48h Demander la clôture d'un ticket Océane sur client rétabli",
}

# Sub-motifs for choice 8 (PILTSO / SNOSU8)
SUB_MOTIF_8 = {
    "1": "Un commentaire charté n'a pas été pris en compte dans les 4h",
    "2": "Le ticket supporté n'a pas de référence tiers depuis plus de 2j",
    "3": "L'OI ou la BL OC n'as pas été activé par AGIR suite à la clôture TSO depuis + de 2j",
    "4": "Le ticket n'est pas partie en ROI suite au retour de l'OI supérieur à 48h",
    "5": "Je ne trouve pas mon cas de gestion",
    "6": "Ticket V3 en Echec",
}

MESSAGES = {
    9: "Bonjour, serait-il possible de nous fournir une DPR ou un état d'avancement ? Cordialement",
    9: "Bonjour, serait-il possible de nous fournir une DPR ou un état d'avancement ? Cordialement",
    6: "Bonjour, PRITP1 est activé depuis plus de 3j sans action enregistrée. Merci de reprendre le traitement de ce ticket dans les meilleurs délais. Cordialement",
    8: "Bonjour, SNOSU8 est activé sans ref tiers ni commentaire de suivi depuis plus de 3j. Merci d'intervenir. Cordialement",
    2: "Bonjour, merci de bien vouloir prendre en compte les informations transmises et de revenir vers nous. Cordialement",
    1: "Bonjour, merci d'activer l'OI sur ce ticket. Cordialement",
}

def dpr_message(dpr: str, days: int) -> str:
    return (
        f"Bonjour, la DPR communiquée ({dpr}) est dépassée . "
        "Merci de nous indiquer la situation et de nous fournir une nouvelle DPR. Cordialement"
    )

def oi_no_dpr_message(oi_days: int) -> str:
    return (
        f"Bonjour, l'OI est activé depuis {oi_days} jour(s) sans communication de DPR ni état d'avancement. "
        "Merci de nous fournir une mise à jour. Cordialement"
    )

def decide(ticket: TicketData) -> TicketData:
    """
    Apply TSO business rules in priority order and set ticket.motif + message.
    Decision tree mirrors the MSURVEY documentation exactly.
    """
    eds = ticket.eds_actif.upper()
    has_supporte = bool(ticket.ticket_supporte)
    has_tiers = bool(ticket.ref_tiers)
    oi_days = ticket.oi_activation_days
    last_act = ticket.last_action_days
    cs_wait = ticket.commentaire_sortant_attente_days
    dpr_dep = ticket.dpr_depasse_days

    # -----------------------------------------------------------------------
    # Rule 1 — Derco en cours → pas d'escalade, juste un warning
    # -----------------------------------------------------------------------
    if ticket.is_derco:
        ticket.motif = 0
        ticket.motif_label = "DERCO en cours — pas d'escalade (ticket père présent)"
        ticket.message = ""
        log.warning("[%s] DERCO en cours — escalade non applicable", ticket.ref_support)
        return ticket

    # -----------------------------------------------------------------------
    # Rule 2 — SFR/XP Fibre route occupée → pas d'escalade OI
    # -----------------------------------------------------------------------
    if ticket.is_sfr_xp_fibre:
        ticket.motif = 0
        ticket.motif_label = "Route occupée SFR/XP Fibre — escalade OI non applicable"
        ticket.message = ""
        log.warning("[%s] Route SFR/XP Fibre — escalade non applicable", ticket.ref_support)
        return ticket

    # -----------------------------------------------------------------------
    # Rule 3 — EDS = PRITP1 activé > 3j sans action → Motif 6
    # -----------------------------------------------------------------------
    if eds == "PRITP1" and last_act >= 3:
        ticket.motif = 6
        ticket.motif_label = MOTIF_LABELS[6]
        ticket.message = MESSAGES[6]
        log.info("[%s] → Motif 6 (PRITP1 >3j sans action)", ticket.ref_support)
        return ticket

    # -----------------------------------------------------------------------
    # Rule 4 — EDS = SNOSU8 + ticket supporté + ref tiers
    #           → check OI escalation conditions
    # -----------------------------------------------------------------------
    if eds == "SNOSU8" and has_supporte and has_tiers:
        # 4a — DPR dépassée > 3j
        if ticket.dpr and dpr_dep > 3:
            ticket.motif = 9
            ticket.motif_label = MOTIF_LABELS[9]
            ticket.message = dpr_message(ticket.dpr, dpr_dep)
            log.info("[%s] → Motif 9 (DPR dépassée %dd)", ticket.ref_support, dpr_dep)
            return ticket

        # 4b — OI activé > 15j sans DPR
        if oi_days > 15 and not ticket.dpr:
            ticket.motif = 9
            ticket.motif_label = MOTIF_LABELS[9]
            ticket.message = oi_no_dpr_message(oi_days)
            log.info("[%s] → Motif 9 (OI >15j sans DPR)", ticket.ref_support)
            return ticket

        # 4c — Commentaire sortant sans réponse > 5j AND OI > 15j
        if cs_wait > 5 and oi_days > 15:
            ticket.motif = 9
            ticket.motif_label = MOTIF_LABELS[9]
            ticket.message = MESSAGES[9]
            log.info("[%s] → Motif 9 (commentaire sortant %dd sans réponse)", ticket.ref_support, cs_wait)
            return ticket

        # 4d — OI activé > 15j, proposition date expertise sans réponse > 48h
        if oi_days > 15 and last_act >= 2:
            ticket.motif = 9
            ticket.motif_label = MOTIF_LABELS[9]
            ticket.message = MESSAGES[9]
            log.info("[%s] → Motif 9 (proposition expertise sans réponse)", ticket.ref_support)
            return ticket

    # -----------------------------------------------------------------------
    # Rule 5 — EDS = SNOSU8, pas de ref tiers depuis > 2j → Motif 8 sous-cas 2
    # -----------------------------------------------------------------------
    if eds == "SNOSU8" and has_supporte and not has_tiers and oi_days > 2:
        ticket.motif = 8
        ticket.sub_motif = "2"
        ticket.motif_label = MOTIF_LABELS[8]
        ticket.message = (
            "Bonjour, le ticket supporté est ouvert depuis plus de 2j sans référence tiers de l'OI. "
            "Merci d'intervenir. Cordialement"
        )
        log.info("[%s] → Motif 8 / sous-cas 2 (pas de ref tiers)", ticket.ref_support)
        return ticket

    # -----------------------------------------------------------------------
    # Rule 6 — EDS = SNOSU8 sans action depuis > 3j (echec AGIR) → Motif 8 sous-cas 1
    # -----------------------------------------------------------------------
    if eds == "SNOSU8" and last_act >= 3:
        ticket.motif = 8
        ticket.sub_motif = "1"
        ticket.motif_label = MOTIF_LABELS[8]
        ticket.message = MESSAGES[8]
        log.info("[%s] → Motif 8 / sous-cas 1 (SNOSU8 sans action)", ticket.ref_support)
        return ticket

    # -----------------------------------------------------------------------
    # Rule 7 — OI pas activé (pas de ticket supporté) → Motif 1
    # -----------------------------------------------------------------------
    if not has_supporte:
        ticket.motif = 1
        ticket.motif_label = MOTIF_LABELS[1]
        ticket.message = MESSAGES[1]
        log.info("[%s] → Motif 1 (OI non activé)", ticket.ref_support)
        return ticket

    # -----------------------------------------------------------------------
    # Rule 8 — Fallback / cas non identifié → Motif 8 sous-cas 5
    # -----------------------------------------------------------------------
    ticket.motif = 8
    ticket.sub_motif = "5"
    ticket.motif_label = MOTIF_LABELS[8]
    ticket.message = "Bonjour, je ne trouve pas mon cas de gestion. Merci d'intervenir. Cordialement"
    log.warning("[%s] → Motif 8 / sous-cas 5 (cas non identifié)", ticket.ref_support)
    return ticket

# ---------------------------------------------------------------------------
# Playwright form automation
# ---------------------------------------------------------------------------

SLOW_TYPE_DELAY = 60   # ms between keystrokes (visible typing)
HUMAN_PAUSE   = 0.6    # seconds pause to simulate reading

def human_pause(page: Page, seconds: float = HUMAN_PAUSE):
    """Short pause so a human observer can follow the agent."""
    time.sleep(seconds)

def scroll_to(page: Page, selector: str):
    """Scroll element into view."""
    try:
        page.locator(selector).scroll_into_view_if_needed(timeout=5000)
        human_pause(page, 0.3)
    except Exception:
        pass

def safe_fill(page: Page, selector: str, value: str):
    """Click + clear + type with human-like speed."""
    try:
        scroll_to(page, selector)
        loc = page.locator(selector).first
        loc.click()
        human_pause(page, 0.2)
        loc.fill("")
        loc.type(value, delay=SLOW_TYPE_DELAY)
        log.info("  ✏  Rempli [%s] = %r", selector, value[:60])
    except Exception as e:
        log.warning("  ⚠  safe_fill(%s): %s", selector, e)

def safe_click_radio(page: Page, label_text: str):
    """Click a radio button that contains label_text (partial match)."""
    try:
        # Try by label text
        loc = page.get_by_text(label_text, exact=False).first
        scroll_to(page, f"text={label_text}")
        loc.click()
        human_pause(page, 0.4)
        log.info("  ✔  Radio sélectionné: %s", label_text[:70])
        return True
    except Exception as e:
        log.warning("  ⚠  safe_click_radio(%s): %s", label_text[:50], e)
        return False

def wait_for_form(page: Page):
    """Wait until the MSURVEY form is loaded."""
    try:
        page.wait_for_selector("input, textarea, [type='radio']", timeout=20000)
        human_pause(page, 1.0)
        log.info("Formulaire chargé")
    except Exception:
        log.error("Le formulaire MSURVEY n'a pas chargé dans les temps")
        sys.exit(1)
def hp(page, sec: float = HUMAN_PAUSE):
    """Pause humaine."""
    time.sleep(sec)
def fill_msurvey(page: Page, ticket: TicketData):
    """Fill the MSURVEY form for one ticket."""
    log.info("=" * 60)
    log.info("Remplissage formulaire: %s → Motif %d", ticket.ref_support, ticket.motif)
    log.info("=" * 60)

    # ---- Navigate to form ---------------------------------------------------
    log.info("Navigation → %s", MSURVEY_URL)
    page.goto(MSURVEY_URL, wait_until="domcontentloaded", timeout=30000)
    human_pause(page, 2.0)
    page.screenshot(path="debug_accueil.png")
    # ── Clic sur le bouton "continuer" de la page d'accueil ──────────────
    # Le bouton s'appelle "continuer" (minuscules) — on cible par texte exact
    # et on tente plusieurs stratégies pour être robuste
    clicked = False
    # ---- Navigate to form ---------------------------------------------------
    log.info("Navigation → %s", MSURVEY_URL)
    page.goto(MSURVEY_URL, wait_until="domcontentloaded", timeout=30000)
    human_pause(page, 2.0)  # laisser la page d'accueil se rendre complètement
    page.screenshot(path="debug_accueil.png")

    # ── Clic sur le bouton "continuer" de la page d'accueil ──────────────
    # Le bouton s'appelle "continuer" (minuscules) — on cible par texte exact
    # et on tente plusieurs stratégies pour être robuste
    clicked = False

    # Stratégie 1 : locator Playwright par rôle + nom (le plus fiable)
    for label in ["continuer", "Continuer", "CONTINUER", "Commencer", "Démarrer", "Suivant"]:
        try:
            btn = page.get_by_role("button", name=label)
            if btn.is_visible(timeout=2000):
                btn.scroll_into_view_if_needed()
                human_pause(page, 0.3)
                btn.click()
                log.info("  ✔  Bouton '%s' cliqué (get_by_role)", label)
                clicked = True
                break
        except Exception:
            continue

    # Stratégie 2 : CSS insensible à la casse via :text-matches() (Playwright)
    if not clicked:
        try:
            btn = page.locator("button", has_text=re.compile(r"continuer", re.IGNORECASE)).first
            if btn.is_visible(timeout=2000):
                btn.scroll_into_view_if_needed()
                human_pause(page, 0.3)
                btn.click()
                log.info("  ✔  Bouton 'continuer' cliqué (has_text regex)")
                clicked = True
        except Exception:
            pass

    # Stratégie 3 : JavaScript direct sur tous les boutons visibles
    if not clicked:
        try:
            page.evaluate("""
                () => {
                    const btns = Array.from(document.querySelectorAll('button, input[type=submit], a'));
                    const target = btns.find(b =>
                        b.textContent.trim().toLowerCase().includes('continuer') ||
                        b.value && b.value.toLowerCase().includes('continuer')
                    );
                    if (target) target.click();
                }
            """)
            human_pause(page, 0.5)
            log.info("  ✔  Bouton 'continuer' cliqué (JavaScript fallback)")
            clicked = True
        except Exception as e:
            log.warning("  ⚠  JS fallback échoué: %s", e)

    if not clicked:
        log.warning("  ⚠  Bouton 'continuer' introuvable — tentative de continuer quand même")

    # ── Attendre que le VRAI formulaire soit chargé (après le clic) ───────
    human_pause(page, 2.0)
    page.screenshot(path="debug_apres_continuer.png")

    try:
        page.wait_for_selector(
            "input:not([type='hidden']), textarea, [type='radio']",
            timeout=20_000
        )
        log.info("  ✔  Formulaire chargé")
    except Exception:
        log.error("Le formulaire MSURVEY n'a pas chargé dans les temps")
        page.screenshot(path="debug_timeout.png")
        raise

    human_pause(page, 1.0)
    # Attendre que le formulaire soit bien chargé
    try:
        page.wait_for_selector("input, textarea, [type='radio']", timeout=20_000)
    except Exception:
        log.error("Le formulaire MSURVEY n'a pas chargé dans les temps")
        raise
    hp(page, 1.0)
    # ---- Step 1: Reference support -----------------------------------------
    log.info("ÉTAPE 1 — Référence du ticket support")
    ref_selectors = [
        "input[placeholder*='référence']",
        "input[placeholder*='ticket']",
        "input[type='text']",
        "input:not([type='radio']):not([type='checkbox']):not([type='submit'])",
    ]
    for sel in ref_selectors:
        try:
            if page.locator(sel).count() > 0:
                safe_fill(page, sel, ticket.ref_support)
                break
        except Exception:
            continue

    human_pause(page, 0.8)
    page.keyboard.press("Tab")

    # ---- Step 2: Date dernière action --------------------------------------
    log.info("ÉTAPE 2 — Date dernière action")
    if ticket.last_action_date:
        date_str = ticket.last_action_date.strftime("%d/%m/%Y")
        date_selectors = [
            "input[placeholder*='jj/mm']",
            "input[type='date']",
            "input[placeholder*='date']",
        ]
        for sel in date_selectors:
            try:
                if page.locator(sel).count() > 0:
                    safe_fill(page, sel, date_str)
                    break
            except Exception:
                continue

    human_pause(page, 0.5)

    # ---- Step 3: OI activé? ------------------------------------------------
    log.info("ÉTAPE 3 — L'OI est-il activé ?")
    oi_active = bool(ticket.ticket_supporte and ticket.ref_tiers)
    safe_click_radio(page, "OUI" if oi_active else "NON")
    human_pause(page, 0.5)

    # ---- Step 4: EDS actif -------------------------------------------------
    log.info("ÉTAPE 4 — EDS actif: %s", ticket.eds_actif)
    eds_map = {
        "SNOSU8": "SNOSU8",
        "PRITP1": "PRITP1",
        "EDS CABL": "EDS CABL",
    }
    eds_label = eds_map.get(ticket.eds_actif, "CA , autre")
    safe_click_radio(page, eds_label)
    human_pause(page, 0.5)

    # ---- Step 5: Besoin (motif) --------------------------------------------
    log.info("ÉTAPE 5 — Besoin / Motif: %d", ticket.motif)
    motif_label = MOTIF_LABELS.get(ticket.motif, "")
    # Try clicking the numbered option
    success = safe_click_radio(page, f"{ticket.motif})")
    if not success:
        safe_click_radio(page, motif_label[:40])
    human_pause(page, 0.8)

    # ---- Step 6: Sub-motif (if motif 8) ------------------------------------
    if ticket.motif == 8 and ticket.sub_motif:
        log.info("ÉTAPE 6 — Sous-motif: %s", ticket.sub_motif)
        sub_label = SUB_MOTIF_8.get(ticket.sub_motif, "")
        safe_click_radio(page, f"{ticket.sub_motif})")
        if sub_label:
            human_pause(page, 0.3)
            safe_click_radio(page, sub_label[:40])
        human_pause(page, 0.5)

    # ---- Step 7: Message / Motif escalade ----------------------------------
    if ticket.message:
        log.info("ÉTAPE 7 — Saisie message escalade")
        msg_selectors = [
            "textarea[placeholder*='réponse']",
            "textarea[placeholder*='motif']",
            "textarea[placeholder*='commentaire']",
            "textarea",
        ]
        for sel in msg_selectors:
            try:
                if page.locator(sel).count() > 0:
                    safe_fill(page, sel, ticket.message)
                    break
            except Exception:
                continue
        human_pause(page, 0.5)

    # ---- Step 8: Ref tiers (if escalade OI) --------------------------------
    if ticket.motif == 9 and ticket.ref_tiers:
        log.info("ÉTAPE 8 — Ref tiers OI: %s", ticket.ref_tiers)
        tiers_selectors = [
            "input[placeholder*='tiers']",
            "input[placeholder*='référence']",
            "input[placeholder*='OI']",
        ]
        # Find any unfilled text input
        inputs = page.locator("input[type='text'], input:not([type])").all()
        for inp in inputs:
            try:
                val = inp.input_value()
                if not val:  # empty field → probably ref tiers
                    inp.scroll_into_view_if_needed()
                    inp.click()
                    inp.type(ticket.ref_tiers, delay=SLOW_TYPE_DELAY)
                    log.info("  ✏  Ref tiers remplie: %s", ticket.ref_tiers)
                    break
            except Exception:
                continue
        human_pause(page, 0.5)

    # ---- Step 9: Scroll to bottom and review before submit -----------------
    log.info("ÉTAPE 9 — Défilement pour vérification finale")
    page.keyboard.press("End")
    page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
    human_pause(page, 1.5)

    log.info("✅ Formulaire rempli pour %s — vérifiez puis cliquez 'Suivant'", ticket.ref_support)
    log.info("   (L'agent s'arrête ici — soumission manuelle requise pour validation)")

    # In fully automated mode, uncomment the next line:
    # page.get_by_role("button", name=re.compile(r"suivant", re.IGNORECASE)).click()

def run_agent(excel_path: str, headless: bool = False, sheet_filter: Optional[str] = None):
    """Main entry point: load Excel, decide, fill form for each ticket."""
    tickets = load_excel(excel_path)

    if sheet_filter:
        tickets = [t for t in tickets if sheet_filter.lower() in t.sheet_name.lower()]
        log.info("Filtre feuille '%s': %d ticket(s) retenus", sheet_filter, len(tickets))

    if not tickets:
        log.error("Aucun ticket à traiter.")
        sys.exit(1)

    # Apply decision engine
    for ticket in tickets:
        decide(ticket)

    # Print decision summary
    print("\n" + "=" * 70)
    print("  RÉSUMÉ DES DÉCISIONS — MSURVEY AGENT")
    print("=" * 70)
    for t in tickets:
        status = f"Motif {t.motif}" if t.motif else "NON APPLICABLE"
        print(f"  {t.ref_support or t.sheet_name:<25} → {status:10} {t.motif_label}")
    print("=" * 70 + "\n")

    # Launch browser and fill forms
    with sync_playwright() as pw:
        browser = pw.chromium.launch(
            headless=headless,
            slow_mo=80,  # Extra slow-mo so human can follow
            args=["--window-size=1280,900"],
        )
        ctx = browser.new_context(viewport={"width": 1280, "height": 900})
        page = ctx.new_page()

        for i, ticket in enumerate(tickets):
            if ticket.motif == 0:
                log.warning("Ticket %s ignoré (%s)", ticket.ref_support, ticket.motif_label)
                continue

            log.info("\n[%d/%d] Traitement: %s", i + 1, len(tickets), ticket.ref_support)
            fill_msurvey(page, ticket)

            if i < len(tickets) - 1:
                log.info("Pause 3s avant prochain ticket...")
                time.sleep(3)

        log.info("Tous les tickets traités. Fermeture dans 30s (ou Ctrl+C).")
        time.sleep(30)
        browser.close()

# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="MSURVEY TSO Escalation Agent — fills MSURVEY form from Océane scraper Excel"
    )
    parser.add_argument("--excel", required=True, help="Chemin vers le fichier Excel scraper (ex: tickets.xlsx)")
    parser.add_argument("--headless", action="store_true", help="Lancer le navigateur sans interface graphique")
    parser.add_argument("--sheet", default=None, help="Filtrer sur une feuille spécifique (sous-chaîne du nom)")
    args = parser.parse_args()

    run_agent(excel_path=args.excel, headless=args.headless, sheet_filter=args.sheet)
