"""
MSURVEY TSO Escalation Agent — v6
==================================
Fusion complète de agent1 + agent3 + agent5.

Input  : commentaires_*.xlsx  (multi-feuilles, 1 feuille = 1 ticket Océane)
         [optionnel] interventions_*.xlsx
Output : formulaire MSURVEY rempli via Playwright (navigateur visible, soumission manuelle)

Usage:
    python agent6.py --comments commentaires_20260423.xlsx
    python agent6.py --comments commentaires_20260423.xlsx --ticket 2601Z92833
    python agent6.py --comments commentaires_20260423.xlsx --interventions interventions.xlsx
    python agent6.py --install   # crée fichiers de test
"""

import io
import argparse
import logging
import re
import sys
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Optional, List
from enum import Enum

import numpy as np
import pandas as pd
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError

# =============================================================================
# LOGGING — UTF-8 console + fichier
# =============================================================================

_console_stream = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")


class _ColoredFormatter(logging.Formatter):
    _COLORS = {
        "DEBUG":    "\033[36m",
        "INFO":     "\033[32m",
        "WARNING":  "\033[33m",
        "ERROR":    "\033[31m",
        "CRITICAL": "\033[41m",
    }
    _RESET = "\033[0m"

    def format(self, record):
        msg = super().format(record)
        color = self._COLORS.get(record.levelname, "")
        return f"{color}{msg}{self._RESET}" if color else msg


_FMT = "%(asctime)s  %(levelname)-8s  %(message)s"
logging.basicConfig(
    level=logging.INFO,
    format=_FMT,
    datefmt="%H:%M:%S",
    handlers=[logging.FileHandler("agent6.log", encoding="utf-8")],
)
logger = logging.getLogger("msurvey6")
_ch = logging.StreamHandler(_console_stream)
_ch.setFormatter(_ColoredFormatter(_FMT, datefmt="%H:%M:%S"))
logger.addHandler(_ch)
logger.propagate = False

# =============================================================================
# CONSTANTES
# =============================================================================

MSURVEY_URL = "https://msurvey.orange.com/Escalade_PILTSO?k=85546b9d060621c5"
NOW = datetime.now()

# =============================================================================
# ÉNUMÉRATIONS
# =============================================================================


class MotifEscalade(Enum):
    ACTIVATION_OI           = 1
    INFO_OI                 = 2
    ACTIVATION_EDS          = 3
    ROBOT_RDV               = 4
    RETOUR_AT               = 5
    ESCALADE_TP             = 6
    ESCALADE_PILTSO         = 8
    ESCALADE_OI             = 9
    ESCALADE_CA_BL          = 10
    CLOTURE_CLIENT_RETABLI  = 11


class EDSActif(Enum):
    SNOSU8   = "SNOSU8"
    PRITP1   = "PRITP1"
    EDS_CABL = "EDS CABL"
    CA       = "CA"
    # EDS TSO/OC (notre côté) — éligibles motif 9 via commentaire sortant (R4)
    MFTTSO   = "MFTTSO"
    WLKEIC   = "WLKEIC"
    CDNTSO   = "CDNTSO"
    DTVDEC   = "DTVDEC"
    DTVTSO   = "DTVTSO"
    LT7TSO   = "LT7TSO"
    NJRCAC   = "NJRCAC"
    NRKPGD   = "NRKPGD"
    TF7DEC   = "TF7DEC"
    AUTRE    = "Autre"


# EDS TSO/OC — éligibles escalade OI (motif 9 R4) via commentaire sortant
_EDS_TSO_OC = {
    EDSActif.MFTTSO, EDSActif.WLKEIC, EDSActif.CDNTSO, EDSActif.DTVDEC,
    EDSActif.DTVTSO, EDSActif.LT7TSO, EDSActif.NJRCAC, EDSActif.NRKPGD,
    EDSActif.TF7DEC,
}

# =============================================================================
# MODÈLE DE DONNÉES
# =============================================================================


@dataclass
class TicketAnalysis:
    # Identification
    ticket_ref: str = ""

    # EDS et OI
    eds_actif: EDSActif = EDSActif.SNOSU8
    ticket_supporte: str = ""
    ref_tiers: str = ""

    # Activation OI
    oi_activation_date: Optional[datetime] = None
    oi_activation_days: int = 0
    oi_activation_business_days: int = 0

    # Dernière action humaine (non-système)
    derniere_action_date: Optional[datetime] = None
    derniere_action_days: int = 0
    derniere_action_auteur: str = ""
    derniere_action_texte: str = ""

    # Dernier retour GOELAND (pour fill_form → dernier_com_oi)
    dernier_goeland_date: Optional[datetime] = None
    dernier_goeland_texte: str = ""
    dernier_goeland_days: int = 0

    # Dernier commentaire GOELAND ou AGIR (pour détection IPSITE)
    dernier_oi_agir_date: Optional[datetime] = None
    dernier_oi_agir_texte: str = ""

    # DPR
    dpr_date: Optional[datetime] = None
    dpr_depassee_days: int = 0
    dpr_depassee_business_days: int = 0

    # Commentaire sortant OI
    dernier_commentaire_sortant_date: Optional[datetime] = None
    dernier_commentaire_sortant_texte: str = ""
    commentaire_sortant_attente_days: int = 0           # jours ouvrés
    is_commentaire_sortant_solicitation: bool = False

    # IPSITE (détecté dans le dernier com GOELAND/AGIR quand EDS = SNOSU8)
    is_ko_ipsite: bool = False
    ko_ipsite_date: Optional[datetime] = None

    # DRC Téléperformance (motif 6)
    drc_delai_date: Optional[datetime] = None
    drc_delai_business_days: int = 0

    # Client rétabli (motif 11)
    is_client_retabli: bool = False
    client_retabli_date: Optional[datetime] = None
    client_retabli_days: int = 0

    # Flags d'exclusion
    is_derco: bool = False
    is_sfr_xp_fibre: bool = False
    has_sav3: bool = False

    # Commentaire charté en attente
    is_commentaire_charte_en_attente: bool = False
    commentaire_charte_attente_days: int = 0

    # Décision
    necessite_escalade: bool = False
    motif_escalade: MotifEscalade = MotifEscalade.ESCALADE_PILTSO
    sous_motif: str = ""
    message_escalade: str = ""
    justification: str = ""

    def __str__(self) -> str:
        return (f"Ticket {self.ticket_ref} | EDS:{self.eds_actif.value} | "
                f"OI:{self.oi_activation_business_days}j ouvrés | "
                f"Escalade:{'OUI' if self.necessite_escalade else 'NON'}")

# =============================================================================
# UTILITAIRES
# =============================================================================


def _jours_ouvres(start: Optional[datetime], end: Optional[datetime]) -> int:
    if not start or not end:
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

# =============================================================================
# PATTERNS DPR — plusieurs formats Océane
# =============================================================================

_DPR_PATTERNS = [
    # GOELAND : "INFO : Date Prévisionnelle de Rétablissement 26/09/2023 00:00:00"
    r"Date\s+Pr[eé]visionnelle\s+de\s+R[eé]tablissement\s+(\d{1,2}/\d{2}/\d{4})",
    # AGIR    : "...date de rétablissement prévisionnelle : 18/07/2023"
    r"r[eé]tablissement\s+pr[eé]visionnelle?\s*[:\-]\s*(\d{1,2}/\d{2}/\d{4})",
    # Ancien  : "DPR au 18/07/2023" ou "DPR : 18/07/2023"
    r"DPR\s*(?:au|:)?\s*(\d{1,2}[/\-]\d{1,2}[/\-]\d{2,4})",
]

# =============================================================================
# ANALYSEUR DE TICKETS EXCEL
# =============================================================================


class TicketExcelAnalyzer:
    """Analyse les feuilles Excel Océane (1 feuille = 1 ticket)."""

    _SYSTEM_AUTHORS = {"goeland", "agir", "gpc", "rlcgoeland", "system", "automatique"}
    _AUTO_KEYWORDS  = {"clôture automatique", "ticket closed", "modification plage"}

    def parse_excel_ticket(self, sheet_name: str,
                           df_comments: pd.DataFrame,
                           df_interventions: Optional[pd.DataFrame] = None) -> TicketAnalysis:
        a = TicketAnalysis(ticket_ref=sheet_name)
        self._analyze_comments(df_comments, a)
        if df_interventions is not None and not df_interventions.empty:
            self._analyze_interventions(df_interventions, a)
        self._calculate_metrics(a)
        self._detect_special_cases(a)
        logger.info(
            f"[{sheet_name}] EDS={a.eds_actif.value}  "
            f"OI={a.oi_activation_business_days}j ouvrés  "
            f"DPR={'oui' if a.dpr_date else 'non'}  "
            f"LastAction={a.derniere_action_days}j"
        )
        return a

    def _analyze_comments(self, df: pd.DataFrame, a: TicketAnalysis):
        if df.empty:
            return
        df = df.copy()
        df.columns = [str(c).strip().lower() for c in df.columns]

        col_date   = next((c for c in df.columns if "date"   in c), None)
        col_auteur = next((c for c in df.columns if "auteur" in c), None)
        col_texte  = next((c for c in df.columns if "texte"  in c or "commentaire" in c), None)
        col_entite = next((c for c in df.columns if "entit"  in c), None)
        col_action = next((c for c in df.columns if "action" in c), None)

        if not (col_date and col_auteur and col_texte):
            logger.warning(f"[{a.ticket_ref}] colonnes manquantes — ticket ignoré")
            return

        df[col_date] = pd.to_datetime(df[col_date], dayfirst=True, errors="coerce")
        df = df.dropna(subset=[col_date]).sort_values(col_date).reset_index(drop=True)

        for _, row in df.iterrows():
            date_val   = _parse_date(row[col_date])
            auteur     = str(row.get(col_auteur) or "").strip()
            texte      = str(row.get(col_texte)  or "").strip()
            entite     = str(row.get(col_entite) or "").strip() if col_entite else ""
            action_val = str(row.get(col_action) or "").strip() if col_action else ""

            auteur_up  = auteur.upper()
            entite_up  = entite.upper()
            is_goeland = "GOELAND" in auteur_up or "RLCGOELAND" in auteur_up
            is_agir    = "AGIR" in auteur_up

            # 1. Ticket supporté — toujours le plus récent (dernière valeur écrase les précédentes)
            #    Date d'activation OI = première occurrence seulement (pour ancienneté OI)
            if is_goeland or is_agir:
                m = re.search(
                    r"rattachement\s+support\s*\(\S+\)\s*/\s*support[eé]\s*\((\w+)\)",
                    texte, re.IGNORECASE)
                if m:
                    a.ticket_supporte = m.group(1)           # toujours le plus récent
                    if a.oi_activation_date is None:         # première fois = date d'activation
                        a.oi_activation_date = date_val

            # 2. Référence tiers (GOELAND) — toujours la plus récente
            # Chaque intervention GOELAND peut fournir une nouvelle ref tiers ;
            # le df étant trié par date croissante, la dernière valeur écrase les précédentes.
            # Les refs tiers peuvent être purement numériques (ex : 3959828).
            if is_goeland:
                m = re.search(
                    r"R[eé]f[eé]rence\s+tiers\s*[:\-]\s*([A-Za-z0-9]{4,20})",
                    texte, re.IGNORECASE)
                if m:
                    a.ref_tiers = m.group(1).strip()

            # 3. Dernier retour GOELAND (pour fill_form → dernier_com_oi)
            if is_goeland:
                if date_val and (a.dernier_goeland_date is None or date_val > a.dernier_goeland_date):
                    a.dernier_goeland_date = date_val
                    a.dernier_goeland_texte = texte

            # 3b. Dernier commentaire GOELAND ou AGIR (pour détection IPSITE)
            if is_goeland or is_agir:
                if date_val and (a.dernier_oi_agir_date is None or date_val > a.dernier_oi_agir_date):
                    a.dernier_oi_agir_date = date_val
                    a.dernier_oi_agir_texte = texte

            # 5. DPR — tous commentaires, plusieurs formats
            if not a.dpr_date:
                for pat in _DPR_PATTERNS:
                    m = re.search(pat, texte, re.IGNORECASE)
                    if m:
                        dpr = _parse_date(m.group(1).replace("-", "/"))
                        if dpr:
                            a.dpr_date = dpr
                        break

            # 6. Commentaire sortant OI (consultant OC uniquement)
            if "#commentaire-sortant-oi#" in texte.lower() and self._is_consultant_oc(auteur):
                if date_val and (a.dernier_commentaire_sortant_date is None
                                 or date_val > a.dernier_commentaire_sortant_date):
                    a.dernier_commentaire_sortant_date = date_val
                    a.dernier_commentaire_sortant_texte = texte
                    a.is_commentaire_sortant_solicitation = self._is_solicitation_oi(texte)

            # 7. DRC — Délai de Résolution Client Téléperformance (motif 6)
            # Sources directes : DISU-APPUIS-A-CHAUD / TELEPERFORMANCE / PRITP1 en entité
            # Sources indirectes : GPC ou AGIR avec entité SYSEXT
            #   → notification automatique Océane pour les DRC TP (ex : GPC / Systèmes externe)
            is_tp_source = (
                "PRITP1" in entite_up or "TELEPERFORMANCE" in entite_up
                or "DISU-APPUIS-A-CHAUD" in auteur_up
                or "SYSEXT" in entite_up          # GPC/AGIR notification système TP
            )
            if is_tp_source:
                m = re.search(
                    r"D[eé]lai\s*:\s*(\d{1,2}/\d{1,2}/\d{4}(?:\s+\d{2}:\d{2})?)",
                    texte, re.IGNORECASE)
                if m:
                    parsed_drc = _parse_date(m.group(1))
                    # Toujours prendre la DRC la plus récente (df trié asc → dernière itération gagne)
                    if parsed_drc:
                        a.drc_delai_date = parsed_drc
                    # SYSEXT → EDS implicitement PRITP1 (pas d'interventions disponible)
                    if "SYSEXT" in entite_up:
                        a.eds_actif = EDSActif.PRITP1

            # 8. Client rétabli via "Action en cours" = TSO-CLIENT EN SERVICE
            if re.search(r"TSO-CLIENT\s+EN\s+SERVICE", action_val, re.IGNORECASE):
                a.is_client_retabli = True
                if date_val and (a.client_retabli_date is None or date_val > a.client_retabli_date):
                    a.client_retabli_date = date_val

            # 9. Client rétabli via mots-clés commentaires
            # Phrases composées uniquement — évite les faux positifs sur "rétablissement"
            _retabli_kw = [
                "client rétabli", "client rétablie",
                "service rétabli", "accès rétabli",
                "ligne rétablie", "fibre rétablie",
                "fibre ok", "ligne ok", "accès restauré",
            ]
            texte_lower = texte.lower()
            if any(k in texte_lower for k in _retabli_kw):
                a.is_client_retabli = True
                if date_val and (a.client_retabli_date is None or date_val > a.client_retabli_date):
                    a.client_retabli_date = date_val

            # 10. Flags d'exclusion
            if any(k in texte_lower for k in ["derco", "dérangement collectif", "ticket père"]):
                a.is_derco = True
            if any(k in texte_lower for k in ["route occupée", "sfr xp fibre", "xp fibre sfr"]):
                a.is_sfr_xp_fibre = True
            if any(k in texte_lower for k in ["sav 3", "niveau 3", "sav3"]):
                a.has_sav3 = True

        # Dernière action humaine (non-système, non-automatique) — itération décroissante
        for _, row in df.sort_values(col_date, ascending=False).iterrows():
            auteur_l = str(row.get(col_auteur) or "").lower()
            texte_l  = str(row.get(col_texte)  or "").lower()
            if any(s in auteur_l for s in self._SYSTEM_AUTHORS):
                continue
            if any(k in texte_l for k in self._AUTO_KEYWORDS):
                continue
            a.derniere_action_date   = _parse_date(row[col_date])
            a.derniere_action_auteur = str(row.get(col_auteur) or "")
            a.derniere_action_texte  = str(row.get(col_texte)  or "")
            break

    def _is_consultant_oc(self, auteur: str) -> bool:
        """Consultant OC : One-Pilot, Amaris-Nat, ou Nom Prénom."""
        al = auteur.lower()
        return bool(
            re.search(r"one-?pilot|amaris-?nat|sav\s+amaris", al) or
            re.match(r"^[a-zéèêëàâäôöûüç]+\s+[a-zéèêëàâäôöûüç]+$", al)
        )

    def _is_solicitation_oi(self, texte: str) -> bool:
        """Détecte si le commentaire sortant est une sollicitation (pas une info).

        Tous les commentaires sortants contiennent "à transmettre à l'OI" dans leur
        enveloppe standard — on ne peut donc PAS utiliser "transmettre" comme marqueur
        d'information. Seul le contenu entre crochets [ ] est discriminant.
        """
        sol_kw = [
            # Demande de retour / DPR
            "serait-il possible", "prière de nous", "priere de nous", "priére de nous",
            "demande d'expertise", "demande d expertise",
            "état d'avancement", "etat d avancement",
            "dpr fiable", "dpr ou un état",
            "retour pour cette signalisation",
            # Demande de confirmation travaux
            "avez vous fini", "avez vous finis",
            "travaux terminés", "travaux termines",
            # Propositions de dates
            "propositions de dates", "date d'expertise", "date expertise",
            # Relances explicites
            "prière de répondre", "priere de repondre",
            "répondre à notre demande", "repondre a notre demande",
        ]
        # Marqueurs d'information pure (non-sollicitation)
        # NB : "transmettre" et "information" seuls sont EXCLUS car présents dans toutes
        # les enveloppes standard "#Commentaire-sortant-OI# Commentaire à transmettre..."
        info_kw = [
            "pour information", "à titre d'information", "a titre d information",
            "nous vous informons", "noter que", "prendre note",
            "ci-joint pour information", "transmettons ci-joint",
            "fyi",
        ]
        tl = texte.lower()
        return any(k in tl for k in sol_kw) and not any(k in tl for k in info_kw)

    def _analyze_interventions(self, df: pd.DataFrame, a: TicketAnalysis):
        """Détermine l'EDS actif (priorité SNOSU8 > PRITP1 > EDS CABL > CA > EDS TSO/OC)."""
        df = df.copy()
        df.columns = [str(c).strip().lower() for c in df.columns]
        eds_priority = [
            EDSActif.SNOSU8, EDSActif.PRITP1, EDSActif.EDS_CABL, EDSActif.CA,
            EDSActif.MFTTSO, EDSActif.WLKEIC, EDSActif.CDNTSO, EDSActif.DTVDEC,
            EDSActif.DTVTSO, EDSActif.LT7TSO, EDSActif.NJRCAC, EDSActif.NRKPGD,
            EDSActif.TF7DEC,
        ]
        for _, row in df.iterrows():
            row_str = " ".join(str(v) for v in row.values if pd.notna(v)).upper()
            for eds in eds_priority:
                if eds.value in row_str:
                    a.eds_actif = eds
                    return

    def _calculate_metrics(self, a: TicketAnalysis):
        """Calcule tous les délais (calendaires + jours ouvrés)."""
        if a.oi_activation_date:
            a.oi_activation_days          = (NOW - a.oi_activation_date).days
            a.oi_activation_business_days = _jours_ouvres(a.oi_activation_date, NOW)

        if a.derniere_action_date:
            a.derniere_action_days = (NOW - a.derniere_action_date).days

        if a.dernier_goeland_date:
            a.dernier_goeland_days = (NOW - a.dernier_goeland_date).days

        if a.dpr_date and a.dpr_date < NOW:
            a.dpr_depassee_days          = (NOW - a.dpr_date).days
            a.dpr_depassee_business_days = _jours_ouvres(a.dpr_date, NOW)

        if a.dernier_commentaire_sortant_date:
            a.commentaire_sortant_attente_days = _jours_ouvres(
                a.dernier_commentaire_sortant_date, NOW)

        # ko_ipsite_date sera renseigné par _detect_special_cases (après _calculate_metrics)

        if a.is_client_retabli and a.client_retabli_date:
            a.client_retabli_days = (NOW - a.client_retabli_date).days

        if a.drc_delai_date and a.drc_delai_date < NOW:
            a.drc_delai_business_days = _jours_ouvres(a.drc_delai_date, NOW)

    def _detect_special_cases(self, a: TicketAnalysis):
        if a.eds_actif == EDSActif.SNOSU8 and a.dernier_goeland_days >= 2:
            a.is_commentaire_charte_en_attente = True
            a.commentaire_charte_attente_days  = a.dernier_goeland_days

        # IPSITE dans le dernier commentaire GOELAND ou AGIR + EDS SNOSU8
        if (a.eds_actif == EDSActif.SNOSU8
                and a.dernier_oi_agir_texte
                and "ipsite" in a.dernier_oi_agir_texte.lower()):
            a.is_ko_ipsite   = True
            a.ko_ipsite_date = a.dernier_oi_agir_date

        # DERCO "en cours" : invalider le flag si le dernier com GOELAND/AGIR
        # ne mentionne plus DERCO (un DERCO ancien = résolu, ne doit pas bloquer l'escalade)
        if a.is_derco and a.dernier_oi_agir_texte:
            _derco_kw = ["derco", "dérangement collectif", "ticket père"]
            if not any(k in a.dernier_oi_agir_texte.lower() for k in _derco_kw):
                logger.debug(f"[{a.ticket_ref}] DERCO historique résolu — flag retiré")
                a.is_derco = False

# =============================================================================
# MOTEUR DE DÉCISION TSO
# =============================================================================


class TSODecisionEngine:
    """Applique les règles métier TSO (priorité top-to-bottom)."""

    MESSAGES = {
        MotifEscalade.ACTIVATION_OI:
            "Bonjour, merci d'activer l'OI sur ce ticket. Cordialement",
        MotifEscalade.INFO_OI:
            "Bonjour, merci de bien vouloir prendre en compte les informations transmises "
            "et de revenir vers nous. Cordialement",
        MotifEscalade.ESCALADE_TP:
            "Bonjour, PRITP1 est activé depuis plus de 3j sans action enregistrée. "
            "Merci de reprendre le traitement dans les meilleurs délais. Cordialement",
        MotifEscalade.ESCALADE_PILTSO:
            "Bonjour, SNOSU8 est activé sans ref tiers ni commentaire de suivi depuis plus de 3j. "
            "Merci d'intervenir. Cordialement",
        MotifEscalade.ESCALADE_OI:
            "Bonjour, prière de nous fournir une DPR ou un état d'avancement fiable "
            "sur ce dossier, cordialement",
        MotifEscalade.CLOTURE_CLIENT_RETABLI:
            "Bonjour, le client est rétabli depuis plus de 48h. "
            "Merci de procéder à la clôture du ticket. Cordialement",
    }

    SOUS_MOTIFS_8 = {
        "1": "Un commentaire charté n'a pas été pris en compte dans les 4h",
        "2": "Le ticket supporté n'a pas de référence tiers depuis plus de 2j",
        "3": "L'OI ou la BL OC n'a pas été activé par AGIR suite à la clôture TSO depuis + de 2j",
        "4": "Le ticket n'est pas parti en ROI suite au retour de l'OI supérieur à 48h",
        "5": "Je ne trouve pas mon cas de gestion",
        "6": "Ticket V3 en Echec",
    }

    def __init__(self):
        self.stats = {"total": 0, "escalades": 0, "rejets": 0, "by_motif": {}}

    def decide(self, a: TicketAnalysis) -> TicketAnalysis:
        self.stats["total"] += 1

        # Exclusions globales
        if a.is_derco:
            return self._reject(a, "Ticket père DERCO en cours — pas d'escalade individuelle")
        if a.is_sfr_xp_fibre:
            return self._reject(a, "Route occupée SFR/XP Fibre — hors périmètre")
        if a.has_sav3:
            return self._reject(a, "Ticket déjà en SAV3")

        # R1 : Client rétabli > 48h → Motif 11
        if a.is_client_retabli and a.client_retabli_days >= 2:
            return self._escalade(a, MotifEscalade.CLOTURE_CLIENT_RETABLI,
                                  f"Client rétabli depuis {a.client_retabli_days}j")

        # R2 : PRITP1 + DRC dépassée ≥ 3j ouvrés (jours fermés) → Motif 6
        if (a.eds_actif == EDSActif.PRITP1
                and a.drc_delai_date and a.drc_delai_business_days >= 3):
            drc_str = a.drc_delai_date.strftime("%d/%m/%Y")
            msg = (f"DRC dépassé depuis {drc_str} (délai), "
                   "prière de nous rendre le dossier afin de poursuivre le traitement")
            return self._escalade(
                a, MotifEscalade.ESCALADE_TP,
                f"PRITP1 DRC dépassée de {a.drc_delai_business_days}j ouvrés",
                message=msg)

        # R3 : PRITP1 sans DRC et sans action ≥ 3j → Motif 6
        if a.eds_actif == EDSActif.PRITP1 and a.derniere_action_days >= 3:
            msg = (f"PRITP1 actif depuis {a.derniere_action_days}j sans action enregistrée, "
                   "prière de nous rendre le dossier afin de poursuivre le traitement")
            return self._escalade(
                a, MotifEscalade.ESCALADE_TP,
                f"PRITP1 sans action depuis {a.derniere_action_days}j",
                message=msg)

        # R4 : Commentaire sortant sollicitation > 5j ouvrés sans retour OI → Motif 9
        if (a.is_commentaire_sortant_solicitation
                and a.commentaire_sortant_attente_days >= 5
                and (a.dernier_goeland_date is None
                     or a.dernier_goeland_date <= a.dernier_commentaire_sortant_date)):
            return self._escalade(a, MotifEscalade.ESCALADE_OI,
                                  f"Com. sortant sans retour OI depuis "
                                  f"{a.commentaire_sortant_attente_days}j ouvrés")

        # R5 : DPR dépassée > 3j ouvrés → Motif 9
        if (a.dpr_date and a.dpr_depassee_business_days >= 3
                and a.ticket_supporte and a.ref_tiers):
            return self._escalade(a, MotifEscalade.ESCALADE_OI,
                                  f"DPR du {a.dpr_date.strftime('%d/%m/%Y')} "
                                  f"dépassée de {a.dpr_depassee_business_days}j ouvrés")

        # R6 : OI activé > 15j ouvrés sans DPR → Motif 9
        if (a.ticket_supporte and a.ref_tiers
                and a.oi_activation_business_days >= 15 and not a.dpr_date):
            return self._escalade(a, MotifEscalade.ESCALADE_OI,
                                  f"OI activé depuis {a.oi_activation_business_days}j ouvrés sans DPR")

        # R7 : SNOSU8 + supporté sans ref tiers > 2j → Motif 8 / ss-motif 2
        if (a.eds_actif == EDSActif.SNOSU8 and a.ticket_supporte
                and not a.ref_tiers and a.oi_activation_days >= 2):
            return self._escalade8(a, "2",
                                   f"Pas de référence tiers depuis {a.oi_activation_days}j")

        # R8 : IPSITE dans dernier com GOELAND/AGIR + SNOSU8 → Motif 8
        # ss2 si ticket supporté présent sans ref tiers, ss5 sinon
        if a.eds_actif == EDSActif.SNOSU8 and a.is_ko_ipsite:
            ss = "2" if (a.ticket_supporte and not a.ref_tiers) else "5"
            return self._escalade8(a, ss, "IPSITE dans dernier commentaire GOELAND/AGIR")

        # R9 : SNOSU8 sans action > 3j → Motif 8 / ss-motif 2
        # (si SNOSU8 actif depuis >3j sans suivi, la ref tiers est absente ou non mise à jour)
        if a.eds_actif == EDSActif.SNOSU8 and a.derniere_action_days >= 3:
            return self._escalade8(a, "2",
                                   f"SNOSU8 sans action depuis {a.derniere_action_days}j")

        # R10 : OI non activé → Motif 1
        if not a.ticket_supporte or not a.ref_tiers:
            return self._escalade(a, MotifEscalade.ACTIVATION_OI,
                                  "OI non activé (ticket supporté ou ref tiers manquant)")

        # Fallback → Motif 8 / ss-motif 5
        return self._escalade8(a, "5", "Cas non identifié dans les règles métier")

    def _reject(self, a: TicketAnalysis, reason: str) -> TicketAnalysis:
        a.necessite_escalade = False
        a.justification = reason
        self.stats["rejets"] += 1
        logger.info(f"[{a.ticket_ref}] SKIP — {reason}")
        return a

    def _escalade(self, a: TicketAnalysis, motif: MotifEscalade, justif: str,
                  message: str = None) -> TicketAnalysis:
        a.necessite_escalade = True
        a.motif_escalade   = motif
        a.message_escalade = message if message is not None else self.MESSAGES.get(motif, "")
        a.justification    = justif
        self.stats["escalades"] += 1
        self.stats["by_motif"][motif.value] = self.stats["by_motif"].get(motif.value, 0) + 1
        logger.info(f"[{a.ticket_ref}] Motif {motif.value} ({motif.name}) — {justif}")
        return a

    def _escalade8(self, a: TicketAnalysis, ss: str, justif: str) -> TicketAnalysis:
        a.sous_motif = ss
        return self._escalade(a, MotifEscalade.ESCALADE_PILTSO, justif)

    def print_stats(self):
        print("\n" + "=" * 60)
        print("  STATISTIQUES DE DÉCISION TSO")
        print("=" * 60)
        print(f"  Total analysés : {self.stats['total']}")
        print(f"  Escalades      : {self.stats['escalades']}")
        print(f"  Rejets/Skips   : {self.stats['rejets']}")
        if self.stats["by_motif"]:
            print("\n  Par motif :")
            for m, n in sorted(self.stats["by_motif"].items()):
                print(f"    Motif {m:2d} : {n} ticket(s)")
        print("=" * 60)

# =============================================================================
# XPATHS — Placeholders à remplacer (F12 → Copier XPath dans le navigateur)
# Remplacez "xpath=TODO_..." par le vrai XPath ou fournissez le HTML outer.
# =============================================================================

# Préfixes XPath réutilisables
_QC   = "//*[@id='questionsContainer']/div/div"  # racine des divs de questions
_MC   = "//*[@id='mainContainer']"
_QA   = "//*[@id='questionsContainer']"           # racine du container (sans /div/div)
_OPTS = "/div[2]/div[1]/div"                       # chemin interne liste d'options (motifs/ss-motifs)

XPATHS = {
    # ── Bouton Continuer ─────────────────────────────────────────────────────
    "_continuer": f"xpath={_MC}/div[6]/button",

    # ── Champs TOUJOURS visibles ─────────────────────────────────────────────
    # Référence du ticket SUPPORT (question permanente, div[2]/div[2])
    "ref_ticket":       f"xpath={_QC}[2]/div[2]//input",
    # Date de la dernière action significative (div[3])
    "date_last_action": f"xpath={_QC}[3]//input",

    # ── OUI / NON — L'OI est-il activé ? (div[4]) ───────────────────────────
    "oi_oui": (f"xpath={_QC}[4]//*["
               "starts-with(normalize-space(.),'OUI') or @value='OUI']"),
    "oi_non": (f"xpath={_QC}[4]//*["
               "starts-with(normalize-space(.),'NON') or @value='NON']"),

    # ── Champs OI — n'apparaissent QUE si OUI est coché ─────────────────────
    # Référence ticket SUPPORTÉ (div[5]/div[2] — inséré dynamiquement)
    "ref_supportee":  f"xpath={_QC}[5]/div[2]//input",
    # Référence tiers / ref OI (div[6])
    "ref_tiers":      f"xpath={_QC}[6]//input",
    # Date de création du ticket supporté (div[7])
    "date_supportee": f"xpath={_QC}[7]//input",
    # Dernier commentaire de l'OI / GOELAND (div[8])
    "dernier_com_oi": f"xpath={_QC}[8]//textarea | {_QC}[8]//input",

    # ── EDS actif — XPATHs par CONTENU (indépendants du numéro de div) ───────
    # Quand NON : EDS est à div[5]   | Quand OUI : EDS est à div[9] (décalé +4)
    # → On cible directement le texte du label/radio pour éviter ce décalage.
    "eds_snosu8": (f"xpath={_QA}//*["
                   "normalize-space(.)='SNOSU8' or @value='SNOSU8']"),
    "eds_pritp1": (f"xpath={_QA}//*["
                   "normalize-space(.)='PRITP1' or @value='PRITP1']"),
    "eds_cabl":   (f"xpath={_QA}//*["
                   "normalize-space(.)='EDS CABL' or @value='EDS CABL' "
                   "or (contains(.,'CABL') and not(contains(.,'SNOSU8')))]"),
    "eds_ca":     (f"xpath={_QA}//*["
                   "(normalize-space(.)='CA' or @value='CA') "
                   "and not(contains(.,'CABL')) and not(contains(.,'EDS'))]"),

    # ── Motifs 1..11 — positionnels (label[N] = motif N, confirmé en prod) ───────
    # Structure : div[6]/div[2]/div[1]/div/label[N]  quand NON
    #             div[10]/div[2]/div[1]/div/label[N] quand OUI (décalage +4)
    # _OPTS = "/div[2]/div[1]/div" — chemin interne options (défini ci-dessus)
    "motif_1":  f"xpath={_QC}[6]{_OPTS}/label[1]  | {_QC}[10]{_OPTS}/label[1]",
    "motif_2":  f"xpath={_QC}[6]{_OPTS}/label[2]  | {_QC}[10]{_OPTS}/label[2]",
    "motif_3":  f"xpath={_QC}[6]{_OPTS}/label[3]  | {_QC}[10]{_OPTS}/label[3]",
    "motif_4":  f"xpath={_QC}[6]{_OPTS}/label[4]  | {_QC}[10]{_OPTS}/label[4]",
    "motif_5":  f"xpath={_QC}[6]{_OPTS}/label[5]  | {_QC}[10]{_OPTS}/label[5]",
    "motif_6":  f"xpath={_QC}[6]{_OPTS}/label[6]  | {_QC}[10]{_OPTS}/label[6]",
    "motif_7":  f"xpath={_QC}[6]{_OPTS}/label[7]  | {_QC}[10]{_OPTS}/label[7]",
    "motif_8":  f"xpath={_QC}[6]{_OPTS}/label[8]  | {_QC}[10]{_OPTS}/label[8]",
    "motif_9":  f"xpath={_QC}[6]{_OPTS}/label[9]  | {_QC}[10]{_OPTS}/label[9]",
    "motif_10": f"xpath={_QC}[6]{_OPTS}/label[10] | {_QC}[10]{_OPTS}/label[10]",
    "motif_11": f"xpath={_QC}[6]{_OPTS}/label[11] | {_QC}[10]{_OPTS}/label[11]",

    # ── Sous-motifs — positionnels (label[N]/div[1] = sous-motif N, confirmé en prod) ──
    # Structure : div[7]/div[2]/div[1]/div/label[N]/div[1]  quand NON
    #             div[11]/div[2]/div[1]/div/label[N]/div[1] quand OUI (décalage +4)
    "sous_motif_1": f"xpath={_QC}[7]{_OPTS}/label[1]/div[1] | {_QC}[11]{_OPTS}/label[1]/div[1]",
    "sous_motif_2": f"xpath={_QC}[7]{_OPTS}/label[2]/div[1] | {_QC}[11]{_OPTS}/label[2]/div[1]",
    "sous_motif_3": f"xpath={_QC}[7]{_OPTS}/label[3]/div[1] | {_QC}[11]{_OPTS}/label[3]/div[1]",
    "sous_motif_4": f"xpath={_QC}[7]{_OPTS}/label[4]/div[1] | {_QC}[11]{_OPTS}/label[4]/div[1]",
    "sous_motif_5": f"xpath={_QC}[7]{_OPTS}/label[5]/div[1] | {_QC}[11]{_OPTS}/label[5]/div[1]",
    "sous_motif_6": f"xpath={_QC}[7]{_OPTS}/label[6]/div[1] | {_QC}[11]{_OPTS}/label[6]/div[1]",

    # ── Message d'escalade ────────────────────────────────────────────────────
    # div[7]/div[2]/div[1]/…/textarea quand NON | div[11]/… quand OUI (décalage +4)
    "message": (f"xpath={_QC}[7]/div[2]/div[1]//textarea "
                f"| {_QC}[11]/div[2]/div[1]//textarea"),
}

_EDS_KEY = {
    EDSActif.SNOSU8:   "eds_snosu8",
    EDSActif.PRITP1:   "eds_pritp1",
    EDSActif.EDS_CABL: "eds_cabl",
    EDSActif.CA:       "eds_ca",
    # EDS TSO/OC — pas de radio dédié dans MSURVEY ; à confirmer avec équipe
    EDSActif.MFTTSO:   "eds_ca",
    EDSActif.WLKEIC:   "eds_ca",
    EDSActif.CDNTSO:   "eds_ca",
    EDSActif.DTVDEC:   "eds_ca",
    EDSActif.DTVTSO:   "eds_ca",
    EDSActif.LT7TSO:   "eds_ca",
    EDSActif.NJRCAC:   "eds_ca",
    EDSActif.NRKPGD:   "eds_ca",
    EDSActif.TF7DEC:   "eds_ca",
    EDSActif.AUTRE:    "eds_ca",
}

# =============================================================================
# AUTOMATISATION MSURVEY
# =============================================================================


class MSURVEYAutomation:
    """Remplissage du formulaire MSURVEY via Playwright (navigateur visible)."""

    # Sélecteurs CSS de secours (utilisés si XPATHS encore en TODO)
    SELECTORS = {
        "ticket_ref":      ["input[placeholder*='référence']", "input[placeholder*='ticket']",
                            "input[name*='reference']", "input[type='text']:first-of-type"],
        "ref_tiers":       ["input[placeholder*='tiers']", "input[name*='tiers']"],
        "date_supportee":  ["input[placeholder*='jj/mm']", "input[placeholder*='date']"],
        "date_last_action":["input[placeholder*='date']", "input[type='date']"],
        "dernier_com_oi":  ["textarea[name*='oi']", "textarea"],
        "message":         ["textarea[placeholder*='message']",
                            "textarea[placeholder*='commentaire']", "textarea"],
        "submit":          ["button[type='submit']", "input[type='submit']",
                            "button:has-text('Suivant')", "button:has-text('Valider')"],
    }

    def __init__(self, headless: bool = False, slow_mo: int = 800):
        self.headless    = headless
        self.slow_mo     = slow_mo
        self.playwright  = None
        self.browser     = None
        self.context     = None
        self.page        = None

    def setup(self):
        logger.info("Initialisation de Playwright...")
        self.playwright = sync_playwright().start()
        self.browser = self.playwright.chromium.launch(
            headless=self.headless,
            slow_mo=self.slow_mo,
            args=["--window-size=1440,900",
                  "--disable-blink-features=AutomationControlled"],
        )
        self.context = self.browser.new_context(
            viewport={"width": 1440, "height": 900},
            user_agent="Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
        )
        self.page = self.context.new_page()
        logger.info("Playwright initialisé")

    def teardown(self):
        if self.browser:
            self.browser.close()
        if self.playwright:
            self.playwright.stop()
        logger.info("Playwright fermé")

    def navigate_to_form(self):
        logger.info(f"Navigation vers {MSURVEY_URL}")
        try:
            self.page.goto(MSURVEY_URL, wait_until="networkidle", timeout=30_000)
            time.sleep(2)
            self.page.screenshot(path="debug_initial.png")
            self._click_continue_button()
            self.page.wait_for_selector("input, textarea, [type='radio']", timeout=20_000)
            logger.info("Formulaire MSURVEY chargé")
        except PlaywrightTimeoutError:
            logger.error("Timeout lors du chargement du formulaire")
            raise
        except Exception as e:
            logger.error(f"Erreur de navigation : {e}")
            raise

    def _click_continue_button(self):
        strategies = [
            # Stratégie 0 : XPATH exact fourni par l'utilisateur
            lambda: self.page.locator(XPATHS["_continuer"]).click(),
            # Stratégies de secours
            lambda: self.page.get_by_role("button",
                        name=re.compile("continuer", re.I)).first.click(),
            lambda: self.page.locator("button:has-text('Continuer')").first.click(),
            lambda: self.page.locator("input[value*='Continuer']").first.click(),
            lambda: self.page.evaluate("""() => {
                for (const b of document.querySelectorAll('button,input[type="submit"],a')) {
                    if ((b.textContent || b.value || '').toLowerCase().includes('continuer')) {
                        b.click(); return true;
                    }
                }
            }"""),
        ]
        for i, s in enumerate(strategies):
            try:
                s()
                label = "XPATH exact" if i == 0 else f"fallback {i}"
                logger.info(f"Bouton Continuer cliqué ({label})")
                time.sleep(1)
                return
            except Exception:
                continue
        logger.warning("Bouton Continuer non trouvé — continuation directe")

    # ── Helpers bas niveau ────────────────────────────────────────────────────

    def _clic(self, xpath_key: str) -> bool:
        """Clic via XPATH si la clé n'est pas TODO."""
        xp = XPATHS.get(xpath_key, "")
        if "TODO" in xp:
            return False
        try:
            self.page.locator(xp).click()
            logger.debug(f"  clic XPATH {xpath_key}")
            return True
        except Exception as e:
            logger.warning(f"  clic XPATH {xpath_key} échoué : {e}")
            return False

    def _saisie(self, xpath_key: str, valeur: str) -> bool:
        """Saisie via XPATH si la clé n'est pas TODO."""
        xp = XPATHS.get(xpath_key, "")
        if "TODO" in xp:
            return False
        try:
            loc = self.page.locator(xp)
            loc.click()
            loc.fill("")
            loc.type(valeur, delay=60)
            logger.debug(f"  saisie XPATH {xpath_key} : {valeur[:60]}")
            return True
        except Exception as e:
            logger.warning(f"  saisie XPATH {xpath_key} échouée : {e}")
            return False

    def _fill_field(self, field_key: str, value: str) -> bool:
        """Remplit un champ texte via XPATH (priorité) puis CSS (fallback)."""
        if self._saisie(field_key, value):
            return True
        for sel in self.SELECTORS.get(field_key, []):
            try:
                loc = self.page.locator(sel).first
                if loc.is_visible():
                    loc.click()
                    loc.fill("")
                    loc.type(value, delay=50)
                    logger.debug(f"  saisie CSS {field_key}")
                    return True
            except Exception:
                continue
        logger.warning(f"  champ '{field_key}' non trouvé")
        return False

    def _select_radio(self, value: str) -> bool:
        """Sélectionne un radio par valeur, puis par texte."""
        try:
            self.page.locator(f"input[type='radio'][value*='{value}']").first.click()
            return True
        except Exception:
            pass
        try:
            self.page.get_by_text(value, exact=False).first.click()
            return True
        except Exception:
            pass
        logger.warning(f"  radio non trouvé pour : {value}")
        return False

    def _select_motif(self, motif_number: int) -> bool:
        if self._clic(f"motif_{motif_number}"):
            return True
        try:
            self.page.get_by_text(f"{motif_number})", exact=False).first.click()
            logger.debug(f"  motif {motif_number} par texte")
            return True
        except Exception:
            pass
        logger.warning(f"  motif {motif_number} non trouvé")
        return False

    def _select_sous_motif(self, sous_motif: str) -> bool:
        if self._clic(f"sous_motif_{sous_motif}"):
            return True
        try:
            self.page.get_by_text(f"{sous_motif})", exact=False).first.click()
            logger.debug(f"  sous-motif {sous_motif} par texte")
            return True
        except Exception:
            pass
        logger.warning(f"  sous-motif {sous_motif} non trouvé")
        return False

    def fill_form(self, a: TicketAnalysis):
        sm_label = f" / ss-motif {a.sous_motif}" if a.sous_motif else ""
        logger.info(f"[{a.ticket_ref}] Remplissage — Motif {a.motif_escalade.value}{sm_label}")
        try:
            # 1. Référence du ticket (champ principal, div[2]/div[2], toujours visible)
            self._fill_field("ref_ticket", a.ticket_ref)
            time.sleep(0.4)

            # 2. Date de la dernière action (div[3], toujours visible)
            if a.derniere_action_date:
                self._fill_field("date_last_action",
                                 a.derniere_action_date.strftime("%d/%m/%Y"))
                time.sleep(0.4)

            # 3. L'OI est-il activé ? (div[4], toujours visible)
            oi_active = bool(a.ticket_supporte and a.ref_tiers)
            if not self._clic("oi_oui" if oi_active else "oi_non"):
                self._select_radio("OUI" if oi_active else "NON")
            # Attendre l'apparition des champs dynamiques (OUI insère div[5..8])
            time.sleep(1.5)

            # 4. Champs conditionnels — n'apparaissent QUE si OUI est coché
            if oi_active:
                # Référence ticket supporté (div[5]/div[2])
                if a.ticket_supporte:
                    self._fill_field("ref_supportee", a.ticket_supporte)
                    time.sleep(0.4)

                # Référence tiers / ref OI (div[6])
                if a.ref_tiers:
                    self._fill_field("ref_tiers", a.ref_tiers)
                    time.sleep(0.4)

                # Date de création du ticket supporté (div[7])
                if a.oi_activation_date:
                    self._fill_field("date_supportee",
                                     a.oi_activation_date.strftime("%d/%m/%Y"))
                    time.sleep(0.4)

                # Dernier commentaire de l'OI / GOELAND (div[8])
                if a.dernier_goeland_texte:
                    self._fill_field("dernier_com_oi", a.dernier_goeland_texte[:1000])
                    time.sleep(0.4)

            # 5. EDS actif (content-based xpath — indépendant du décalage de div)
            eds_key   = _EDS_KEY.get(a.eds_actif, "eds_ca")
            eds_label = {
                EDSActif.SNOSU8:   "SNOSU8",
                EDSActif.PRITP1:   "PRITP1",
                EDSActif.EDS_CABL: "EDS CABL",
            }.get(a.eds_actif, "CA")
            if not self._clic(eds_key):
                self._select_radio(eds_label)
            time.sleep(0.4)

            # 6. Motif (content-based xpath)
            self._select_motif(a.motif_escalade.value)
            time.sleep(0.6)

            # 7. Sous-motif (motif 8 uniquement — div dynamique après clic motif)
            if a.motif_escalade == MotifEscalade.ESCALADE_PILTSO and a.sous_motif:
                time.sleep(0.5)  # attendre l'affichage de la liste sous-motifs
                self._select_sous_motif(a.sous_motif)
                time.sleep(0.5)

            # 8. Message d'escalade
            if a.message_escalade:
                self._fill_field("message", a.message_escalade)
                time.sleep(0.4)

            self.page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
            self.page.screenshot(path=f"debug_final_{a.ticket_ref}.png")
            logger.info(f"[{a.ticket_ref}] Formulaire rempli — soumission manuelle requise")

        except Exception as e:
            logger.error(f"[{a.ticket_ref}] Erreur remplissage : {e}")
            raise

    def submit_form(self) -> bool:
        for sel in self.SELECTORS["submit"]:
            try:
                btn = self.page.locator(sel).first
                if btn.is_visible():
                    btn.click()
                    logger.info("Formulaire soumis")
                    time.sleep(2)
                    return True
            except Exception:
                continue
        logger.warning("Bouton de soumission non trouvé")
        return False

# =============================================================================
# GESTIONNAIRE DE FICHIERS EXCEL
# =============================================================================


class ExcelFileManager:
    """Charge et analyse les fichiers Excel (commentaires + interventions)."""

    def __init__(self, comments_path: str, interventions_path: Optional[str] = None):
        self.comments_path      = Path(comments_path)
        self.interventions_path = Path(interventions_path) if interventions_path else None
        self.analyzer           = TicketExcelAnalyzer()
        if not self.comments_path.exists():
            raise FileNotFoundError(f"Fichier non trouvé : {comments_path}")

    def load_all_tickets(self, sheet_filter: Optional[str] = None) -> List[TicketAnalysis]:
        logger.info(f"Chargement : {self.comments_path}")
        xl     = pd.ExcelFile(self.comments_path)
        sheets = xl.sheet_names

        if sheet_filter:
            sheets = [s for s in sheets if sheet_filter.lower() in s.lower()]
            logger.info(f"Filtre '{sheet_filter}' : {len(sheets)} feuille(s)")

        interv_df = None
        if self.interventions_path and self.interventions_path.exists():
            il = pd.ExcelFile(self.interventions_path)
            interv_df = il.parse(il.sheet_names[0])
            logger.info(f"Interventions : {self.interventions_path}")

        tickets: List[TicketAnalysis] = []
        for sheet in sheets:
            logger.info(f"  Analyse : {sheet}")
            try:
                tickets.append(
                    self.analyzer.parse_excel_ticket(sheet, xl.parse(sheet), interv_df))
            except Exception as e:
                logger.error(f"  Erreur {sheet} : {e}")

        logger.info(f"{len(tickets)} ticket(s) analysé(s)")
        return tickets

# =============================================================================
# AGENT PRINCIPAL
# =============================================================================


class MSURVEYAgent:
    """Orchestrateur : lecture → décision → remplissage → confirmation manuelle."""

    def __init__(self, headless: bool = False, slow_mo: int = 800):
        self.decision_engine = TSODecisionEngine()
        self.automation      = MSURVEYAutomation(headless=headless, slow_mo=slow_mo)
        self.headless        = headless

    def run(self, comments_path: str,
            interventions_path: Optional[str] = None,
            sheet_filter: Optional[str] = None,
            auto_submit: bool = False):

        print("\n" + "=" * 70)
        print("  MSURVEY TSO ESCALATION AGENT — v6")
        print("=" * 70)

        try:
            fm          = ExcelFileManager(comments_path, interventions_path)
            all_tickets = fm.load_all_tickets(sheet_filter)

            if not all_tickets:
                logger.error("Aucun ticket à traiter")
                return

            to_escalate = [self.decision_engine.decide(t) for t in all_tickets
                           if self.decision_engine.decide(t).necessite_escalade]

            # Re-run decision cleanly (avoid double-counting in stats)
            self.decision_engine.stats = {"total": 0, "escalades": 0, "rejets": 0, "by_motif": {}}
            to_escalate = []
            for t in all_tickets:
                t = self.decision_engine.decide(t)
                if t.necessite_escalade:
                    to_escalate.append(t)

            self._print_summary(all_tickets, to_escalate)

            if not to_escalate:
                logger.info("Aucune escalade nécessaire")
                return

            if not self._confirm_escalation(to_escalate):
                logger.info("Opération annulée")
                return

            self.automation.setup()
            try:
                self.automation.navigate_to_form()
                for i, t in enumerate(to_escalate, 1):
                    logger.info(f"\n── Ticket {i}/{len(to_escalate)} : {t.ticket_ref} ──")
                    try:
                        if i > 1:
                            self.automation.page.goto(
                                MSURVEY_URL, wait_until="networkidle", timeout=30_000)
                            time.sleep(2)
                        self.automation.fill_form(t)
                        if auto_submit:
                            self.automation.submit_form()
                        if i < len(to_escalate):
                            input(f"\n[{t.ticket_ref}] Vérifiez le formulaire, "
                                  "puis appuyez sur Entrée pour continuer...")
                    except Exception as e:
                        logger.error(f"[{t.ticket_ref}] Erreur : {e}")

                logger.info(f"\nTraitement terminé : {len(to_escalate)} ticket(s) rempli(s)")
                if not auto_submit:
                    logger.info("Soumission manuelle requise — vérifiez puis cliquez Suivant")
                if not self.headless:
                    logger.info("Navigateur ouvert 120 s. Ctrl+C pour fermer.")
                    try:
                        time.sleep(120)
                    except KeyboardInterrupt:
                        pass
            finally:
                self.automation.teardown()

        except Exception as e:
            logger.error(f"Erreur fatale : {e}")
            raise
        finally:
            self.decision_engine.print_stats()

    def _print_summary(self, all_tickets: List[TicketAnalysis],
                       to_escalate: List[TicketAnalysis]):
        print("\n" + "=" * 70)
        print("  RÉSUMÉ DES DÉCISIONS TSO")
        print("=" * 70)
        print(f"  Total analysés : {len(all_tickets)}")
        print(f"  Escalades      : {len(to_escalate)}")
        print(f"  Non escaladés  : {len(all_tickets) - len(to_escalate)}")
        if to_escalate:
            print("\n  Tickets à escalader :")
            for t in to_escalate:
                sm = f"/ss{t.sous_motif}" if t.sous_motif else ""
                oi = "OUI" if (t.ticket_supporte and t.ref_tiers) else "NON"
                print(f"    • {t.ticket_ref:<22}  "
                      f"Motif {t.motif_escalade.value}{sm:<6}  "
                      f"OI:{oi}  EDS:{t.eds_actif.value}")
        print("=" * 70)

    def _confirm_escalation(self, tickets: List[TicketAnalysis]) -> bool:
        if self.headless:
            return True
        print("\n" + "=" * 70)
        print("  CONFIRMATION REQUISE")
        print("=" * 70)
        for t in tickets:
            sm = f" / ss-motif {t.sous_motif}" if t.sous_motif else ""
            print(f"\n  Ticket        : {t.ticket_ref}")
            print(f"  Motif         : {t.motif_escalade.value}{sm} — {t.motif_escalade.name}")
            print(f"  Justification : {t.justification}")
            print(f"  Message       : {t.message_escalade[:80]}...")
        print("\n" + "=" * 70)
        rep = input("\nProcéder à l'escalade ? (oui/non) : ").strip().lower()
        return rep in ("oui", "o", "yes", "y", "")

# =============================================================================
# UTILITAIRES — FICHIERS DE TEST
# =============================================================================


def create_test_files():
    """Crée des fichiers Excel de test pour valider l'agent sans Océane."""
    from datetime import timedelta
    print("Création des fichiers de test...")

    now = datetime.now()

    data_motif9 = {
        "Date":      [(now - timedelta(days=20)).strftime("%d/%m/%Y %H:%M:%S"),
                     (now - timedelta(days=18)).strftime("%d/%m/%Y %H:%M:%S")],
        "Auteur":    ["AGIR", "GOELAND"],
        "Entité":    ["SNOSU8", "SNOSU8"],
        "Texte":     [
            "rattachement support (INC-2024-TEST) / supporté (2401X00001)",
            "Référence tiers : F509714702 — DPR au 01/05/2024",
        ],
        "Opération": ["Commentaires", "Commentaires"],
    }
    data_motif6 = {
        "Date":      [(now - timedelta(days=5)).strftime("%d/%m/%Y %H:%M:%S")],
        "Auteur":    ["Disu-Appuis-A-Chaud arn"],
        "Entité":    ["TELEPERFORMANCE TUNISIE - MUTATION(PRITP1)"],
        "Texte":     ["DRC : 99388 minutes. Délai : 24/04/2024 11:30"],
        "Opération": ["Commentaires"],
    }
    data_motif1 = {
        "Date":      [(now - timedelta(days=3)).strftime("%d/%m/%Y %H:%M:%S")],
        "Auteur":    ["AGIR"],
        "Entité":    ["SNOSU8"],
        "Texte":     ["Ticket créé. En attente activation OI."],
        "Opération": ["Commentaires"],
    }

    with pd.ExcelWriter("test_comments.xlsx") as w:
        pd.DataFrame(data_motif9).to_excel(w, sheet_name="TEST-MOTIF9-DPR",    index=False)
        pd.DataFrame(data_motif6).to_excel(w, sheet_name="TEST-MOTIF6-PRITP1", index=False)
        pd.DataFrame(data_motif1).to_excel(w, sheet_name="TEST-MOTIF1-OI-NON", index=False)

    pd.DataFrame({
        "Date": [now.strftime("%d/%m/%Y %H:%M:%S")],
        "EDS":  ["SNOSU8"],
        "État": ["Acquittée"],
    }).to_excel("test_interventions.xlsx", index=False)

    print("Fichiers créés : test_comments.xlsx / test_interventions.xlsx")
    print("Test : python agent6.py --comments test_comments.xlsx")

# =============================================================================
# ENTRY POINT
# =============================================================================


def main():
    ap = argparse.ArgumentParser(
        description="MSURVEY TSO Escalation Agent v6",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Exemples :\n"
            "  python agent6.py --comments commentaires_20260423.xlsx\n"
            "  python agent6.py --comments commentaires.xlsx --ticket 2601Z92833\n"
            "  python agent6.py --comments commentaires.xlsx "
            "--interventions interventions.xlsx\n"
            "  python agent6.py --install\n"
        ),
    )
    ap.add_argument("--comments",      help="Fichier commentaires_*.xlsx")
    ap.add_argument("--interventions", help="Fichier interventions.xlsx (optionnel)")
    ap.add_argument("--ticket",        help="Filtrer sur un ticket (sous-chaîne du nom de feuille)")
    ap.add_argument("--headless",      action="store_true", help="Navigateur invisible")
    ap.add_argument("--auto-submit",   action="store_true",
                    help="Soumission automatique (déconseillé en prod)")
    ap.add_argument("--debug",         action="store_true", help="Logs DEBUG détaillés")
    ap.add_argument("--install",       action="store_true", help="Crée les fichiers de test")
    args = ap.parse_args()

    if args.install:
        create_test_files()
        return

    if not args.comments:
        ap.error("--comments est requis (ou --install pour créer des fichiers de test)")

    if args.debug:
        logger.setLevel(logging.DEBUG)

    if not Path(args.comments).exists():
        logger.error(f"Fichier non trouvé : {args.comments}")
        sys.exit(1)

    try:
        agent = MSURVEYAgent(headless=args.headless, slow_mo=800)
        agent.run(
            comments_path=args.comments,
            interventions_path=args.interventions,
            sheet_filter=args.ticket,
            auto_submit=args.auto_submit,
        )
    except KeyboardInterrupt:
        logger.info("Interrompu par l'utilisateur")
        sys.exit(0)
    except Exception as e:
        logger.error(f"Erreur fatale : {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
