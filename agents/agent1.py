"""
MSURVEY TSO Escalation Agent - Version Professionnelle
=====================================================
Agent intelligent d'escalade TSO qui analyse les tickets Océane et remplit automatiquement
le formulaire MSURVEY selon les règles métier détaillées.

Architecture:
1. Analyse sémantique des tickets (Excel scraper)
2. Décision d'escalade basée sur règles métier
3. Remplissage automatisé du formulaire MSURVEY
4. Logs détaillés et vérifications

Dépendances:
    pip install playwright pandas openpyxl python-dotenv
    playwright install chromium
"""
import io
import argparse
import logging
import re
import sys
import time
from dataclasses import dataclass, field
from datetime import datetime, timedelta
from pathlib import Path
from typing import Optional, Dict, List, Tuple, Any
import pandas as pd
from playwright.sync_api import sync_playwright, Page, expect
from enum import Enum
console_stream = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
console_handler = logging.StreamHandler(console_stream)

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
MSURVEY_URL = "MSURVEY_URL"

# Configuration du logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[logging.FileHandler('msurvey_agent.log')],
)
logger = logging.getLogger("MSURVEY_Agent")

# ---------------------------------------------------------------------------
# Modèles de données
# ---------------------------------------------------------------------------
class MotifEscalade(Enum):
    """Enumération des motifs d'escalade"""
    ACTIVATION_OI = 1
    INFO_OI = 2
    ACTIVATION_EDS = 3
    ROBOT_RDV = 4
    RETOUR_AT = 5
    ESCALADE_TP = 6
    ESCALADE_PILTSO = 8
    ESCALADE_OI = 9
    ESCALADE_CA_BL = 10
    CLOTURE_CLIENT_RETABLI = 11

class EDSActif(Enum):
    """Enumération des EDS actifs"""
    SNOSU8 = "SNOSU8"
    PRITP1 = "PRITP1"
    EDS_CABL = "EDS CABL"
    CA = "CA"
    MFTTSO = "MFTTSO"
    AUTRE = "Autre"

@dataclass
class TicketAnalysis:
    """Résultat complet de l'analyse d'un ticket Océane"""
    # Identification
    ticket_ref: str = ""
    sheet_name: str = ""
    
    # Métadonnées principales
    eds_actif: EDSActif = EDSActif.SNOSU8
    ticket_supporte: str = ""
    ref_tiers: str = ""
    
    # Dates et délais
    oi_activation_date: Optional[datetime] = None
    oi_activation_days: int = 0
    derniere_action_date: Optional[datetime] = None
    derniere_action_days: int = 0
    derniere_action_auteur: str = ""
    derniere_action_texte: str = ""
    
    # Retours OI
    dernier_goeland_date: Optional[datetime] = None
    dernier_goeland_texte: str = ""
    dernier_goeland_days: int = 0
    
    # DPR
    dpr_date: Optional[datetime] = None
    dpr_depassee_days: int = 0
    
    # Commentaires sortants
    dernier_commentaire_sortant_date: Optional[datetime] = None
    dernier_commentaire_sortant_texte: str = ""
    commentaire_sortant_attente_days: int = 0
    is_commentaire_sortant_solicitation: bool = False
    
    # Flags métier
    is_derco: bool = False
    is_sfr_xp_fibre: bool = False
    has_sav3: bool = False
    is_client_retabli: bool = False
    client_retabli_days: int = 0
    is_ko_ipsite: bool = False
    ko_ipsite_days: int = 0
    is_commentaire_charte_en_attente: bool = False
    commentaire_charte_attente_days: int = 0
    
    # Décision
    necessite_escalade: bool = False
    motif_escalade: MotifEscalade = MotifEscalade.ESCALADE_PILTSO
    sous_motif: str = ""
    message_escalade: str = ""
    justification: str = ""
    
    # Statistiques
    nombre_commentaires: int = 0
    nombre_interventions: int = 0
    
    def __str__(self) -> str:
        return (f"Ticket {self.ticket_ref} - EDS: {self.eds_actif.value} - "
                f"OI: {self.oi_activation_days}j - Dernière action: {self.derniere_action_days}j - "
                f"Escalade: {'OUI' if self.necessite_escalade else 'NON'}")

# Configuration du logging avancé
class ColoredFormatter(logging.Formatter):
    """Formatter avec couleurs pour la console"""
    COLORS = {
        'DEBUG': '\033[36m',    # Cyan
        'INFO': '\033[32m',     # Vert
        'WARNING': '\033[33m',  # Jaune
        'ERROR': '\033[31m',    # Rouge
        'CRITICAL': '\033[41m', # Rouge fond
    }
    RESET = '\033[0m'
    
    def format(self, record):
        log_message = super().format(record)
        if record.levelname in self.COLORS:
            return f"{self.COLORS[record.levelname]}{log_message}{self.RESET}"
        return log_message

# Configuration des loggers
logger = logging.getLogger("MSURVEY_Agent")
logger.setLevel(logging.INFO)

# Handler console avec couleurs (UTF-8 pour les emojis sous Windows)
console_handler = logging.StreamHandler(console_stream)
console_handler.setLevel(logging.INFO)
console_formatter = ColoredFormatter('%(asctime)s - %(name)s - %(levelname)s - %(message)s')
console_handler.setFormatter(console_formatter)

# Handler fichier
file_handler = logging.FileHandler('msurvey_agent.log', encoding='utf-8')
file_handler.setLevel(logging.DEBUG)
file_formatter = logging.Formatter('%(asctime)s - %(name)s - %(levelname)s - %(message)s')
file_handler.setFormatter(file_formatter)

logger.addHandler(console_handler)
logger.addHandler(file_handler)
logger.propagate = False

# ---------------------------------------------------------------------------
# Analyseur de tickets Excel
# ---------------------------------------------------------------------------
class TicketExcelAnalyzer:
    """Analyse les fichiers Excel générés par scraper.py"""
    
    def __init__(self):
        self.consultants_pattern = re.compile(
            r'(One-Pilot|Sav Amaris-Nat|Amaris-Nat-\d{3}|[A-Za-zéèêëàâäôöûüç\s]+ [A-Za-zéèêëàâäôöûüç\s]+)',
            re.IGNORECASE
        )
        
    def parse_excel_ticket(self, sheet_name: str, df_comments: pd.DataFrame, 
                          df_interventions: pd.DataFrame = None) -> TicketAnalysis:
        """Analyse un ticket à partir des DataFrames Excel"""
        analysis = TicketAnalysis(ticket_ref=sheet_name)
        
        # 1. Analyser les commentaires
        self._analyze_comments(df_comments, analysis)
        
        # 2. Analyser les interventions pour EDS actif
        if df_interventions is not None:
            self._analyze_interventions(df_interventions, analysis)
        
        # 3. Calculer les métriques temporelles
        self._calculate_metrics(analysis)
        
        # 4. Détecter les cas spéciaux
        self._detect_special_cases(df_comments, analysis)
        
        logger.info(f"Analyse terminée pour {analysis.ticket_ref}: "
                   f"EDS={analysis.eds_actif}, OI={analysis.oi_activation_days}j, "
                   f"DPR={analysis.dpr_date}, Dernière action={analysis.derniere_action_days}j")
        
        return analysis
    
    def _analyze_comments(self, df: pd.DataFrame, analysis: TicketAnalysis):
        """Analyse sémantique des commentaires"""
        if df.empty:
            return
        
        # Normaliser les colonnes
        df.columns = [str(col).strip().lower() for col in df.columns]
        
        # Chercher les colonnes pertinentes
        date_col = next((col for col in df.columns if 'date' in col), None)
        auteur_col = next((col for col in df.columns if 'auteur' in col), None)
        texte_col = next((col for col in df.columns if 'texte' in col or 'commentaire' in col), None)
        entite_col = next((col for col in df.columns if 'entité' in col or 'entite' in col), None)
        
        if not all([date_col, auteur_col, texte_col]):
            logger.warning(f"Colonnes manquantes dans le ticket {analysis.ticket_ref}")
            return
        
        # Trier par date (plus récent d'abord)
        df[date_col] = pd.to_datetime(df[date_col], dayfirst=True, errors='coerce')
        df = df.sort_values(date_col, ascending=False).reset_index(drop=True)
        
        # Analyser chaque commentaire
        for idx, row in df.iterrows():
            date_val = row[date_col]
            auteur = str(row[auteur_col] or '')
            texte = str(row[texte_col] or '')
            entite = str(row[entite_col] if entite_col in row else '')
            
            # 1. Détecter activation OI et référence tiers
            if not analysis.ref_tiers:
                ref_tiers_match = re.search(
                    r'Référence tiers\s*[:\-]\s*([A-Z0-9\-]{6,20})',
                    texte, re.IGNORECASE
                )
                if ref_tiers_match:
                    analysis.ref_tiers = ref_tiers_match.group(1)
                    analysis.oi_activation_date = date_val
            
            # 2. Détecter ticket supporté
            if not analysis.ticket_supporte:
                supporte_match = re.search(
                    r'rattachement support\s*\([^)]+\)\s*/\s*support[ée]\s*\((\w+)\)',
                    texte, re.IGNORECASE
                )
                if supporte_match:
                    analysis.ticket_supporte = supporte_match.group(1)
                    if not analysis.oi_activation_date:
                        analysis.oi_activation_date = date_val
            
            # 3. Détecter DPR
            if not analysis.dpr_date:
                dpr_patterns = [
                    r'DPR\s*(?:au|:)\s*(\d{1,2}/\d{1,2}/\d{2,4})',
                    r'Date prévisionnelle.*?(\d{1,2}/\d{1,2}/\d{2,4})',
                    r'prévisionnelle.*?(\d{1,2}/\d{1,2}/\d{2,4})',
                ]
                for pattern in dpr_patterns:
                    dpr_match = re.search(pattern, texte, re.IGNORECASE)
                    if dpr_match:
                        dpr_str = dpr_match.group(1)
                        analysis.dpr_date = pd.to_datetime(dpr_str, dayfirst=True)
                        break
            
            # 4. Détecter commentaire sortant OI
            if '#Commentaire-sortant-OI#' in texte:
                analysis.dernier_commentaire_sortant_date = date_val
                analysis.dernier_commentaire_sortant_texte = texte
            
            # 5. Détecter GOELAND (retour OI)
            if 'GOELAND' in auteur.upper() or 'RLCGOELAND' in auteur.upper():
                if not analysis.dernier_goeland_date or date_val > analysis.dernier_goeland_date:
                    analysis.dernier_goeland_date = date_val
                    analysis.dernier_goeland_texte = texte
            
            # 6. Détecter KO IPSITE
            if 'KO IPSITE' in texte.upper():
                analysis.is_ko_ipsite = True
                if not analysis.dernier_goeland_date or date_val > analysis.dernier_goeland_date:
                    analysis.dernier_goeland_date = date_val
                    analysis.dernier_goeland_texte = texte
            
            # 7. Détecter rétablissement client
            retabli_keywords = ['rétabli', 'rétablie', 'fibre ok', 'ligne ok', 
                               'client confirme', 'accès restauré']
            if any(keyword in texte.lower() for keyword in retabli_keywords):
                analysis.is_client_retabli = True
                if not analysis.derniere_action_date or date_val > analysis.derniere_action_date:
                    analysis.derniere_action_date = date_val
                    analysis.derniere_action_texte = texte
            
            # 8. Détecter DERCO
            if any(keyword in texte.lower() for keyword in ['derco', 'dérangement collectif', 'ticket père']):
                analysis.is_derco = True
            
            # 9. Détecter SFR/XP Fibre
            if any(keyword in texte.lower() for keyword in ['route occupée', 'sfr xp fibre', 'xp fibre sfr']):
                analysis.is_sfr_xp_fibre = True
            
            # 10. Détecter SAV3
            if any(keyword in texte.lower() for keyword in ['sav 3', 'niveau 3', 'sav3']):
                analysis.has_sav3 = True
        
        # Dernière action significative (non système)
        system_auteurs = ['goeland', 'agir', 'gpc', 'rlcgoeland', 'system', 'automatique']
        for idx, row in df.iterrows():
            auteur = str(row[auteur_col] or '').lower()
            texte = str(row[texte_col] or '').lower()
            
            if any(sys_auteur in auteur for sys_auteur in system_auteurs):
                continue
            
            # Ignorer les actions automatiques
            auto_keywords = ['clôture automatique', 'ticket closed', 'modification plage']
            if any(keyword in texte for keyword in auto_keywords):
                continue
            
            analysis.derniere_action_date = row[date_col]
            analysis.derniere_action_auteur = row[auteur_col]
            analysis.derniere_action_texte = row[texte_col]
            break
    
    def _analyze_interventions(self, df: pd.DataFrame, analysis: TicketAnalysis):
        """Détermine l'EDS actif à partir des interventions"""
        if df.empty:
            analysis.eds_actif = "SNOSU8"  # Valeur par défaut
            return
        
        # Chercher la dernière intervention active
        df.columns = [str(col).strip().lower() for col in df.columns]
        
        # Priorité des EDS selon règles métier
        eds_priority = ['SNOSU8', 'PRITP1', 'EDS CABL', 'CA', 'MFTTSO']
        
        # Chercher la colonne EDS/Entité
        eds_col = next((col for col in df.columns if 'eds' in col or 'entité' in col or 'entite' in col), None)
        
        if eds_col:
            # Prendre le dernier EDS non système
            for _, row in df.iterrows():
                eds_value = str(row[eds_col] or '').upper()
                for priority_eds in eds_priority:
                    if priority_eds in eds_value:
                        analysis.eds_actif = priority_eds
                        return
        
        # Fallback: chercher dans toutes les colonnes
        for _, row in df.iterrows():
            for col_value in row.values:
                if isinstance(col_value, str):
                    for priority_eds in eds_priority:
                        if priority_eds in col_value.upper():
                            analysis.eds_actif = priority_eds
                            return
        
        # Si rien trouvé, valeur par défaut
        analysis.eds_actif = "SNOSU8"
    
    def _calculate_metrics(self, analysis: TicketAnalysis):
        """Calcule les métriques temporelles"""
        now = datetime.now()
        
        # Jours depuis activation OI
        if analysis.oi_activation_date:
            analysis.oi_activation_days = (now - analysis.oi_activation_date).days
        
        # Jours depuis dernière action
        if analysis.derniere_action_date:
            analysis.derniere_action_days = (now - analysis.derniere_action_date).days
        
        # Jours depuis dernier GOELAND
        if analysis.dernier_goeland_date:
            analysis.dernier_goeland_days = (now - analysis.dernier_goeland_date).days
        
        # DPR dépassée
        if analysis.dpr_date and analysis.dpr_date < now:
            analysis.dpr_depassee_days = (now - analysis.dpr_date).days
        
        # Commentaire sortant en attente
        if analysis.dernier_commentaire_sortant_date:
            analysis.commentaire_sortant_attente_days = (now - analysis.dernier_commentaire_sortant_date).days
        
        # KO IPSITE days
        if analysis.is_ko_ipsite and analysis.dernier_goeland_date:
            analysis.ko_ipsite_days = (now - analysis.dernier_goeland_date).days
        
        # Client rétabli days
        if analysis.is_client_retabli and analysis.derniere_action_date:
            analysis.client_retabli_days = (now - analysis.derniere_action_date).days
    
    def _detect_special_cases(self, df: pd.DataFrame, analysis: TicketAnalysis):
        """Détecte les cas spéciaux selon les règles métier"""
        # Détecter commentaire charté en attente
        if analysis.eds_actif == "SNOSU8" and analysis.dernier_goeland_days >= 2:
            analysis.is_commentaire_charte_en_attente = True
            analysis.commentaire_charte_attente_days = analysis.dernier_goeland_days

# ---------------------------------------------------------------------------
# Moteur de décision TSO
# ---------------------------------------------------------------------------
class TSODecisionEngine:
    """Applique les règles métier TSO pour décider de l'escalade"""
    
    def __init__(self):
        self.motif_labels = {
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
        
        self.sous_motifs_8 = {
            "1": "Un commentaire charté n'a pas été pris en compte dans les 4h",
            "2": "Le ticket supporté n'a pas de référence tiers depuis plus de 2j",
            "3": "L'OI ou la BL OC n'as pas été activé par AGIR suite à la clôture TSO depuis + de 2j",
            "4": "Le ticket n'est pas partie en ROI suite au retour de l'OI supérieur à 48h",
            "5": "Je ne trouve pas mon cas de gestion",
            "6": "Ticket V3 en Echec",
        }
        
        self.messages = {
            1: "Bonjour, merci d'activer l'OI sur ce ticket. Cordialement",
            2: "Bonjour, merci de bien vouloir prendre en compte les informations transmises et de revenir vers nous. Cordialement",
            6: "Bonjour, PRITP1 est activé depuis plus de 3j sans action enregistrée. Merci de reprendre le traitement de ce ticket dans les meilleurs délais. Cordialement",
            8: "Bonjour, SNOSU8 est activé sans ref tiers ni commentaire de suivi depuis plus de 3j. Merci d'intervenir. Cordialement",
            9: "Bonjour, serait-il possible de nous fournir une DPR ou un état d'avancement ? Cordialement",
            11: "Bonjour, le client est rétabli depuis plus de 48h. Merci de procéder à la clôture du ticket. Cordialement",
        }
    
    def decide_escalade(self, analysis: TicketAnalysis) -> TicketAnalysis:
        """Applique l'arbre de décision TSO selon les règles métier"""
        
        # Vérifier les pré-requis généraux
        if not self._check_prerequisites(analysis):
            analysis.necessite_escalade = False
            analysis.justification = "Pré-requis non satisfaits"
            return analysis
        
        # Règle 1: DERCO → Pas d'escalade
        if analysis.is_derco:
            analysis.necessite_escalade = False
            analysis.justification = "Ticket père DERCO en cours - pas d'escalade individuelle"
            logger.info(f"{analysis.ticket_ref}: DERCO détecté - pas d'escalade")
            return analysis
        
        # Règle 2: SFR/XP Fibre → Pas d'escalade OI
        if analysis.is_sfr_xp_fibre:
            analysis.necessite_escalade = False
            analysis.justification = "Route occupée SFR/XP Fibre - hors périmètre escalade OI"
            logger.info(f"{analysis.ticket_ref}: SFR/XP Fibre détecté - pas d'escalade")
            return analysis
        
        # Règle 3: Client rétabli > 48h → Motif 11
        if analysis.is_client_retabli and analysis.client_retabli_days > 2:
            analysis.necessite_escalade = True
            analysis.motif_escalade = 11
            analysis.message_escalade = self.messages[11]
            analysis.justification = f"Client rétabli depuis {analysis.client_retabli_days} jours"
            logger.info(f"{analysis.ticket_ref}: Motif 11 - Client rétabli")
            return analysis
        
        # Règle 4: PRITP1 activé > 3j sans action → Motif 6
        if analysis.eds_actif == "PRITP1" and analysis.derniere_action_days >= 3:
            analysis.necessite_escalade = True
            analysis.motif_escalade = 6
            analysis.message_escalade = self.messages[6]
            analysis.justification = f"PRITP1 activé depuis {analysis.derniere_action_days}j sans action"
            logger.info(f"{analysis.ticket_ref}: Motif 6 - PRITP1 sans action")
            return analysis
        
        # Règle 5: SNOSU8 avec ticket supporté et ref tiers → Vérifier conditions OI
        if (analysis.eds_actif == "SNOSU8" and analysis.ticket_supporte 
            and analysis.ref_tiers and analysis.oi_activation_days > 0):
            
            # 5a: DPR dépassée > 3j → Motif 9
            if analysis.dpr_date and analysis.dpr_depassee_days > 3:
                analysis.necessite_escalade = True
                analysis.motif_escalade = 9
                analysis.message_escalade = self.messages[9]
                analysis.justification = f"DPR ({analysis.dpr_date.strftime('%d/%m/%Y')}) dépassée depuis {analysis.dpr_depassee_days}j"
                logger.info(f"{analysis.ticket_ref}: Motif 9 - DPR dépassée")
                return analysis
            
            # 5b: OI activé > 15j sans DPR → Motif 9
            if analysis.oi_activation_days > 15 and not analysis.dpr_date:
                analysis.necessite_escalade = True
                analysis.motif_escalade = 9
                analysis.message_escalade = self.messages[9]
                analysis.justification = f"OI activé depuis {analysis.oi_activation_days}j sans DPR"
                logger.info(f"{analysis.ticket_ref}: Motif 9 - OI >15j sans DPR")
                return analysis
            
            # 5c: Commentaire sortant > 5j sans réponse ET OI > 15j → Motif 9
            if (analysis.commentaire_sortant_attente_days > 5 
                and analysis.oi_activation_days > 15):
                analysis.necessite_escalade = True
                analysis.motif_escalade = 9
                analysis.message_escalade = self.messages[9]
                analysis.justification = f"Commentaire sortant en attente depuis {analysis.commentaire_sortant_attente_days}j"
                logger.info(f"{analysis.ticket_ref}: Motif 9 - Commentaire sortant en attente")
                return analysis
            
            # 5d: Proposition expertise sans réponse > 48h ET OI > 15j → Motif 9
            if (analysis.derniere_action_days >= 2 
                and analysis.oi_activation_days > 15
                and self._is_expertise_proposition(analysis.derniere_action_texte)):
                analysis.necessite_escalade = True
                analysis.motif_escalade = 9
                analysis.message_escalade = self.messages[9]
                analysis.justification = "Proposition expertise sans réponse > 48h"
                logger.info(f"{analysis.ticket_ref}: Motif 9 - Expertise sans réponse")
                return analysis
        
        # Règle 6: SNOSU8 sans ref tiers > 2j → Motif 8 sous-motif 2
        if (analysis.eds_actif == "SNOSU8" and analysis.ticket_supporte 
            and not analysis.ref_tiers and analysis.oi_activation_days > 2):
            analysis.necessite_escalade = True
            analysis.motif_escalade = 8
            analysis.sous_motif = "2"
            analysis.message_escalade = self.messages[8]
            analysis.justification = f"Pas de référence tiers depuis {analysis.oi_activation_days}j"
            logger.info(f"{analysis.ticket_ref}: Motif 8/2 - Pas de ref tiers")
            return analysis
        
        # Règle 7: SNOSU8 sans action > 3j → Motif 8 sous-motif 1
        if analysis.eds_actif == "SNOSU8" and analysis.derniere_action_days >= 3:
            analysis.necessite_escalade = True
            analysis.motif_escalade = 8
            analysis.sous_motif = "1"
            analysis.message_escalade = self.messages[8]
            analysis.justification = f"SNOSU8 sans action depuis {analysis.derniere_action_days}j"
            logger.info(f"{analysis.ticket_ref}: Motif 8/1 - SNOSU8 sans action")
            return analysis
        
        # Règle 8: KO IPSITE > 48h → Motif 8 sous-motif 2
        if analysis.is_ko_ipsite and analysis.ko_ipsite_days > 2:
            analysis.necessite_escalade = True
            analysis.motif_escalade = 8
            analysis.sous_motif = "2"
            analysis.message_escalade = "Bonjour, KO IPSITE détecté depuis plus de 48h sans action. Merci d'intervenir. Cordialement"
            analysis.justification = f"KO IPSITE depuis {analysis.ko_ipsite_days}j"
            logger.info(f"{analysis.ticket_ref}: Motif 8/2 - KO IPSITE")
            return analysis
        
        # Règle 9: OI non activé → Motif 1
        if not analysis.ticket_supporte or not analysis.ref_tiers:
            analysis.necessite_escalade = True
            analysis.motif_escalade = 1
            analysis.message_escalade = self.messages[1]
            analysis.justification = "OI non activé (pas de ticket supporté ou ref tiers)"
            logger.info(f"{analysis.ticket_ref}: Motif 1 - OI non activé")
            return analysis
        
        # Règle 10: Cas non identifié → Motif 8 sous-motif 5
        analysis.necessite_escalade = True
        analysis.motif_escalade = 8
        analysis.sous_motif = "5"
        analysis.message_escalade = "Bonjour, je ne trouve pas mon cas de gestion. Merci d'intervenir. Cordialement"
        analysis.justification = "Cas non identifié dans les règles métier"
        logger.warning(f"{analysis.ticket_ref}: Motif 8/5 - Cas non identifié")
        return analysis
    
    def _check_prerequisites(self, analysis: TicketAnalysis) -> bool:
        """Vérifie les pré-requis avant escalade"""
        # Vérifier que c'est un ticket TSO
        if not analysis.ticket_ref:
            return False
        
        # Vérifier que le ticket n'est pas en SAV3 (déjà escaladé)
        if analysis.has_sav3:
            logger.info(f"{analysis.ticket_ref}: SAV3 détecté - déjà escaladé")
            return False
        
        # Vérifier dernière action > 5j (pré-requis général)
        if analysis.derniere_action_days < 5:
            logger.info(f"{analysis.ticket_ref}: Dernière action trop récente ({analysis.derniere_action_days}j)")
            return False
        
        # Vérifier OI activé > 15j (pré-requis général)
        if analysis.oi_activation_days < 15:
            logger.info(f"{analysis.ticket_ref}: OI activé depuis moins de 15j ({analysis.oi_activation_days}j)")
            return False
        
        return True
    
    def _is_expertise_proposition(self, texte: str) -> bool:
        """Détecte si le texte contient une proposition d'expertise"""
        keywords = ['expertise', 'proposition de date', 'date proposée', 
                   'rendez-vous technique', 'intervention programmée']
        texte_lower = texte.lower()
        return any(keyword in texte_lower for keyword in keywords)
    
    def _is_solicitation_oi(self, texte: str) -> bool:
        """Détecte si le commentaire sortant est une sollicitation OI (pas une information)"""
        solicitation_keywords = [
            'serait-il possible', 'prière de nous', 'demande d\'expertise',
            'état d\'avancement', 'DPR fiable', 'retour pour cette signalisation',
            'avez vous fini', 'travaux terminés'
        ]
        
        information_keywords = [
            'information', 'transmettre', 'pour information', 'info',
            'noter que', 'prendre note'
        ]
        
        texte_lower = texte.lower()
        
        # Vérifier s'il contient des mots-clés de sollicitation
        has_solicitation = any(keyword in texte_lower for keyword in solicitation_keywords)
        
        # Vérifier s'il contient des mots-clés d'information
        has_information = any(keyword in texte_lower for keyword in information_keywords)
        
        # C'est une sollicitation si:
        # 1. Il contient des mots-clés de sollicitation ET
        # 2. Il ne contient pas de mots-clés d'information OU contient moins d'informations que de sollicitations
        return has_solicitation and not has_information

# ---------------------------------------------------------------------------
# Automatisation MSURVEY
# ---------------------------------------------------------------------------
class MSURVEYAutomation:
    """Automatise le remplissage du formulaire MSURVEY"""
    
    def __init__(self, headless: bool = False):
        self.headless = headless
        self.page = None
        self.browser = None
        self.context = None
        
    def setup(self):
        """Initialise Playwright"""
        playwright = sync_playwright().start()
        self.browser = playwright.chromium.launch(
            headless=self.headless,
            slow_mo=100,  # Ralentit pour visualisation
            args=['--window-size=1400,900']
        )
        self.context = self.browser.new_context(
            viewport={'width': 1400, 'height': 900}
        )
        self.page = self.context.new_page()
        logger.info("Playwright initialisé")
    
    def teardown(self):
        """Ferme proprement Playwright"""
        if self.browser:
            self.browser.close()
        logger.info("Playwright fermé")
    
    def navigate_to_form(self):
        """Navigue vers le formulaire MSURVEY"""
        logger.info(f"Navigation vers {MSURVEY_URL}")
        self.page.goto(MSURVEY_URL, wait_until='networkidle', timeout=30000)
        
        # Attendre le chargement
        self.page.wait_for_load_state('networkidle')
        time.sleep(2)
        
        # Prendre une capture pour debug
        self.page.screenshot(path='debug_initial.png')
        
        # Clic sur "Continuer" si présent
        self._click_continue_button()
        
        # Attendre le formulaire principal
        self.page.wait_for_selector('input, textarea, [type="radio"]', timeout=20000)
        logger.info("Formulaire MSURVEY chargé")
    
    def _click_continue_button(self):
        """Clique sur le bouton Continuer avec plusieurs stratégies"""
        selectors = [
            'button:has-text("Continuer")',
            'button:has-text("continuer")',
            'input[value*="Continuer"]',
            'input[value*="continuer"]',
            'a:has-text("Continuer")',
            'button >> text=/continuer/i'
        ]
        
        for selector in selectors:
            try:
                if self.page.locator(selector).count() > 0:
                    self.page.locator(selector).first.click()
                    logger.info(f"Bouton Continuer cliqué avec: {selector}")
                    time.sleep(2)
                    return True
            except:
                continue
        
        # Essayer avec JavaScript
        try:
            self.page.evaluate('''
                () => {
                    const buttons = document.querySelectorAll('button, input[type="submit"], a');
                    for (const btn of buttons) {
                        const text = btn.textContent || btn.value || '';
                        if (text.toLowerCase().includes('continuer')) {
                            btn.click();
                            return true;
                        }
                    }
                    return false;
                }
            ''')
            logger.info("Bouton Continuer cliqué via JavaScript")
            time.sleep(2)
            return True
        except:
            logger.warning("Bouton Continuer non trouvé - continuation directe")
            return False
    
    def fill_form(self, analysis: TicketAnalysis):
        """Remplit le formulaire MSURVEY avec les données analysées"""
        logger.info(f"Remplissage formulaire pour {analysis.ticket_ref}")
        
        # Étape 1: Référence du ticket support
        self._fill_ticket_reference(analysis.ticket_ref)
        time.sleep(0.5)
        
        # Étape 2: Date dernière action
        if analysis.derniere_action_date:
            self._fill_last_action_date(analysis.derniere_action_date)
        time.sleep(0.5)
        
        # Étape 3: OI activé?
        oi_active = bool(analysis.ticket_supporte and analysis.ref_tiers)
        self._select_oi_active(oi_active)
        time.sleep(0.5)
        
        # Étape 4: EDS actif
        self._select_eds_actif(analysis.eds_actif)
        time.sleep(0.5)
        
        # Étape 5: Motif d'escalade
        self._select_motif_escalade(analysis.motif_escalade)
        time.sleep(0.5)
        
        # Étape 6: Sous-motif (si motif 8)
        if analysis.motif_escalade == 8 and analysis.sous_motif:
            self._select_sous_motif(analysis.sous_motif)
        time.sleep(0.5)
        
        # Étape 7: Message d'escalade
        if analysis.message_escalade:
            self._fill_escalade_message(analysis.message_escalade)
        time.sleep(0.5)
        
        # Étape 8: Référence tiers (si escalade OI)
        if analysis.motif_escalade == 9 and analysis.ref_tiers:
            self._fill_ref_tiers(analysis.ref_tiers)
        time.sleep(0.5)
        
        # Prendre une capture finale
        self.page.screenshot(path=f'debug_final_{analysis.ticket_ref}.png')
        logger.info(f"Formulaire rempli pour {analysis.ticket_ref}")
    
        def _analyze_interventions(self, df: pd.DataFrame, analysis: TicketAnalysis):
            """Détermine l'EDS actif"""
        # Priorité des EDS
        eds_priority = [
            EDSActif.SNOSU8,
            EDSActif.PRITP1,
            EDSActif.EDS_CABL,
            EDSActif.CA,
            EDSActif.MFTTSO,
        ]
        
        # Chercher dans toutes les colonnes
        for _, row in df.iterrows():
            for cell in row.values:
                if isinstance(cell, str):
                    cell_upper = cell.upper()
                    for eds in eds_priority:
                        if eds.value in cell_upper:
                            analysis.eds_actif = eds
                            return
        
        # Valeur par défaut
        analysis.eds_actif = EDSActif.SNOSU8
    
    def _calculate_metrics(self, analysis: TicketAnalysis):
        """Calcule toutes les métriques temporelles"""
        now = datetime.now()
        
        # Calcul des délais
        metrics = [
            ('oi_activation_date', 'oi_activation_days'),
            ('derniere_action_date', 'derniere_action_days'),
            ('dernier_goeland_date', 'dernier_goeland_days'),
            ('dernier_commentaire_sortant_date', 'commentaire_sortant_attente_days'),
        ]
        
        for date_field, days_field in metrics:
            date_val = getattr(analysis, date_field)
            if date_val:
                days = (now - date_val).days
                setattr(analysis, days_field, max(0, days))
        
        # DPR dépassée
        if analysis.dpr_date and analysis.dpr_date < now:
            analysis.dpr_depassee_days = (now - analysis.dpr_date).days
        
        # KO IPSITE days
        if analysis.is_ko_ipsite and analysis.dernier_goeland_date:
            analysis.ko_ipsite_days = (now - analysis.dernier_goeland_date).days
        
        # Client rétabli days
        if analysis.is_client_retabli and analysis.derniere_action_date:
            analysis.client_retabli_days = (now - analysis.derniere_action_date).days
    
    def _detect_special_cases(self, analysis: TicketAnalysis):
        """Détecte les cas spéciaux selon règles métier"""
        # Commentaire charté en attente
        if (analysis.eds_actif == EDSActif.SNOSU8 and 
            analysis.dernier_goeland_days >= 2):
            analysis.is_commentaire_charte_en_attente = True
            analysis.commentaire_charte_attente_days = analysis.dernier_goeland_days

# ---------------------------------------------------------------------------
# Moteur de Décision TSO Optimisé
# ---------------------------------------------------------------------------
class TSODecisionEngine:
    """Moteur de décision basé sur les règles métier TSO"""
    
    # Messages d'escalade standardisés
    MESSAGES = {
        MotifEscalade.ACTIVATION_OI: "Bonjour, merci d'activer l'OI sur ce ticket. Cordialement",
        MotifEscalade.INFO_OI: "Bonjour, merci de bien vouloir prendre en compte les informations transmises et de revenir vers nous. Cordialement",
        MotifEscalade.ESCALADE_TP: "Bonjour, PRITP1 est activé depuis plus de 3j sans action enregistrée. Merci de reprendre le traitement de ce ticket dans les meilleurs délais. Cordialement",
        MotifEscalade.ESCALADE_PILTSO: "Bonjour, SNOSU8 est activé sans ref tiers ni commentaire de suivi depuis plus de 3j. Merci d'intervenir. Cordialement",
        MotifEscalade.ESCALADE_OI: "Bonjour, serait-il possible de nous fournir une DPR ou un état d'avancement ? Cordialement",
        MotifEscalade.CLOTURE_CLIENT_RETABLI: "Bonjour, le client est rétabli depuis plus de 48h. Merci de procéder à la clôture du ticket. Cordialement",
    }
    
    # Sous-motifs pour motif 8
    SOUS_MOTIFS_8 = {
        "1": "Un commentaire charté n'a pas été pris en compte dans les 4h",
        "2": "Le ticket supporté n'a pas de référence tiers depuis plus de 2j",
        "3": "L'OI ou la BL OC n'as pas été activé par AGIR suite à la clôture TSO depuis + de 2j",
        "4": "Le ticket n'est pas partie en ROI suite au retour de l'OI supérieur à 48h",
        "5": "Je ne trouve pas mon cas de gestion",
        "6": "Ticket V3 en Echec",
    }
    
    def __init__(self):
        self.decision_rules = self._build_decision_rules()
        self.stats = {
            'total_tickets': 0,
            'escalades': 0,
            'by_motif': {},
            'rejets': 0,
        }
    
    def _build_decision_rules(self) -> List[Tuple[str, callable, MotifEscalade]]:
        """Construit la liste des règles de décision"""
        return [
            ("DERCO", self._is_derco, None),
            ("SFR/XP Fibre", self._is_sfr_xp_fibre, None),
            ("Client rétabli > 48h", self._is_client_retabli_48h, MotifEscalade.CLOTURE_CLIENT_RETABLI),
            ("PRITP1 > 3j sans action", self._is_pritp1_inactive_3j, MotifEscalade.ESCALADE_TP),
            ("DPR dépassée > 3j", self._is_dpr_depassee_3j, MotifEscalade.ESCALADE_OI),
            ("OI > 15j sans DPR", self._is_oi_15j_sans_dpr, MotifEscalade.ESCALADE_OI),
            ("Commentaire sortant > 5j", self._is_commentaire_sortant_5j, MotifEscalade.ESCALADE_OI),
            ("Proposition expertise > 48h", self._is_expertise_48h, MotifEscalade.ESCALADE_OI),
            ("SNOSU8 sans ref tiers > 2j", self._is_snosu8_sans_ref_tiers_2j, MotifEscalade.ESCALADE_PILTSO),
            ("SNOSU8 sans action > 3j", self._is_snosu8_inactive_3j, MotifEscalade.ESCALADE_PILTSO),
            ("KO IPSITE > 48h", self._is_ko_ipsite_48h, MotifEscalade.ESCALADE_PILTSO),
            ("OI non activé", self._is_oi_non_active, MotifEscalade.ACTIVATION_OI),
        ]
    
    def decide(self, analysis: TicketAnalysis) -> TicketAnalysis:
        """Applique l'arbre de décision TSO"""
        self.stats['total_tickets'] += 1
        
        # Vérifier les pré-requis
        if not self._check_prerequisites(analysis):
            analysis.necessite_escalade = False
            analysis.justification = "Pré-requis non satisfaits"
            self.stats['rejets'] += 1
            return analysis
        
        # Appliquer les règles dans l'ordre
        for rule_name, rule_check, motif in self.decision_rules:
            if rule_check(analysis):
                if motif is None:  # Règle de rejet
                    analysis.necessite_escalade = False
                    analysis.justification = f"Règle appliquée: {rule_name}"
                    self.stats['rejets'] += 1
                    logger.info(f"📋 {analysis.ticket_ref}: {rule_name}")
                    return analysis
                else:
                    analysis.necessite_escalade = True
                    analysis.motif_escalade = motif
                    analysis.message_escalade = self.MESSAGES.get(motif, "")
                    
                    # Gérer les sous-motifs pour motif 8
                    if motif == MotifEscalade.ESCALADE_PILTSO:
                        analysis.sous_motif = self._determine_sous_motif_8(analysis)
                    
                    analysis.justification = f"Règle appliquée: {rule_name}"
                    self.stats['escalades'] += 1
                    self.stats['by_motif'][motif.value] = self.stats['by_motif'].get(motif.value, 0) + 1
                    
                    logger.info(f"🚨 {analysis.ticket_ref}: {rule_name} → Motif {motif.value}")
                    return analysis
        
        # Cas par défaut
        analysis.necessite_escalade = True
        analysis.motif_escalade = MotifEscalade.ESCALADE_PILTSO
        analysis.sous_motif = "5"
        analysis.message_escalade = "Bonjour, je ne trouve pas mon cas de gestion. Merci d'intervenir. Cordialement"
        analysis.justification = "Cas non identifié dans les règles métier"
        self.stats['escalades'] += 1
        self.stats['by_motif'][8] = self.stats['by_motif'].get(8, 0) + 1
        
        logger.warning(f"⚠️ {analysis.ticket_ref}: Cas non identifié → Motif 8/5")
        return analysis
    
    def _check_prerequisites(self, analysis: TicketAnalysis) -> bool:
        """Vérifie les pré-requis généraux"""
        # Ticket doit exister
        if not analysis.ticket_ref:
            return False
        
        # Pas déjà en SAV3
        if analysis.has_sav3:
            logger.debug(f"{analysis.ticket_ref}: Déjà en SAV3")
            return False
        
        # Dernière action > 5j
        if analysis.derniere_action_days < 5:
            logger.debug(f"{analysis.ticket_ref}: Dernière action trop récente ({analysis.derniere_action_days}j)")
            return False
        
        # OI activé > 15j (si activé)
        if analysis.oi_activation_date and analysis.oi_activation_days < 15:
            logger.debug(f"{analysis.ticket_ref}: OI activé depuis moins de 15j ({analysis.oi_activation_days}j)")
            return False
        
        return True
    
    # Règles de décision
    def _is_derco(self, analysis: TicketAnalysis) -> bool:
        return analysis.is_derco
    
    def _is_sfr_xp_fibre(self, analysis: TicketAnalysis) -> bool:
        return analysis.is_sfr_xp_fibre
    
    def _is_client_retabli_48h(self, analysis: TicketAnalysis) -> bool:
        return analysis.is_client_retabli and analysis.client_retabli_days > 2
    
    def _is_pritp1_inactive_3j(self, analysis: TicketAnalysis) -> bool:
        return (analysis.eds_actif == EDSActif.PRITP1 and 
                analysis.derniere_action_days >= 3)
    
    def _is_dpr_depassee_3j(self, analysis: TicketAnalysis) -> bool:
        return analysis.dpr_depassee_days > 3
    
    def _is_oi_15j_sans_dpr(self, analysis: TicketAnalysis) -> bool:
        return (analysis.oi_activation_days > 15 and 
                not analysis.dpr_date)
    
    def _is_commentaire_sortant_5j(self, analysis: TicketAnalysis) -> bool:
        return (analysis.commentaire_sortant_attente_days > 5 and 
                analysis.oi_activation_days > 15 and
                analysis.is_commentaire_sortant_solicitation)
    
    def _is_expertise_48h(self, analysis: TicketAnalysis) -> bool:
        return (analysis.derniere_action_days >= 2 and 
                analysis.oi_activation_days > 15 and
                'expertise' in analysis.derniere_action_texte.lower())
    
    def _is_snosu8_sans_ref_tiers_2j(self, analysis: TicketAnalysis) -> bool:
        return (analysis.eds_actif == EDSActif.SNOSU8 and 
                analysis.ticket_supporte and 
                not analysis.ref_tiers and 
                analysis.oi_activation_days > 2)
    
    def _is_snosu8_inactive_3j(self, analysis: TicketAnalysis) -> bool:
        return (analysis.eds_actif == EDSActif.SNOSU8 and 
                analysis.derniere_action_days >= 3)
    
    def _is_ko_ipsite_48h(self, analysis: TicketAnalysis) -> bool:
        return analysis.is_ko_ipsite and analysis.ko_ipsite_days > 2
    
    def _is_oi_non_active(self, analysis: TicketAnalysis) -> bool:
        return not (analysis.ticket_supporte and analysis.ref_tiers)
    
    def _determine_sous_motif_8(self, analysis: TicketAnalysis) -> str:
        """Détermine le sous-motif pour le motif 8"""
        if analysis.is_ko_ipsite and analysis.ko_ipsite_days > 2:
            return "2"
        elif not analysis.ref_tiers and analysis.oi_activation_days > 2:
            return "2"
        elif analysis.derniere_action_days >= 3:
            return "1"
        elif analysis.is_commentaire_charte_en_attente:
            return "1"
        else:
            return "5"
    
    def print_stats(self):
        """Affiche les statistiques de décision"""
        print("\n" + "="*60)
        print("📊 STATISTIQUES DE DÉCISION TSO")
        print("="*60)
        print(f"Total tickets analysés: {self.stats['total_tickets']}")
        print(f"Escalades nécessaires: {self.stats['escalades']}")
        print(f"Tickets rejetés: {self.stats['rejets']}")
        
        if self.stats['by_motif']:
            print("\nRépartition par motif:")
            for motif, count in sorted(self.stats['by_motif'].items()):
                print(f"  Motif {motif}: {count} ticket(s)")
        print("="*60)

# ---------------------------------------------------------------------------
# Automatisation MSURVEY Robuste
# ---------------------------------------------------------------------------
class MSURVEYAutomation:
    """Automatisation professionnelle du formulaire MSURVEY"""
    
    # Sélecteurs du formulaire MSURVEY
    SELECTORS = {
        'ticket_ref': [
            'input[placeholder*="référence"]',
            'input[placeholder*="ticket"]',
            'input[name*="reference"]',
            'input[type="text"]:first-of-type',
        ],
        'last_action_date': [
            'input[placeholder*="date"]',
            'input[placeholder*="jj/mm"]',
            'input[type="date"]',
        ],
        'oi_active': [
            'input[name*="oi"][type="radio"]',
            'input[value*="OUI"][type="radio"]',
            'input[value*="NON"][type="radio"]',
        ],
        'eds_actif': [
            'input[name*="eds"][type="radio"]',
            'input[value*="SNOSU8"][type="radio"]',
            'input[value*="PRITP1"][type="radio"]',
            'input[value*="CA"][type="radio"]',
        ],
        'motif': [
            'input[name*="motif"][type="radio"]',
            'input[value*="1)"][type="radio"]',
            'input[value*="2)"][type="radio"]',
        ],
        'sous_motif': [
            'input[name*="sous"][type="radio"]',
            'input[value*="1)"][type="radio"]',
            'input[value*="2)"][type="radio"]',
        ],
        'message': [
            'textarea[placeholder*="message"]',
            'textarea[placeholder*="commentaire"]',
            'textarea',
        ],
        'ref_tiers': [
            'input[placeholder*="tiers"]',
            'input[name*="tiers"]',
        ],
        'submit': [
            'button[type="submit"]',
            'input[type="submit"]',
            'button:has-text("Suivant")',
            'button:has-text("Valider")',
        ],
    }
    
    def __init__(self, headless: bool = False, slow_mo: int = 100):
        self.headless = headless
        self.slow_mo = slow_mo
        self.playwright = None
        self.browser = None
        self.context = None
        self.page = None

    def setup(self):
        """Initialise l'environnement Playwright"""
        logger.info("🔄 Initialisation de Playwright...")
        self.playwright = sync_playwright().start()

        self.browser = self.playwright.chromium.launch(
            headless=self.headless,
            slow_mo=self.slow_mo,
            args=[
                '--window-size=1400,900',
                '--disable-blink-features=AutomationControlled',
                '--disable-dev-shm-usage',
            ]
        )

        self.context = self.browser.new_context(
            viewport={'width': 1400, 'height': 900},
            user_agent='Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36'
        )

        self.page = self.context.new_page()
        logger.info("✅ Playwright initialisé")

    def teardown(self):
        """Ferme proprement l'environnement Playwright"""
        logger.info("🔄 Fermeture de Playwright...")
        if self.browser:
            self.browser.close()
        if self.playwright:
            self.playwright.stop()
        logger.info("✅ Playwright fermé")
    
    def navigate_to_form(self):
        """Navigue vers le formulaire MSURVEY"""
        logger.info(f"🌐 Navigation vers {MSURVEY_URL}")
        
        try:
            self.page.goto(MSURVEY_URL, wait_until='networkidle', timeout=30000)
            time.sleep(2)
            
            # Prendre une capture d'écran initiale
            self.page.screenshot(path='debug_initial.png')
            logger.info("📸 Capture initiale sauvegardée")
            
            # Clic sur le bouton "Continuer"
            self._click_continue_button()
            
            # Attendre le formulaire principal
            self.page.wait_for_selector('input, textarea, [type="radio"]', timeout=20000)
            logger.info("✅ Formulaire MSURVEY chargé")
            
        except PlaywrightTimeoutError:
            logger.error("⏱️ Timeout lors du chargement du formulaire")
            raise
        except Exception as e:
            logger.error(f"❌ Erreur de navigation: {e}")
            raise
    
    def _click_continue_button(self):
        """Clique sur le bouton Continuer avec stratégies multiples"""
        strategies = [
            # Stratégie 1: Par texte
            lambda: self.page.get_by_text("Continuer", exact=False).first.click(),
            lambda: self.page.get_by_text("continuer", exact=False).first.click(),
            
            # Stratégie 2: Par rôle
            lambda: self.page.get_by_role("button", name=re.compile("continuer", re.IGNORECASE)).first.click(),
            
            # Stratégie 3: Par sélector CSS
            lambda: self.page.locator('button:has-text("Continuer")').first.click(),
            lambda: self.page.locator('input[value*="Continuer"]').first.click(),
            
            # Stratégie 4: JavaScript
            lambda: self.page.evaluate('''
                () => {
                    const buttons = document.querySelectorAll('button, input[type="submit"], a');
                    for (const btn of buttons) {
                        const text = (btn.textContent || btn.value || '').toLowerCase();
                        if (text.includes('continuer')) {
                            btn.click();
                            return true;
                        }
                    }
                    return false;
                }
            ''')
        ]
        
        for i, strategy in enumerate(strategies):
            try:
                strategy()
                logger.info(f"✅ Bouton Continuer cliqué (stratégie {i+1})")
                time.sleep(1)
                return True
            except Exception as e:
                logger.debug(f"❌ Stratégie {i+1} échouée: {e}")
                continue
        
        logger.warning("⚠️ Bouton Continuer non trouvé - continuation directe")
        return False
    
    def fill_form(self, analysis: TicketAnalysis):
        """Remplit le formulaire MSURVEY avec les données analysées"""
        logger.info(f"📝 Remplissage formulaire pour {analysis.ticket_ref}")
        
        try:
            # Étape 1: Référence du ticket support
            self._fill_field('ticket_ref', analysis.ticket_ref)
            time.sleep(0.3)
            
            # Étape 2: Date dernière action
            if analysis.derniere_action_date:
                date_str = analysis.derniere_action_date.strftime('%d/%m/%Y')
                self._fill_field('last_action_date', date_str)
            time.sleep(0.3)
            
            # Étape 3: OI activé?
            oi_active = bool(analysis.ticket_supporte and analysis.ref_tiers)
            self._select_radio('oi_active', "OUI" if oi_active else "NON")
            time.sleep(0.3)
            
            # Étape 4: EDS actif
            eds_mapping = {
                EDSActif.SNOSU8: "SNOSU8",
                EDSActif.PRITP1: "PRITP1",
                EDSActif.EDS_CABL: "EDS CABL",
                EDSActif.CA: "CA , autre",
                EDSActif.MFTTSO: "MFTTSO",
                EDSActif.AUTRE: "CA , autre",
            }
            eds_label = eds_mapping.get(analysis.eds_actif, "CA , autre")
            self._select_radio('eds_actif', eds_label)
            time.sleep(0.3)
            
            # Étape 5: Motif d'escalade
            self._select_motif(analysis.motif_escalade.value)
            time.sleep(0.3)
            
            # Étape 6: Sous-motif (si motif 8)
            if analysis.motif_escalade == MotifEscalade.ESCALADE_PILTSO and analysis.sous_motif:
                self._select_sous_motif(analysis.sous_motif)
            time.sleep(0.3)
            
            # Étape 7: Message d'escalade
            if analysis.message_escalade:
                self._fill_field('message', analysis.message_escalade)
            time.sleep(0.3)
            
            # Étape 8: Référence tiers (si escalade OI)
            if analysis.motif_escalade == MotifEscalade.ESCALADE_OI and analysis.ref_tiers:
                self._fill_field('ref_tiers', analysis.ref_tiers)
            time.sleep(0.3)
            
            # Capture finale
            self.page.screenshot(path=f'debug_final_{analysis.ticket_ref}.png')
            logger.info(f"✅ Formulaire rempli pour {analysis.ticket_ref}")
            
        except Exception as e:
            logger.error(f"❌ Erreur lors du remplissage: {e}")
            raise
    
    def _fill_field(self, field_type: str, value: str):
        """Remplit un champ de formulaire"""
        selectors = self.SELECTORS.get(field_type, [])
        
        for selector in selectors:
            try:
                locator = self.page.locator(selector).first
                if locator.is_visible():
                    locator.click()
                    locator.fill('')
                    locator.type(value, delay=50)
                    logger.debug(f"✏️  Champ '{field_type}' rempli: {value[:50]}...")
                    return True
            except Exception:
                continue
        
        # Fallback: chercher tous les champs vides
        try:
            inputs = self.page.locator('input[type="text"], textarea').all()
            for inp in inputs:
                if inp.is_visible() and inp.input_value() == '':
                    inp.click()
                    inp.type(value, delay=50)
                    logger.debug(f"✏️  Champ trouvé par fallback: {value[:50]}...")
                    return True
        except Exception:
            pass
        
        logger.warning(f"⚠️  Champ '{field_type}' non trouvé")
        return False
    
    def _select_radio(self, field_type: str, value: str):
        """Sélectionne un bouton radio"""
        # Essayer par valeur
        try:
            selector = f'input[type="radio"][value*="{value}"]'
            self.page.locator(selector).first.click()
            logger.debug(f"✅ Radio '{field_type}' sélectionné: {value}")
            return True
        except Exception:
            pass
        
        # Essayer par texte
        try:
            self.page.get_by_text(value, exact=False).first.click()
            logger.debug(f"✅ Radio sélectionné par texte: {value}")
            return True
        except Exception:
            pass
        
        logger.warning(f"⚠️  Radio '{field_type}' non trouvé pour: {value}")
        return False
    
    def _select_motif(self, motif_number: int):
        """Sélectionne un motif d'escalade"""
        strategies = [
            # Par numéro
            lambda: self.page.get_by_text(f"{motif_number})", exact=False).first.click(),
            # Par texte du motif
            lambda: self._select_radio('motif', str(motif_number)),
        ]
        
        for strategy in strategies:
            try:
                strategy()
                logger.info(f"✅ Motif {motif_number} sélectionné")
                return True
            except Exception:
                continue
        
        logger.warning(f"⚠️  Motif {motif_number} non trouvé")
        return False
    
    def _select_sous_motif(self, sous_motif: str):
        """Sélectionne un sous-motif"""
        try:
            # Par numéro
            self.page.get_by_text(f"{sous_motif})", exact=False).first.click()
            logger.info(f"✅ Sous-motif {sous_motif} sélectionné")
            return True
        except Exception:
            logger.warning(f"⚠️  Sous-motif {sous_motif} non trouvé")
            return False
    
    def submit_form(self):
        """Soumet le formulaire"""
        try:
            # Chercher le bouton de soumission
            submit_selectors = self.SELECTORS['submit']
            
            for selector in submit_selectors:
                try:
                    btn = self.page.locator(selector).first
                    if btn.is_visible():
                        btn.click()
                        logger.info("✅ Formulaire soumis")
                        time.sleep(2)
                        return True
                except Exception:
                    continue
            
            # Fallback: chercher par texte
            for text in ["Suivant", "Valider", "Envoyer", "Submit"]:
                try:
                    self.page.get_by_text(text, exact=False).first.click()
                    logger.info(f"✅ Formulaire soumis avec texte: {text}")
                    time.sleep(2)
                    return True
                except Exception:
                    continue
            
            logger.warning("⚠️  Bouton de soumission non trouvé")
            return False
            
        except Exception as e:
            logger.error(f"❌ Erreur lors de la soumission: {e}")
            return False

# ---------------------------------------------------------------------------
# Gestionnaire de Fichiers Excel
# ---------------------------------------------------------------------------
class ExcelFileManager:
    """Gère le chargement et l'analyse des fichiers Excel"""
    
    def __init__(self, comments_path: str, interventions_path: str = None):
        self.comments_path = Path(comments_path)
        self.interventions_path = Path(interventions_path) if interventions_path else None
        self.analyzer = TicketExcelAnalyzer()
        
        if not self.comments_path.exists():
            raise FileNotFoundError(f"Fichier non trouvé: {comments_path}")
    
    def load_all_tickets(self) -> List[TicketAnalysis]:
        """Charge et analyse tous les tickets"""
        logger.info(f"📂 Chargement du fichier: {self.comments_path}")
        
        try:
            # Charger le fichier Excel
            xl_file = pd.ExcelFile(self.comments_path)
            tickets = []
            
            # Charger les interventions si disponible
            interventions_df = None
            if self.interventions_path and self.interventions_path.exists():
                interventions_xl = pd.ExcelFile(self.interventions_path)
                interventions_df = interventions_xl.parse()
            
            # Analyser chaque feuille
            for sheet_name in xl_file.sheet_names:
                logger.info(f"  📄 Analyse de la feuille: {sheet_name}")
                
                try:
                    # Charger les commentaires
                    df_comments = xl_file.parse(sheet_name)
                    
                    # Analyser le ticket
                    analysis = self.analyzer.parse_excel_ticket(
                        sheet_name,
                        df_comments,
                        interventions_df,
                    )
                    
                    tickets.append(analysis)
                    
                except Exception as e:
                    logger.error(f"❌ Erreur lors de l'analyse de {sheet_name}: {e}")
                    continue
            
            logger.info(f"✅ {len(tickets)} ticket(s) analysé(s)")
            return tickets
            
        except Exception as e:
            logger.error(f"❌ Erreur lors du chargement du fichier: {e}")
            raise

# ---------------------------------------------------------------------------
# Agent Principal MSURVEY
# ---------------------------------------------------------------------------
class MSURVEYAgent:
    """Agent principal d'escalade MSURVEY"""
    
    def __init__(self, headless: bool = False):
        self.headless = headless
        self.decision_engine = TSODecisionEngine()
        self.automation = MSURVEYAutomation(headless=headless)
        self.file_manager = None
        
    def run(self, comments_path: str, interventions_path: str = None, 
            sheet_filter: str = None, auto_submit: bool = False):
        """Exécute l'agent complet"""
        
        print("\n" + "="*70)
        print("🚀 MSURVEY TSO ESCALATION AGENT - VERSION PROFESSIONNELLE")
        print("="*70)
        
        try:
            # 1. Chargement des fichiers
            self.file_manager = ExcelFileManager(comments_path, interventions_path)
            all_tickets = self.file_manager.load_all_tickets()
            
            # Filtrer par feuille si spécifié
            if sheet_filter:
                all_tickets = [t for t in all_tickets 
                             if sheet_filter.lower() in t.sheet_name.lower()]
                logger.info(f"🔍 Filtre appliqué: {len(all_tickets)} ticket(s) retenu(s)")
            
            if not all_tickets:
                logger.error("❌ Aucun ticket à traiter")
                return
            
            # 2. Prise de décision
            tickets_to_escalate = []
            for ticket in all_tickets:
                analyzed_ticket = self.decision_engine.decide(ticket)
                if analyzed_ticket.necessite_escalade:
                    tickets_to_escalate.append(analyzed_ticket)
            
            # 3. Affichage du résumé
            self._print_summary(all_tickets, tickets_to_escalate)
            
            if not tickets_to_escalate:
                logger.info("✅ Aucune escalade nécessaire")
                return
            
            # 4. Confirmation utilisateur
            if not self._confirm_escalation(tickets_to_escalate):
                logger.info("⏹️  Opération annulée par l'utilisateur")
                return
            
            # 5. Initialisation de l'automation
            self.automation.setup()
            
            # 6. Traitement des tickets
            for i, ticket in enumerate(tickets_to_escalate, 1):
                logger.info(f"\n📋 Traitement {i}/{len(tickets_to_escalate)}: {ticket.ticket_ref}")
                
                try:
                    # Navigation vers le formulaire
                    if i == 1:
                        self.automation.navigate_to_form()
                    
                    # Remplissage du formulaire
                    self.automation.fill_form(ticket)
                    
                    # Soumission (si auto_submit activé)
                    if auto_submit:
                        self.automation.submit_form()
                    
                    # Pause entre les tickets
                    if i < len(tickets_to_escalate):
                        logger.info(f"⏳ Pause de 3 secondes avant le prochain ticket...")
                        time.sleep(3)
                    
                except Exception as e:
                    logger.error(f"❌ Erreur lors du traitement de {ticket.ticket_ref}: {e}")
                    continue
            
            # 7. Finalisation
            logger.info("\n" + "="*70)
            logger.info(f"✅ Traitement terminé: {len(tickets_to_escalate)} ticket(s) escaladé(s)")
            
            if not auto_submit:
                logger.info("📝 Soumission manuelle requise - vérifiez les données puis cliquez 'Suivant'")
            
            # Pause pour vérification
            if not self.headless:
                logger.info("⏰ Fermeture dans 30 secondes (Ctrl+C pour annuler)...")
                time.sleep(30)
            
        except Exception as e:
            logger.error(f"❌ Erreur fatale: {e}")
            raise
        
        finally:
            # 8. Nettoyage
            self.automation.teardown()
            self.decision_engine.print_stats()
    
    def _print_summary(self, all_tickets: List[TicketAnalysis], 
                      tickets_to_escalate: List[TicketAnalysis]):
        """Affiche un résumé des décisions"""
        print("\n" + "="*70)
        print("📊 RÉSUMÉ DES DÉCISIONS TSO")
        print("="*70)
        print(f"Total tickets analysés: {len(all_tickets)}")
        print(f"Escalades nécessaires: {len(tickets_to_escalate)}")
        print(f"Tickets non escaladés: {len(all_tickets) - len(tickets_to_escalate)}")
        
        if tickets_to_escalate:
            print("\n🎯 Tickets à escalader:")
            for ticket in tickets_to_escalate:
                                print(f"  • {ticket.ticket_ref:<20} → Motif {ticket.motif_escalade.value:<2} {ticket.motif_escalade.name}")
        
        print("="*70)
    
    def _confirm_escalation(self, tickets: List[TicketAnalysis]) -> bool:
        """Demande confirmation à l'utilisateur"""
        if self.headless:
            return True
        
        print("\n" + "="*70)
        print("⚠️  CONFIRMATION REQUISE")
        print("="*70)
        print(f"Nombre de tickets à escalader: {len(tickets)}")
        print("\nDétail des escalades:")
        for ticket in tickets:
            print(f"\n  Ticket: {ticket.ticket_ref}")
            print(f"  Motif: {ticket.motif_escalade.value} - {ticket.motif_escalade.name}")
            print(f"  Message: {ticket.message_escalade[:80]}...")
            print(f"  Justification: {ticket.justification}")
        
        print("\n" + "="*70)
        response = input("\nVoulez-vous procéder à l'escalade ? (OUI/non): ").strip().lower()
        
        return response in ['oui', 'o', 'yes', 'y', '']

# ---------------------------------------------------------------------------
# Fonction principale et CLI
# ---------------------------------------------------------------------------
def main():
    """Fonction principale avec interface en ligne de commande"""
    parser = argparse.ArgumentParser(
        description="Agent d'escalade MSURVEY TSO - Version Professionnelle",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Exemples d'utilisation:
  %(prog)s --comments tickets.xlsx
  %(prog)s --comments tickets.xlsx --interventions interventions.xlsx --headless
  %(prog)s --comments tickets.xlsx --sheet "INC-2024" --auto-submit
  
Fichiers requis:
  --comments: Fichier Excel contenant les commentaires des tickets (généré par scraper.py)
  --interventions: Fichier Excel contenant les interventions (optionnel)
        """
    )
    
    parser.add_argument(
        '--comments', 
        required=True,
        help='Chemin vers le fichier Excel des commentaires'
    )
    
    parser.add_argument(
        '--interventions',
        help='Chemin vers le fichier Excel des interventions (optionnel)'
    )
    
    parser.add_argument(
        '--headless',
        action='store_true',
        help='Exécuter le navigateur en mode headless (sans interface)'
    )
    
    parser.add_argument(
        '--sheet',
        help='Filtrer sur une feuille spécifique (sous-chaîne du nom)'
    )
    
    parser.add_argument(
        '--auto-submit',
        action='store_true',
        help='Soumettre automatiquement les formulaires (déconseillé pour les tests)'
    )
    
    parser.add_argument(
        '--debug',
        action='store_true',
        help='Activer le mode debug (logs détaillés)'
    )
    
    args = parser.parse_args()
    
    # Configuration du logging
    if args.debug:
        logger.setLevel(logging.DEBUG)
        logger.info("🔧 Mode debug activé")
    
    # Vérification des fichiers
    if not Path(args.comments).exists():
        logger.error(f"❌ Fichier non trouvé: {args.comments}")
        sys.exit(1)
    
    if args.interventions and not Path(args.interventions).exists():
        logger.warning(f"⚠️  Fichier interventions non trouvé: {args.interventions}")
    
    # Création et exécution de l'agent
    try:
        agent = MSURVEYAgent(headless=args.headless)
        agent.run(
            comments_path=args.comments,
            interventions_path=args.interventions,
            sheet_filter=args.sheet,
            auto_submit=args.auto_submit
        )
        
    except KeyboardInterrupt:
        logger.info("\n⏹️  Opération interrompue par l'utilisateur")
        sys.exit(0)
    
    except Exception as e:
        logger.error(f"❌ Erreur fatale: {e}")
        sys.exit(1)

# ---------------------------------------------------------------------------
# Script d'installation et de test
# ---------------------------------------------------------------------------
def install_dependencies():
    """Installe les dépendances nécessaires"""
    import subprocess
    import sys
    
    print("🔧 Installation des dépendances...")
    
    dependencies = [
        'playwright',
        'pandas',
        'openpyxl',
        'python-dotenv'
    ]
    
    for dep in dependencies:
        print(f"  Installing {dep}...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", dep])
    
    print("🔧 Installation de Playwright Chromium...")
    subprocess.check_call([sys.executable, "-m", "playwright", "install", "chromium"])
    
    print("✅ Dépendances installées avec succès!")

def create_test_files():
    """Crée des fichiers de test pour validation"""
    import pandas as pd
    from datetime import datetime, timedelta
    
    print("📝 Création des fichiers de test...")
    
    # Données de test pour motif 9 (DPR dépassée)
    test_data_motif9 = {
        'Date': [(datetime.now() - timedelta(days=10)).strftime('%d/%m/%Y %H:%M:%S'),
                 (datetime.now() - timedelta(days=8)).strftime('%d/%m/%Y %H:%M:%S')],
        'Auteur': ['AGIR', 'GOELAND'],
        'Entité': ['(SNOSU8)', '(SNOSU8)'],
        'Texte': [
            'rattachement support (INC-2024-TEST) / supporté (2401X00001)',
            'Référence tiers : F509714702 - DPR au 01/05/2024'
        ],
        'Opération': ['Commentaires', 'Commentaires']
    }
    
    # Données de test pour motif 6 (PRITP1 inactif)
    test_data_motif6 = {
        'Date': [(datetime.now() - timedelta(days=5)).strftime('%d/%m/%Y %H:%M:%S')],
        'Auteur': ['Disu-Appuis-A-Chaud arn'],
        'Entité': ['TELEPERFORMANCE TUNISIE - MUTATION(PRITP1)'],
        'Texte': ['DRC : 99388 minutes. Délai : 24/04/2024 11:30'],
        'Opération': ['Commentaires']
    }
    
    # Créer les fichiers Excel
    with pd.ExcelWriter('test_comments.xlsx') as writer:
        pd.DataFrame(test_data_motif9).to_excel(
            writer, 
            sheet_name='INC-2024-TEST-MOTIF9', 
            index=False
        )
        pd.DataFrame(test_data_motif6).to_excel(
            writer, 
            sheet_name='INC-2024-TEST-MOTIF6', 
            index=False
        )
    
    # Créer fichier interventions
    interventions_data = {
        'Date': [datetime.now().strftime('%d/%m/%Y %H:%M:%S')],
        'EDS': ['SNOSU8'],
        'État': ['Acquittée'],
        'Technicien': ['Technicien TSO']
    }
    
    pd.DataFrame(interventions_data).to_excel(
        'test_interventions.xlsx', 
        index=False
    )
    
    print("✅ Fichiers de test créés:")
    print("   - test_comments.xlsx")
    print("   - test_interventions.xlsx")
    print("\nPour tester l'agent:")
    print("  python msurvey_agent.py --comments test_comments.xlsx --interventions test_interventions.xlsx")

# ---------------------------------------------------------------------------
# Point d'entrée
# ---------------------------------------------------------------------------
if __name__ == "__main__":
    # Afficher le logo ASCII
    print(r"""
     __  __ ____  _   _ _   _ ______   _____ 
    |  \/  / ___|| | | | | | |  _ \ \ / / _ \
    | |\/| \___ \| | | | | | ___/| |_) \ V / | | |
    | |  | |___) | |_| | |_| |  _ < | || |_| |
    |_|  |_|____/ \___/ \|_| \_\|_| \___/ 
    
    TSO ESCALATION AGENT - VERSION PROFESSIONNELLE
    ==============================================
    """)
    
    # Vérifier si c'est une commande d'installation
    if len(sys.argv) > 1 and sys.argv[1] == '--install':
        install_dependencies()
        create_test_files()
        sys.exit(0)
    
    # Sinon, exécuter l'agent normalement
    main()