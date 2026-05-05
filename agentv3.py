"""
MSURVEY TSO Agent — v6
=======================
Navigation Océane : copie exacte du scraper (Selenium + Edge + iframes + ID exacts)
Extraction données : depuis le JSON produit par scraper.py (oceane_data_*.json)
                     OU directement depuis Océane si pas de JSON disponible
Remplissage MSURVEY : Selenium (même navigateur, pas besoin de Playwright)
Vision LLaVA : uniquement en fallback si données manquantes

Pourquoi ça marche :
  Le scraper utilise Selenium + Edge + iframes + input#IDTTIC + btnsx.
  C'est exactement ce qu'Océane attend. On copie cette approche à l'identique.

Usage :
    # Avec le JSON du scraper (recommandé, le plus rapide) :
    python agent.py --json resultats/oceane_data_*.json

    # Sans JSON (navigation directe Océane) :
    python agent.py --csv MSURVEY.csv

    # Un seul ticket :
    python agent.py --json resultats/oceane_data_*.json --ticket 2508X47452

Installation :
    pip install selenium pandas requests openpyxl
    # Télécharger msedgedriver.exe depuis https://developer.microsoft.com/en-us/microsoft-edge/tools/webdriver/
    # Le placer dans le même dossier que ce fichier
    # Optionnel pour Vision : ollama pull llava
"""

from __future__ import annotations

import argparse
import base64
import json
import logging
import os
import re
import sys
import tempfile
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Optional

import pandas as pd
import requests

from selenium import webdriver
from selenium.common.exceptions import (
    NoSuchElementException,
    StaleElementReferenceException,
    TimeoutException,
    WebDriverException,
)
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.edge.options import Options
from selenium.webdriver.edge.service import Service
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

# =============================================================================
# CONFIGURATION — copie exacte du scraper
# =============================================================================

MSI_URL     = "https://msi.sso.francetelecom.fr/monsi/index.html#/applications"
OCEANE_HOME = "https://calipso-oceane.sso.infra.ftgroup/binOceane/Home/StartPage"
MSURVEY_URL = "https://msurvey.orange.com/Escalade_PILTSO?k=85546b9d060621c5"
OLLAMA_URL  = "http://localhost:11434/api/generate"
OLLAMA_MODEL = "llava"

TIMEOUT      = 15    # secondes WebDriverWait
RETRY_MAX    = 3
RETRY_DELAY  = 3
TYPE_DELAY   = 0.04  # secondes entre chaque frappe

# =============================================================================
# LOGGING
# =============================================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("msurvey_v6")

# =============================================================================
# MODÈLE DE DONNÉES
# =============================================================================

@dataclass
class TicketData:
    numero_ticket:        str                = ""
    ref_tiers:            str                = ""
    ticket_supporte:      str                = ""
    eds_actif:            str                = ""
    oi_activation_date:   Optional[datetime] = None
    oi_activation_days:   int                = 0
    last_action_date:     Optional[datetime] = None
    last_action_days:     int                = 0
    last_goeland_date:    Optional[datetime] = None
    last_goeland_days:    int                = 0
    last_goeland_text:    str                = ""
    dpr:                  Optional[str]      = None
    dpr_date:             Optional[datetime] = None
    dpr_depasse_days:     int                = 0
    cs_sortant_date:      Optional[datetime] = None
    cs_sortant_days:      int                = 0
    is_derco:             bool               = False
    is_sfr_xp_fibre:      bool               = False
    has_sav3:             bool               = False
    ticket_supporte_clos: bool               = False
    motif:                int                = 0
    motif_label:          str                = ""
    sub_motif:            str                = ""
    message:              str                = ""
    skip_reason:          str                = ""

# =============================================================================
# MOTIFS MSURVEY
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

def pause(sec: float = 0.5):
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
    if val is None:
        return ""
    s = str(val).strip()
    return "" if s.lower() in ("null", "none", "n/a", "—", "-") else s

# =============================================================================
# DRIVER SELENIUM — copie exacte du scraper
# =============================================================================

def create_driver() -> webdriver.Edge:
    """
    Crée le driver Edge exactement comme dans le scraper.
    Même profil temporaire, mêmes optimisations.
    """
    options = Options()
    temp_profile = os.path.join(tempfile.gettempdir(), "edge_oceane_profile")
    os.makedirs(temp_profile, exist_ok=True)
    options.add_argument(f"--user-data-dir={temp_profile}")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1920,1080")

    prefs = {
        "profile.managed_default_content_settings.images": 2,
        "profile.default_content_setting_values.notifications": 2,
        "profile.managed_default_content_settings.media_stream": 2,
        "profile.managed_default_content_settings.stylesheets": 1,
    }
    options.add_experimental_option("prefs", prefs)
    options.add_experimental_option("excludeSwitches", ["enable-logging"])
    options.add_argument("--disable-extensions")
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--log-level=3")

    # msedgedriver.exe dans le même dossier que ce script
    driver_path = Path(__file__).parent / "msedgedriver.exe"
    service = Service(str(driver_path))
    driver = webdriver.Edge(service=service, options=options)
    driver.implicitly_wait(2)
    return driver

# =============================================================================
# NAVIGATION OCÉANE — copie exacte du scraper
# =============================================================================

def login_manual(driver: webdriver.Edge):
    """
    Connexion manuelle — identique au scraper.
    L'opérateur se connecte à MSI puis Océane une seule fois.
    """
    driver.get(MSI_URL)
    print("\n" + "=" * 60)
    print("  1. CONNECTEZ-VOUS AU PORTAIL MSI")
    print("  2. CLIQUEZ SUR 'OCEANE'")
    print("  3. ATTENDEZ LA PAGE D'ACCUEIL OCÉANE")
    print("  4. Revenez ici et appuyez ENTRÉE")
    print("=" * 60)
    input("\n>>> Appuyez ENTRÉE quand Océane est ouverte... ")
    pause(1.0)

    # Basculer vers la fenêtre Océane si plusieurs onglets
    if len(driver.window_handles) > 1:
        driver.switch_to.window(driver.window_handles[-1])
        log.info("  Basculé vers : %s", driver.title)
    log.info("  URL : %s", driver.current_url)

def go_to_oceane_accueil(driver: webdriver.Edge) -> bool:
    """
    Cherche et bascule vers la fenêtre de la page d'accueil Océane.
    Copie exacte du scraper.
    """
    for handle in driver.window_handles:
        driver.switch_to.window(handle)
        if "Page d'accueil" in driver.title or "accueil" in driver.title.lower():
            return True
    # Fallback : dernière fenêtre
    driver.switch_to.window(driver.window_handles[-1])
    return False

def enter_oceane_iframe(driver: webdriver.Edge) -> bool:
    """
    Entre dans l'iframe OCEANE de la page d'accueil.
    Copie exacte du scraper — WebDriverWait sur l'iframe nommée "OCEANE".
    """
    driver.switch_to.default_content()
    try:
        WebDriverWait(driver, 5).until(
            EC.frame_to_be_available_and_switch_to_it("OCEANE")
        )
        return True
    except Exception:
        try:
            iframes = driver.find_elements(By.TAG_NAME, "iframe")
            if len(iframes) >= 2:
                driver.switch_to.frame(iframes[1])
                return True
            elif len(iframes) == 1:
                driver.switch_to.frame(iframes[0])
                return True
        except Exception:
            pass
    return False

def enter_ticket_iframe(driver: webdriver.Edge) -> bool:
    """
    Entre dans l'iframe du contenu du ticket.
    Copie exacte du scraper.
    """
    driver.switch_to.default_content()
    try:
        WebDriverWait(driver, 5).until(
            lambda d: len(d.find_elements(By.TAG_NAME, "iframe")) >= 1
        )
        iframes = driver.find_elements(By.TAG_NAME, "iframe")
        if len(iframes) >= 2:
            driver.switch_to.frame(iframes[1])
            return True
        elif len(iframes) == 1:
            driver.switch_to.frame(iframes[0])
            return True
    except Exception:
        pass
    return False

def click_tab_smart(driver: webdriver.Edge, tab_name: str, expected_marker: str) -> bool:
    """
    Clique sur un onglet et attend que le contenu attendu apparaisse.
    Copie exacte du scraper.
    """
    try:
        tab = driver.find_element(By.XPATH, f"//a[contains(text(), '{tab_name}')]")
        tab.click()
        WebDriverWait(driver, 8).until(
            lambda d: expected_marker in d.find_element(By.TAG_NAME, "body").text
        )
        return True
    except Exception:
        return False

def scroll_and_get_all_text(driver: webdriver.Edge) -> str:
    """
    Scroll JavaScript pur et rapide — copie exacte du scraper.
    """
    try:
        prev_height = -1
        for _ in range(40):
            new_height = driver.execute_script(
                "window.scrollTo(0, document.body.scrollHeight);"
                "return document.body.scrollHeight;"
            )
            if new_height == prev_height:
                break
            prev_height = new_height
            pause(0.2)
        return driver.find_element(By.TAG_NAME, "body").text
    except Exception:
        return ""

def close_ticket_windows(driver: webdriver.Edge):
    """
    Ferme les fenêtres de ticket et revient à l'accueil Océane.
    Copie exacte du scraper.
    """
    try:
        while len(driver.window_handles) > 2:
            driver.switch_to.window(driver.window_handles[-1])
            title = driver.title
            if "Page d'accueil" not in title and "msi" not in title.lower():
                driver.close()
            else:
                break
        go_to_oceane_accueil(driver)
    except Exception:
        try:
            driver.switch_to.window(driver.window_handles[-1])
        except Exception:
            pass

def navigate_to_ticket(driver: webdriver.Edge, ticket_num: str) -> bool:
    """
    Navigue vers un ticket Océane.
    Utilise EXACTEMENT la même méthode que le scraper :
      - input#IDTTIC pour le champ de recherche
      - input#btnsx pour le bouton
      - Attente intelligente sur nb de fenêtres
      - Bascule vers la fenêtre du ticket
      - Entre dans l'iframe ticket
    """
    log.info("  Navigation → ticket %s", ticket_num)

    # 1. Revenir à l'accueil
    driver.switch_to.default_content()
    go_to_oceane_accueil(driver)

    # 2. Entrer dans l'iframe OCEANE (page d'accueil)
    if not enter_oceane_iframe(driver):
        log.error("  ✗ Impossible d'entrer dans l'iframe OCEANE")
        return False

    # 3. Saisir le numéro de ticket dans input#IDTTIC (ID exact du scraper)
    try:
        search_input = driver.find_element(By.ID, "IDTTIC")
        search_input.clear()
        search_input.send_keys(ticket_num)
        log.info("  ✏  Numéro saisi dans #IDTTIC")
    except NoSuchElementException:
        # Fallback si l'ID change
        log.warning("  #IDTTIC non trouvé, tentative fallback...")
        for selector in [
            (By.NAME, "IDTTIC"),
            (By.NAME, "quickSearch"),
            (By.CSS_SELECTOR, "input[size='15']"),
            (By.CSS_SELECTOR, "input[type='text']"),
        ]:
            try:
                field = driver.find_element(*selector)
                field.clear()
                field.send_keys(ticket_num)
                log.info("  ✏  Numéro saisi via fallback : %s", selector)
                break
            except Exception:
                continue
        else:
            log.error("  ✗ Champ de recherche introuvable")
            return False

    # 4. Cliquer sur btnsx (ID exact du scraper)
    nb_windows_avant = len(driver.window_handles)
    try:
        btn = driver.find_element(By.ID, "btnsx")
        btn.click()
        log.info("  ✔  Bouton #btnsx cliqué")
    except NoSuchElementException:
        # Fallback
        for selector in [
            (By.CSS_SELECTOR, "input[value='Rechercher']"),
            (By.CSS_SELECTOR, "input[type='submit']"),
            (By.CSS_SELECTOR, "button[type='submit']"),
        ]:
            try:
                driver.find_element(*selector).click()
                break
            except Exception:
                continue
        else:
            # Dernier recours : Entrée clavier
            search_input.send_keys(Keys.RETURN)

    # 5. Attendre qu'une nouvelle fenêtre apparaisse (copie exacte scraper)
    try:
        WebDriverWait(driver, 12).until(
            lambda d: len(d.window_handles) > nb_windows_avant
        )
    except TimeoutException:
        log.error("  ✗ Fenêtre ticket non ouverte (timeout 12s)")
        return False

    # 6. Basculer vers la fenêtre du ticket
    ticket_found = False
    for handle in driver.window_handles:
        driver.switch_to.window(handle)
        if ticket_num in driver.title:
            ticket_found = True
            log.info("  ✔  Fenêtre ticket trouvée : %s", driver.title)
            break
    if not ticket_found:
        driver.switch_to.window(driver.window_handles[-1])
        log.info("  ℹ  Basculement vers dernière fenêtre : %s", driver.title)

    # 7. Entrer dans l'iframe du ticket
    if not enter_ticket_iframe(driver):
        log.error("  ✗ Impossible d'entrer dans l'iframe ticket")
        close_ticket_windows(driver)
        return False

    log.info("  ✔  Ticket %s chargé", ticket_num)
    return True

# =============================================================================
# PARSING — copie exacte du scraper
# =============================================================================

def parse_commentaires(text: str) -> list[dict]:
    """Parse les commentaires depuis le texte brut Océane — copie exacte du scraper."""
    commentaires = []

    start = text.find("Commentaire N°")
    if start == -1:
        start = text.find("Commentaires\n")
    if start == -1:
        return commentaires

    comment_text = text[start:]
    for end_marker in [
        "Légende\n",
        "modifier\najouter commentaire",
        "modifier \najouter commentaire",
    ]:
        end_pos = comment_text.find(end_marker)
        if end_pos > 0:
            comment_text = comment_text[:end_pos]

    parts = re.split(r'\n(\d{1,3})\s+(\d{2}/\d{2}/\d{4}\s+\d{2}:\d{2}:\d{2})\s+', comment_text)

    i = 1
    while i + 2 <= len(parts):
        numero  = parts[i].strip()
        date    = parts[i + 1].strip()
        contenu = parts[i + 2].strip() if i + 2 < len(parts) else ""
        lines   = contenu.split("\n")

        type_com = ""
        type_op  = ""
        if lines:
            first = lines[0].strip()
            for tc in ["Interne", "Client", "Système"]:
                if tc in first:
                    type_com = tc
                    first = first.replace(tc, "", 1).strip()
                    break
            for to in [
                "Commentaires", "Contact client sortant", "Acquitter Affectation",
                "Affecter", "Fin Affectation", "Modification commentaire",
                "A Ventiler", "GPC",
            ]:
                if to in first:
                    type_op = to
                    break

        auteur = lines[1].strip() if len(lines) >= 2 else ""

        entite      = ""
        texte_start = 2
        if len(lines) >= 3:
            ligne3 = lines[2].strip()
            mots_entite = [
                "(", "UCI", "Assistance", "Supervision", "PILOTAGE",
                "EXPERTISE", "One-Pilot", "SRBL", "SUP", "SNOSU",
                "MFTTSO", "Systèmes", "GPC", "GOELAND", "AGIR",
                "Robots", "SCOT", "ATH-TP", "SAUI", "WEBHELP",
                "Disu-", "Bat-", "V360", "AT HOME", "externe",
                "TELEPERFORMANCE", "Catop",
            ]
            if any(mot in ligne3 for mot in mots_entite):
                entite      = ligne3
                texte_start = 3

        texte = "\n".join(lines[texte_start:]).strip()

        commentaires.append({
            "numero":           numero,
            "date":             date,
            "type_commentaire": type_com,
            "type_operation":   type_op,
            "auteur":           auteur,
            "entite":           entite,
            "texte":            texte,
        })
        i += 3

    return commentaires

def parse_interventions(text: str) -> dict:
    """Parse l'onglet interventions — copie exacte du scraper."""
    interventions_eds = []

    lines   = text.split("\n")
    capture = False
    for line in lines:
        line = line.strip()
        if "Type intervention" in line:
            capture = True
            continue
        if capture and ("exporter" in line.lower() or "Interventions GPC" in line
                        or "Transferts fournisseurs" in line):
            break
        if capture and line and "Affichage de" not in line and "Aucun résultat" not in line:
            interventions_eds.append(line)

    return {"eds": interventions_eds}

# =============================================================================
# EXTRACTION DONNÉES DEPUIS OCÉANE (même logique que le scraper)
# =============================================================================

AUTEURS_AUTO = {
    "agir", "gpc", "bat-ak oceane-ak", "sysext",
    "goeland", "rlcgoeland", "systèmes externe",
}
TEXTES_AUTO = [
    "clôture automatique", "ticket closed", "drc :",
    "di 2", "modification de la plage", "passage de l'intervention",
]

def extract_from_commentaires(commentaires: list[dict], ticket_num: str) -> TicketData:
    """
    Extrait les données métier depuis la liste de commentaires parsée.
    Logique sémantique pure — identique au parser du scraper.
    """
    t = TicketData(numero_ticket=ticket_num)

    # Trier du plus récent au plus ancien
    def sort_key(c):
        return parse_date(c.get("date")) or datetime.min
    commentaires = sorted(commentaires, key=sort_key, reverse=True)

    # ── 1. Ref tiers ─────────────────────────────────────────────────────
    REF_TIERS_PAT = re.compile(
        r'[Rr][eé]f[eé]rence tiers\s*[:\s]+([A-Z0-9][A-Z0-9\-]{3,})', re.IGNORECASE
    )
    for c in commentaires:
        m = REF_TIERS_PAT.search(c["texte"])
        if m:
            candidate = m.group(1).rstrip("]").strip()
            if candidate.lower() not in ("aucune", "non", ""):
                t.ref_tiers = candidate
                # Date d'activation OI = ce commentaire
                if not t.oi_activation_date:
                    t.oi_activation_date = parse_date(c["date"])
                    t.oi_activation_days = days_since(t.oi_activation_date)
                break

    # ── 2. Ticket supporté ───────────────────────────────────────────────
    RATT_PAT = re.compile(
        r'rattachement\s+support[^\)]*\([^)]+\)\s*/\s*support[ée]\s*\((\w+)\)',
        re.IGNORECASE,
    )
    for c in commentaires:
        m = RATT_PAT.search(c["texte"])
        if m:
            t.ticket_supporte = m.group(1)
            if not t.oi_activation_date:
                t.oi_activation_date = parse_date(c["date"])
                t.oi_activation_days = days_since(t.oi_activation_date)
            break

    # ── 3. Activation OI (texte GPC) ─────────────────────────────────────
    if not t.oi_activation_date:
        for c in commentaires:
            if "Activation de l'EDS: SNOSU8" in c["texte"] or \
               ("Fin de prise en compte" in c["texte"] and "SNOSU8" in c["texte"]):
                t.oi_activation_date = parse_date(c["date"])
                t.oi_activation_days = days_since(t.oi_activation_date)
                break

    # ── 4. EDS actif ─────────────────────────────────────────────────────
    EDS_CONNUS   = ["SNOSU8", "PRITP1", "EDS CABL", "WLKEIC", "MFTTSO", "CDNTSO"]
    EDS_SYSTEMES = {"AGIR", "GPC", "SYSEXT", "GOELAND", "RLCGOELAND"}
    for c in commentaires:
        auteur = c.get("auteur", "").upper()
        entite = c.get("entite", "")
        if any(s in auteur for s in EDS_SYSTEMES):
            continue
        m = re.search(r'\(([A-Z0-9]{4,8})\)', entite)
        if m and m.group(1) not in EDS_SYSTEMES:
            t.eds_actif = m.group(1)
            break
        for known in EDS_CONNUS:
            if known in entite:
                t.eds_actif = known
                break
        if t.eds_actif:
            break

    # ── 5. EDS actif depuis interventions_eds si dispo ───────────────────
    # (sera complété par extract_from_interventions_eds si besoin)

    # ── 6. Dernier commentaire GOELAND ───────────────────────────────────
    for c in commentaires:
        if "goeland" in c.get("auteur", "").lower():
            t.last_goeland_date = parse_date(c["date"])
            t.last_goeland_days = days_since(t.last_goeland_date)
            t.last_goeland_text = c["texte"][:200]
            break

    # ── 7. Dernière action significative ─────────────────────────────────
    for c in commentaires:
        auteur_low = c.get("auteur", "").lower()
        texte_low  = c.get("texte",  "").lower()
        if any(a in auteur_low for a in AUTEURS_AUTO):
            continue
        if any(s in texte_low for s in TEXTES_AUTO):
            continue
        t.last_action_date = parse_date(c["date"])
        t.last_action_days = days_since(t.last_action_date)
        break

    if not t.last_action_date and t.last_goeland_date:
        t.last_action_date = t.last_goeland_date
        t.last_action_days = t.last_goeland_days

    # ── 8. DPR ───────────────────────────────────────────────────────────
    DPR_PATTERNS = [
        r'[Nn]ouvelle\s+DPR\s*:\s*(\d{1,2}/\d{1,2}(?:/\d{2,4})?)',
        r'DPR\s*(?:au|:)\s*(\d{1,2}/\d{1,2}(?:/\d{2,4})?)',
        r'[Pp]r[eé]visoire[^\d]*(\d{1,2}/\d{1,2}/\d{2,4})',
        r'[Pp]r[eé]visionnelle[^\d]*(\d{1,2}/\d{1,2}/\d{2,4})',
        r'[Dd]ate[^\d]*r[eé]tablissement[^\d]*(\d{1,2}/\d{1,2}/\d{2,4})',
        r'DPR\s*:\s*(\d{2}/\d{2}(?:/\d{2,4})?)',
    ]
    for c in commentaires:
        for pat in DPR_PATTERNS:
            mm = re.search(pat, c["texte"])
            if mm:
                dpr_raw = mm.group(1)
                if re.match(r'^\d{1,2}/\d{1,2}$', dpr_raw):
                    dpr_raw += f"/{datetime.now().year}"
                t.dpr      = dpr_raw
                t.dpr_date = parse_date(dpr_raw)
                if t.dpr_date and t.dpr_date < datetime.now():
                    t.dpr_depasse_days = days_since(t.dpr_date)
                break
        if t.dpr:
            break

    # ── 9. Commentaire sortant ───────────────────────────────────────────
    for c in commentaires:
        if "#Commentaire-sortant-OI#" in c["texte"] or \
           "commentaire-sortant-oi" in c["texte"].lower():
            t.cs_sortant_date = parse_date(c["date"])
            t.cs_sortant_days = days_since(t.cs_sortant_date)
            break

    # ── 10. Flags ────────────────────────────────────────────────────────
    all_text = " ".join(c["texte"].lower() for c in commentaires)
    t.is_derco = bool(re.search(
        r'derco|d[eé]rangement collectif|ticket\s+p[eè]re', all_text
    ))
    t.is_sfr_xp_fibre = bool(re.search(
        r'route\s+occup[eé]|sfr.*xp\s+fibre|xp\s+fibre.*sfr', all_text
    ))
    t.has_sav3 = bool(re.search(r'sav\s*3|niveau\s*3', all_text))
    t.ticket_supporte_clos = bool(re.search(
        r'clôture du ticket support[eé]|ticket support[eé]\s+clôtur', all_text
    ))

    log.info(
        "  [%s] EDS=%-8s supporte=%-12s tiers=%-14s "
        "OI=%3dj last=%3dj DPR=%-12s goeland=%3dj derco=%s",
        t.numero_ticket, t.eds_actif or "?",
        t.ticket_supporte or "—", t.ref_tiers or "—",
        t.oi_activation_days, t.last_action_days,
        t.dpr or "—", t.last_goeland_days, t.is_derco,
    )
    return t

def extract_eds_from_interventions(interventions_eds: list[str]) -> str:
    """Extrait l'EDS actif depuis le champ interventions_eds du JSON."""
    EDS_SYSTEMES = {"GOELAND", "RLCGOELAND", "GPC", "SYSEXT", "AGIR"}
    EDS_CONNUS   = ["SNOSU8", "PRITP1", "EDS CABL", "WLKEIC", "MFTTSO", "CDNTSO"]

    target = None
    for i, line in enumerate(interventions_eds):
        if "EDS actif niveau 1" in line:
            target = i
            break
    if target is not None and target + 1 < len(interventions_eds):
        line = interventions_eds[target + 1]
        m = re.search(r'\(([A-Z0-9]{4,8})\)', line)
        if m and m.group(1) not in EDS_SYSTEMES:
            return m.group(1)
        for known in EDS_CONNUS:
            if known in line:
                return known
    # Fallback : parcourir toutes les lignes
    for line in interventions_eds:
        for known in EDS_CONNUS:
            if known in line:
                return known
    return ""

# =============================================================================
# CHARGEMENT DES DONNÉES
# =============================================================================

def load_from_json(json_path: str, ticket_filter: Optional[str] = None) -> list[TicketData]:
    """
    Charge les données depuis le JSON du scraper.
    C'est la source la plus fiable — le scraper a déjà parsé tout Océane.
    """
    p = Path(json_path)
    if not p.exists():
        log.error("JSON introuvable : %s", p)
        sys.exit(1)

    with open(p, encoding="utf-8") as f:
        raw_list = json.load(f)

    tickets = []
    for raw in raw_list:
        num = raw.get("numero_ticket", "")
        if ticket_filter and ticket_filter not in num:
            continue
        if raw.get("statut_extraction") != "OK":
            log.warning("Ticket %s ignoré (statut=%s)", num, raw.get("statut_extraction"))
            continue

        commentaires = raw.get("commentaires", [])
        t = extract_from_commentaires(commentaires, num)

        # Compléter l'EDS depuis interventions si pas trouvé dans commentaires
        if not t.eds_actif:
            t.eds_actif = extract_eds_from_interventions(raw.get("interventions_eds", []))

        tickets.append(t)

    log.info("JSON chargé : %d tickets traités", len(tickets))
    return tickets

def load_ticket_list(csv_path: str) -> list[str]:
    """Charge la liste des numéros de tickets depuis un CSV/Excel."""
    p = Path(csv_path)
    if not p.exists():
        log.error("CSV introuvable : %s", p)
        sys.exit(1)
    if p.suffix in (".xlsx", ".xls"):
        df = pd.read_excel(p, header=None)
    else:
        with open(p, encoding="utf-8-sig") as f:
            lines = [l.strip() for l in f if l.strip()]
        # Ignorer l'en-tête éventuel
        if lines and any(k in lines[0].lower() for k in ("ticket", "numero", "ref")):
            lines = lines[1:]
        return [l.split(",")[0].strip() for l in lines if l]
    tickets = df.iloc[:, 0].dropna().astype(str).str.strip().tolist()
    return [t.split(".")[0] for t in tickets if t]

def extract_from_oceane_live(driver: webdriver.Edge, ticket_num: str) -> TicketData:
    """
    Extrait les données directement depuis Océane (mode sans JSON).
    Utilise la même logique de parsing que le scraper.
    """
    t = TicketData(numero_ticket=ticket_num)
    try:
        # Onglet commentaires
        enter_ticket_iframe(driver)
        if click_tab_smart(driver, "commentaires", "Commentaire N°"):
            texte = scroll_and_get_all_text(driver)
            commentaires = parse_commentaires(texte)
            t = extract_from_commentaires(commentaires, ticket_num)

        # Onglet interventions pour l'EDS si manquant
        if not t.eds_actif:
            enter_ticket_iframe(driver)
            if click_tab_smart(driver, "interventions", "Type intervention"):
                texte_interv = scroll_and_get_all_text(driver)
                interv = parse_interventions(texte_interv)
                t.eds_actif = extract_eds_from_interventions(interv["eds"])

    except Exception as e:
        log.warning("  Extraction live erreur : %s", e)

    return t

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
    eds  = t.eds_actif.upper()
    sup  = bool(t.ticket_supporte)
    tier = bool(t.ref_tiers)

    if t.is_sfr_xp_fibre:
        t.skip_reason = "Route occupée SFR/XP Fibre — escalade non applicable"
        log.warning("[%s] SKIP : %s", t.numero_ticket, t.skip_reason)
        return t

    if t.ticket_supporte_clos and t.last_action_days >= 2:
        t.motif = 11
        t.motif_label = MOTIF_LABELS[11]
        t.message = build_message(11, t)
        log.info("[%s] → Motif 11", t.numero_ticket)
        return t

    if eds == "PRITP1" and t.last_action_days >= 3:
        t.motif = 6
        t.motif_label = MOTIF_LABELS[6]
        t.message = build_message(6, t)
        log.info("[%s] → Motif 6", t.numero_ticket)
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
            log.info("[%s] → Motif 9", t.numero_ticket)
            return t

    if eds == "SNOSU8" and sup and not tier and t.oi_activation_days > 2:
        t.motif = 8
        t.sub_motif = "2"
        t.motif_label = MOTIF_LABELS[8]
        t.message = (
            f"Bonjour, le ticket supporté ({t.ticket_supporte}) est ouvert depuis "
            "plus de 2j sans référence tiers. Merci d'intervenir. Cordialement"
        )
        log.info("[%s] → Motif 8/2", t.numero_ticket)
        return t

    if eds == "SNOSU8" and t.last_action_days >= 3:
        t.motif = 8
        t.sub_motif = "1"
        t.motif_label = MOTIF_LABELS[8]
        t.message = build_message(8, t)
        log.info("[%s] → Motif 8/1", t.numero_ticket)
        return t

    if not sup:
        t.motif = 1
        t.motif_label = MOTIF_LABELS[1]
        t.message = build_message(1, t)
        log.info("[%s] → Motif 1", t.numero_ticket)
        return t

    t.motif = 8
    t.sub_motif = "5"
    t.motif_label = MOTIF_LABELS[8]
    t.message = "Bonjour, je ne trouve pas mon cas de gestion. Merci d'intervenir. Cordialement"
    log.warning("[%s] → Motif 8/5 (fallback)", t.numero_ticket)
    return t

# =============================================================================
# REMPLISSAGE MSURVEY — Selenium (même navigateur)
# =============================================================================

def _wait_element(driver: webdriver.Edge, by, selector, timeout: int = 10):
    """Attend qu'un élément soit cliquable."""
    return WebDriverWait(driver, timeout).until(
        EC.element_to_be_clickable((by, selector))
    )

def _human_type(element, text: str):
    """Frappe humaine caractère par caractère."""
    element.clear()
    for ch in text:
        element.send_keys(ch)
        time.sleep(TYPE_DELAY)

def _click_radio_by_text(driver: webdriver.Edge, text: str) -> bool:
    """
    Clique sur un radio/label dont le texte contient `text`.
    Stratégie : label → texte partiel → XPath radio adjacent.
    """
    # 1. Label contenant le texte
    try:
        labels = driver.find_elements(By.XPATH, f"//label[contains(., '{text}')]")
        for label in labels:
            if label.is_displayed():
                driver.execute_script("arguments[0].scrollIntoView(true);", label)
                pause(0.2)
                label.click()
                pause(0.4)
                log.info("  ☑  Radio (label) : %r", text[:60])
                return True
    except Exception:
        pass

    # 2. Élément quelconque contenant le texte
    try:
        elems = driver.find_elements(By.XPATH, f"//*[contains(text(), '{text}')]")
        for elem in elems:
            if elem.is_displayed():
                driver.execute_script("arguments[0].scrollIntoView(true);", elem)
                pause(0.2)
                elem.click()
                pause(0.4)
                log.info("  ☑  Radio (texte) : %r", text[:60])
                return True
    except Exception:
        pass

    # 3. XPath : input radio précédant le texte
    try:
        xpath = (
            f"//input[@type='radio'][following-sibling::text()[contains(., '{text[:30]}')]"
            f" or following-sibling::*[contains(., '{text[:30]}')]]"
        )
        radios = driver.find_elements(By.XPATH, xpath)
        for radio in radios:
            if radio.is_displayed():
                driver.execute_script("arguments[0].click();", radio)
                pause(0.4)
                log.info("  ☑  Radio (xpath) : %r", text[:60])
                return True
    except Exception:
        pass

    log.warning("  ⚠  Radio introuvable : %r", text[:60])
    return False

def fill_msurvey(driver: webdriver.Edge, t: TicketData):
    """
    Remplit le formulaire MSURVEY dans le même navigateur Edge.
    Ordre exact des champs d'après les screenshots du formulaire.
    """
    log.info("━" * 62)
    log.info("MSURVEY : %s → Motif %d — %s", t.numero_ticket, t.motif, t.motif_label)
    log.info("━" * 62)

    # Ouvrir MSURVEY dans un nouvel onglet
    driver.switch_to.default_content()
    driver.execute_script(f"window.open('{MSURVEY_URL}', '_blank');")
    pause(2.0)
    driver.switch_to.window(driver.window_handles[-1])

    # Attendre chargement
    try:
        WebDriverWait(driver, 20).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, "input, textarea"))
        )
    except TimeoutException:
        log.warning("  ⚠  Formulaire MSURVEY lent à charger")
    pause(1.5)

    # Page d'accueil MSURVEY : clic "continuer"
    for txt in ["continuer", "Continuer", "Commencer", "Démarrer", "continuer"]:
        try:
            btn = driver.find_element(
                By.XPATH, f"//button[contains(translate(., 'CONTINUER', 'continuer'), '{txt}')]"
                          f" | //input[contains(@value, '{txt}')]"
                          f" | //a[contains(text(), '{txt}')]"
            )
            if btn.is_displayed():
                btn.click()
                log.info("  ✔  Bouton '%s' cliqué", txt)
                pause(2.0)
                break
        except Exception:
            continue

    # Attendre le formulaire
    try:
        WebDriverWait(driver, 15).until(
            EC.presence_of_element_located(
                (By.CSS_SELECTOR, "input[type='text'], input[type='date'], textarea")
            )
        )
    except TimeoutException:
        log.warning("  ⚠  Timeout formulaire après continuer")
    pause(0.8)

    # ── ÉTAPE 1 : Référence ticket support ───────────────────────────────
    log.info("ÉTAPE 1 — Ref ticket : %s", t.numero_ticket)
    try:
        inputs_text = driver.find_elements(By.CSS_SELECTOR, "input[type='text']")
        if inputs_text:
            driver.execute_script("arguments[0].scrollIntoView(true);", inputs_text[0])
            _human_type(inputs_text[0], t.numero_ticket)
            log.info("  ✏  Ref ticket saisie")
    except Exception as e:
        log.warning("  ⚠  Ref ticket : %s", e)
    pause(0.5)

    # ── ÉTAPE 2 : Date dernière action ────────────────────────────────────
    date_ref = t.last_goeland_date or t.last_action_date
    if date_ref:
        date_str = date_ref.strftime("%d/%m/%Y")
        log.info("ÉTAPE 2 — Date : %s", date_str)
        try:
            # Chercher input date ou second champ texte
            date_inputs = driver.find_elements(
                By.CSS_SELECTOR, "input[type='date'], input[placeholder*='jj']"
            )
            if not date_inputs:
                all_text_inputs = driver.find_elements(By.CSS_SELECTOR, "input[type='text']")
                date_inputs = all_text_inputs[1:2]  # deuxième champ

            if date_inputs:
                driver.execute_script("arguments[0].scrollIntoView(true);", date_inputs[0])
                _human_type(date_inputs[0], date_str)
                log.info("  📅 Date saisie : %s", date_str)
        except Exception as e:
            log.warning("  ⚠  Date : %s", e)
    pause(0.5)

    # ── ÉTAPE 3 : OI activé ? ─────────────────────────────────────────────
    oi_active = bool(t.ticket_supporte and t.ref_tiers)
    oi_label  = "OUI" if oi_active else "NON"
    log.info("ÉTAPE 3 — OI activé : %s", oi_label)
    _click_radio_by_text(driver, oi_label)
    pause(0.5)

    # ── ÉTAPE 4 : EDS actif ───────────────────────────────────────────────
    eds_map = {
        "SNOSU8": "SNOSU8",
        "PRITP1": "PRITP1",
        "EDS CABL": "EDS CABL",
        "CABL": "EDS CABL",
    }
    eds_label = eds_map.get(t.eds_actif.upper(), "CA , autre")
    log.info("ÉTAPE 4 — EDS : %s → %r", t.eds_actif, eds_label)
    _click_radio_by_text(driver, eds_label)
    pause(0.5)

    # ── ÉTAPE 5 : Motif ───────────────────────────────────────────────────
    log.info("ÉTAPE 5 — Motif : %d", t.motif)
    if not _click_radio_by_text(driver, f"{t.motif})"):
        _click_radio_by_text(driver, MOTIF_LABELS.get(t.motif, "")[:40])
    pause(0.5)

    # ── ÉTAPE 6 : Sous-motif (motif 8) ────────────────────────────────────
    if t.motif == 8 and t.sub_motif:
        log.info("ÉTAPE 6 — Sous-motif : %s", t.sub_motif)
        sub_label = SUB_MOTIF_8.get(t.sub_motif, "")
        if not _click_radio_by_text(driver, f"{t.sub_motif})"):
            _click_radio_by_text(driver, sub_label[:40])
        pause(0.5)

    # ── ÉTAPE 7 : Bouton suivant ──────────────────────────────────────────
    log.info("ÉTAPE 7 — Bouton suivant")
    for xpath in [
        "//button[contains(translate(., 'SUIVANT', 'suivant'), 'suivant')]",
        "//input[contains(translate(@value, 'SUIVANT', 'suivant'), 'suivant')]",
        "//button[@type='submit']",
        "//input[@type='submit']",
    ]:
        try:
            btn = driver.find_element(By.XPATH, xpath)
            if btn.is_displayed():
                driver.execute_script("arguments[0].scrollIntoView(true);", btn)
                pause(0.3)
                btn.click()
                log.info("  ✔  Bouton suivant cliqué")
                pause(2.5)
                break
        except Exception:
            continue

    # ── ÉTAPE 8 : Message ─────────────────────────────────────────────────
    if t.message:
        log.info("ÉTAPE 8 — Message")
        try:
            textareas = driver.find_elements(By.TAG_NAME, "textarea")
            if textareas:
                driver.execute_script("arguments[0].scrollIntoView(true);", textareas[0])
                _human_type(textareas[0], t.message)
                log.info("  ✏  Message saisi (%d chars)", len(t.message))
        except Exception as e:
            log.warning("  ⚠  Message : %s", e)
    pause(0.5)

    # ── ÉTAPE 9 : Ref tiers (motif 9) ─────────────────────────────────────
    if t.motif == 9 and t.ref_tiers:
        log.info("ÉTAPE 9 — Ref tiers : %s", t.ref_tiers)
        try:
            all_inputs = driver.find_elements(By.CSS_SELECTOR, "input[type='text']")
            for inp in all_inputs:
                if inp.is_displayed():
                    current = inp.get_attribute("value") or ""
                    if current in ("", t.numero_ticket):
                        continue
                    _human_type(inp, t.ref_tiers)
                    log.info("  ✏  Ref tiers saisie : %s", t.ref_tiers)
                    break
        except Exception as e:
            log.warning("  ⚠  Ref tiers : %s", e)

    # ── Vérification finale ───────────────────────────────────────────────
    driver.execute_script("window.scrollTo(0, document.body.scrollHeight)")
    pause(2.0)
    log.info("✅ %s — formulaire prêt. Vérifiez et cliquez 'Suivant'.", t.numero_ticket)
    print(f"\n  ✅ {t.numero_ticket} — Motif {t.motif} | {t.motif_label}")
    print("     → Vérifiez le formulaire dans le navigateur et cliquez 'Suivant'.")

# =============================================================================
# RÉSUMÉ
# =============================================================================

def print_summary(tickets: list[TicketData]):
    W = 80
    print("\n" + "═" * W)
    print("  RÉSUMÉ — MSURVEY TSO Agent v6")
    print("═" * W)
    print(f"  {'Ticket':<15} {'EDS':<8} {'OI(j)':<6} {'Last(j)':<8} {'Motif'}")
    print("─" * W)
    for t in tickets:
        if t.skip_reason:
            status = f"SKIP — {t.skip_reason[:45]}"
        elif t.motif:
            sub = f"/{t.sub_motif}" if t.sub_motif else ""
            status = f"Motif {t.motif}{sub} — {t.motif_label[:38]}"
        else:
            status = "NON RÉSOLU"
        print(f"  {t.numero_ticket:<15} {t.eds_actif:<8} {t.oi_activation_days:<6} "
              f"{t.last_action_days:<8} {status}")
    print("═" * W + "\n")

# =============================================================================
# POINT D'ENTRÉE
# =============================================================================

def run(
    json_path:     Optional[str] = None,
    csv_path:      Optional[str] = None,
    ticket_filter: Optional[str] = None,
):
    # ── Chargement des données ────────────────────────────────────────────
    if json_path:
        # MODE 1 (recommandé) : JSON du scraper → pas besoin de naviguer dans Océane
        log.info("Mode JSON : lecture de %s", json_path)
        tickets = load_from_json(json_path, ticket_filter)
        for t in tickets:
            decide(t)
        print_summary(tickets)

        actionable = [t for t in tickets if t.motif and not t.skip_reason]
        if not actionable:
            log.info("Aucun ticket actionnable.")
            return

        # Ouvrir Edge uniquement pour MSURVEY
        driver = create_driver()
        try:
            # Pas besoin de se connecter à Océane, juste MSURVEY
            for i, t in enumerate(actionable):
                log.info("\n[%d/%d] MSURVEY : %s", i + 1, len(actionable), t.numero_ticket)
                fill_msurvey(driver, t)
                if i < len(actionable) - 1:
                    print("\n  Appuyez sur ENTRÉE pour le ticket suivant…")
                    input()
        finally:
            log.info("Terminé. Fermeture dans 30s.")
            pause(30)
            driver.quit()

    elif csv_path:
        # MODE 2 : Navigation directe dans Océane (copie scraper)
        ticket_nums = load_ticket_list(csv_path)
        if ticket_filter:
            ticket_nums = [n for n in ticket_nums if ticket_filter in n]
        if not ticket_nums:
            log.error("Aucun ticket à traiter.")
            sys.exit(1)

        log.info("Mode navigation directe : %d tickets", len(ticket_nums))
        tickets: list[TicketData] = []

        driver = create_driver()
        try:
            # Connexion Océane (identique au scraper)
            login_manual(driver)

            # Extraction ticket par ticket
            for i, num in enumerate(ticket_nums):
                log.info("\n[%d/%d] Ticket : %s", i + 1, len(ticket_nums), num)

                success = False
                for attempt in range(1, RETRY_MAX + 1):
                    if navigate_to_ticket(driver, num):
                        success = True
                        break
                    log.warning("  Retry %d/%d", attempt, RETRY_MAX)
                    pause(RETRY_DELAY)

                if not success:
                    log.error("  ✗ %s inaccessible après %d tentatives", num, RETRY_MAX)
                    tickets.append(TicketData(numero_ticket=num, skip_reason="Inaccessible"))
                    continue

                t = extract_from_oceane_live(driver, num)
                decide(t)
                tickets.append(t)
                close_ticket_windows(driver)
                pause(0.5)

            print_summary(tickets)

            # Remplissage MSURVEY
            actionable = [t for t in tickets if t.motif and not t.skip_reason]
            for i, t in enumerate(actionable):
                log.info("\n[%d/%d] MSURVEY : %s", i + 1, len(actionable), t.numero_ticket)
                fill_msurvey(driver, t)
                if i < len(actionable) - 1:
                    print("\n  Appuyez sur ENTRÉE pour le ticket suivant…")
                    input()

        finally:
            log.info("Terminé. Fermeture dans 30s.")
            pause(30)
            driver.quit()
    else:
        log.error("Spécifier --json ou --csv")
        sys.exit(1)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="MSURVEY TSO Agent v6 — Navigation Océane identique au scraper"
    )
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument(
        "--json",
        help="Fichier JSON du scraper (oceane_data_*.json) — mode recommandé"
    )
    group.add_argument(
        "--csv",
        help="Fichier CSV/Excel avec les numéros de tickets — navigation directe Océane"
    )
    parser.add_argument(
        "--ticket",
        default=None,
        help="Filtrer sur un numéro de ticket (ex: 2508X47452)"
    )
    args = parser.parse_args()
    run(json_path=args.json, csv_path=args.csv, ticket_filter=args.ticket)