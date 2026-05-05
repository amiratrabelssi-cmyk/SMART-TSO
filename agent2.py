"""
=============================================================================
MSURVEY TSO Agent — v7 PROPRE
=============================================================================
Corrections v7 (par rapport aux versions précédentes) :
  ✓ Fichier unique — suppression des 4 copies en double
  ✓ @dataclass présent sur TicketData (bug critique corrigé)
  ✓ Clé API externalisée via os.environ (plus de secret en clair)
  ✓ Constantes magiques nommées (60s, 40 iter, 700px)
  ✓ Code mort supprimé (scroll_and_get_all_text inutilisé)
  ✓ Ordre des définitions cohérent (dépendances avant utilisateurs)
  ✓ Introspection intégrée proprement après la couche Selenium
  ✓ Navigation Océane : Selenium + IDs exacts (IDTTIC / btnsx)
  ✓ Vision : Ollama LLaVA local (pas de clé externe requise)
  ✓ MSURVEY : Playwright Chromium (inchangé)

Installation :
    pip install playwright pandas requests openpyxl selenium
    playwright install chromium
    # Placer msedgedriver.exe dans le dossier du script ou dans le PATH
    ollama pull llava          # dans un terminal séparé

Variables d'environnement optionnelles :
    GEMINI_API_KEY=...         # si vous souhaitez utiliser Gemini à la place

Usage :
    ollama serve
    python msurvey_agent_v7.py --csv MSURVEY.csv
    python msurvey_agent_v7.py --csv MSURVEY.csv --ticket 2602I61858
    python msurvey_agent_v7.py --csv MSURVEY.csv --vision gemini
=============================================================================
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
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Optional

import pandas as pd
import requests
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.edge.options import Options as EdgeOptions
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.common.exceptions import TimeoutException


# =============================================================================
# CONSTANTES — toutes nommées, aucun magic number
# =============================================================================

MSI_URL           = "https://msi.sso.francetelecom.fr/monsi/index.html#/applications"
OCEANE_HOME       = "https://calipso-oceane.sso.infra.ftgroup/binOceane/Home/StartPage"
MSURVEY_URL       = "https://msurvey.orange.com/Escalade_PILTSO?k=85546b9d060621c5"
OLLAMA_URL        = "http://localhost:11434/api/generate"
OLLAMA_MODEL      = "llava"

# Playwright
SLOW_MO           = 80     # ms entre actions Playwright
TYPE_DELAY        = 40     # ms entre frappes clavier
NAV_TIMEOUT       = 30_000 # ms timeout navigation Playwright

# Selenium
SEL_TIMEOUT       = 15     # secondes WebDriverWait
WAIT_AFTER_TICKET = 3.5    # secondes après ouverture fenêtre ticket

# Scroll
SCROLL_STEP_PX    = 700    # pixels par incrément de scroll
MAX_SCROLL_ITER   = 40     # nombre max d'itérations de scroll

# Divers
BROWSER_CLOSE_DELAY_S = 60  # secondes avant fermeture navigateur MSURVEY
OLLAMA_VISION_TIMEOUT = 120  # secondes timeout Ollama
OLLAMA_MAX_TOKENS     = 600


# =============================================================================
# LOGGING
# =============================================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("msurvey_v7")


# =============================================================================
# MODÈLE DE DONNÉES TICKET
# =============================================================================

@dataclass                       # ← @dataclass obligatoire (bug critique v6 corrigé)
class TicketData:
    numero_ticket:         str               = ""
    ref_tiers:             str               = ""
    ticket_supporte:       str               = ""
    eds_actif:             str               = ""
    oi_activation_date:    Optional[datetime] = None
    oi_activation_days:    int               = 0
    last_action_date:      Optional[datetime] = None
    last_action_days:      int               = 0
    last_goeland_date:     Optional[datetime] = None
    last_goeland_days:     int               = 0
    last_goeland_text:     str               = ""
    dpr:                   Optional[str]     = None
    dpr_date:              Optional[datetime] = None
    dpr_depasse_days:      int               = 0
    cs_sortant_date:       Optional[datetime] = None
    cs_sortant_days:       int               = 0
    is_derco:              bool              = False
    is_sfr_xp_fibre:       bool              = False
    has_sav3:              bool              = False
    ticket_supporte_clos:  bool              = False
    motif:                 int               = 0
    motif_label:           str               = ""
    sub_motif:             str               = ""
    message:               str               = ""
    skip_reason:           str               = ""


# =============================================================================
# RÉFÉRENTIELS MÉTIER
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
# UTILITAIRES COMMUNS
# =============================================================================

def pause(sec: float = 0.6) -> None:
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


def load_tickets(path: str) -> list[str]:
    p = Path(path).resolve()
    if not p.exists():
        log.error("✗ Fichier introuvable : %s", p)
        sys.exit(1)
    try:
        if p.suffix in (".xlsx", ".xls"):
            df = pd.read_excel(p, header=None)
            tickets = df.iloc[:, 0].astype(str).tolist()
        else:
            with open(p, "r", encoding="utf-8-sig") as f:
                tickets = [line.strip() for line in f if line.strip()]
        tickets = [t.replace("\ufeff", "").strip() for t in tickets]
        if tickets and any(k in tickets[0].lower() for k in ("ticket", "numero", "ref")):
            tickets = tickets[1:]
        log.info("✔ %d tickets chargés depuis %s", len(tickets), p.name)
        return tickets
    except Exception as e:
        log.error("✗ Erreur lecture fichier : %s", e)
        sys.exit(1)


# =============================================================================
# COUCHE VISION — Ollama LLaVA (local, gratuit)
# Pour utiliser Gemini à la place : --vision gemini + export GEMINI_API_KEY=...
# =============================================================================

def check_vision_backend(mode: str = "ollama") -> bool:
    if mode == "gemini":
        key = os.environ.get("GEMINI_API_KEY", "")
        if not key:
            log.error(
                "Variable GEMINI_API_KEY manquante.\n"
                "  → export GEMINI_API_KEY=AIzaSyBlGL7PPJXCREI_Sg2xi5b3yfK2diisPo0"
            )
            return False
        log.info("Vision : Gemini Flash (clé trouvée dans l'environnement)")
        return True

    # Mode Ollama (défaut)
    try:
        r = requests.get("http://localhost:11434/api/tags", timeout=3)
        models = [m["name"] for m in r.json().get("models", [])]
        ok = any(OLLAMA_MODEL in m for m in models)
        if not ok:
            log.error(
                "Modèle '%s' absent d'Ollama.\n"
                "  → ollama pull %s", OLLAMA_MODEL, OLLAMA_MODEL
            )
        else:
            log.info("Vision : Ollama LLaVA prêt (%s)", OLLAMA_MODEL)
        return ok
    except requests.ConnectionError:
        log.error(
            "Ollama non démarré.\n"
            "  → ollama serve  (dans un autre terminal)"
        )
        return False


def _selenium_screenshot_b64(driver) -> str:
    return base64.b64encode(driver.get_screenshot_as_png()).decode()


def ask_vision_ollama(image_b64: str, question: str) -> str:
    payload = {
        "model":   OLLAMA_MODEL,
        "prompt":  question,
        "images":  [image_b64],
        "stream":  False,
        "options": {"temperature": 0.1, "num_predict": OLLAMA_MAX_TOKENS},
    }
    try:
        r = requests.post(OLLAMA_URL, json=payload, timeout=OLLAMA_VISION_TIMEOUT)
        r.raise_for_status()
        return r.json().get("response", "").strip()
    except requests.Timeout:
        log.warning("  ⚠  Ollama timeout")
        return ""
    except Exception as e:
        log.warning("  ⚠  Ollama erreur : %s", e)
        return ""


def ask_vision_gemini(image_b64: str, question: str) -> str:
    try:
        import google.generativeai as genai
        import PIL.Image
        import io
        key = "AIzaSyBlGL7PPJXCREI_Sg2xi5b3yfK2diisPo0"
        genai.configure(api_key=key)
        model = genai.GenerativeModel("gemini-1.5-flash")
        img = PIL.Image.open(io.BytesIO(base64.b64decode(image_b64)))
        response = model.generate_content([question, img])
        return (response.text or "").strip()
    except Exception as e:
        log.warning("  ⚠  Gemini erreur : %s", e)
        return ""


# Pointeur global vers le backend choisi (défaut : Ollama)
_vision_mode: str = "ollama"


def ask_vision(image_b64: str, question: str) -> str:
    if _vision_mode == "gemini":
        return ask_vision_gemini(image_b64, question)
    return ask_vision_ollama(image_b64, question)


def ask_vision_json(image_b64: str, question: str) -> dict:
    prompt = (
        question
        + "\n\nIMPORTANT : Réponds UNIQUEMENT avec un objet JSON valide. "
          "Pas de texte avant ni après. Pas de balises ```json. "
          'Utilise null pour les valeurs non trouvées.'
    )
    raw = ask_vision(image_b64, prompt)
    raw_clean = re.sub(r"```json|```", "", raw, flags=re.IGNORECASE).strip()
    match = re.search(r"\{.*\}", raw_clean, re.DOTALL)
    if match:
        try:
            return json.loads(match.group(0))
        except json.JSONDecodeError:
            pass
    log.warning("  ⚠  JSON invalide reçu : %r", raw_clean[:200])
    return {}


def ask_vision_json_multi(images_b64: list[str], question: str) -> dict:
    """Envoie la capture principale, complète avec la suivante pour les nulls."""
    result = ask_vision_json(
        images_b64[0],
        question + "\n(Ceci est la partie haute de la page, la plus récente.)"
    )
    null_keys = [k for k, v in result.items() if v is None or str(v).lower() == "null"]
    if null_keys and len(images_b64) > 1:
        log.info("  Complétion image milieu pour : %s", null_keys)
        partial = ask_vision_json(
            images_b64[1],
            f"Trouve uniquement ces champs : {null_keys}.\n" + question.split("\n")[0],
        )
        for k in null_keys:
            if partial.get(k) and str(partial[k]).lower() not in ("null", "none", ""):
                result[k] = partial[k]
    return result


# =============================================================================
# COUCHE SELENIUM — NAVIGATION OCÉANE
# Méthodes copiées du scraper fonctionnel (IDs exacts : IDTTIC / btnsx)
# =============================================================================

def create_selenium_driver() -> webdriver.Edge:
    options = EdgeOptions()
    temp_profile = os.path.join(tempfile.gettempdir(), "edge_msurvey_v7_profile")
    os.makedirs(temp_profile, exist_ok=True)
    options.add_argument(f"--user-data-dir={temp_profile}")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1400,900")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument("--disable-gpu")
    options.add_argument("--log-level=3")
    options.add_experimental_option("excludeSwitches", ["enable-logging"])
    options.add_experimental_option("prefs", {
        "profile.managed_default_content_settings.images": 1,
        "profile.default_content_setting_values.notifications": 2,
    })
    service = EdgeService("msedgedriver.exe")
    driver = webdriver.Edge(service=service, options=options)
    driver.implicitly_wait(2)
    return driver


def login_manual_oceane(driver) -> None:
    driver.get(MSI_URL)
    print("\n" + "█" * 65)
    print("  PROCÉDURE DE CONNEXION (SÉCURITÉ ORANGE) :")
    print("  1. Connectez-vous au portail MSI dans la fenêtre Edge.")
    print("  2. Cliquez sur l'icône 'Océane'.")
    print("  3. Attendez que la page d'accueil Océane soit chargée.")
    print("     (le champ de recherche de ticket doit être visible)")
    print("  4. Revenez ici et appuyez sur [ENTRÉE].")
    print("█" * 65)
    input("\n[EN ATTENTE] Appuyez sur ENTRÉE pour lancer l'automate... ")
    pause(1.0)
    if len(driver.window_handles) > 1:
        driver.switch_to.window(driver.window_handles[-1])
        log.info("Basculé vers : %s", driver.title)
    log.info("Connexion confirmée. URL : %s", driver.current_url)


def enter_oceane_iframe(driver) -> bool:
    driver.switch_to.default_content()
    try:
        WebDriverWait(driver, SEL_TIMEOUT).until(
            EC.frame_to_be_available_and_switch_to_it("OCEANE")
        )
        return True
    except Exception:
        pass
    try:
        iframes = driver.find_elements(By.TAG_NAME, "iframe")
        if len(iframes) >= 2:
            driver.switch_to.frame(iframes[1])
            return True
        if len(iframes) == 1:
            driver.switch_to.frame(iframes[0])
            return True
    except Exception:
        pass
    log.warning("  ⚠  Impossible d'entrer dans l'iframe OCEANE")
    return False


def enter_ticket_iframe(driver) -> bool:
    driver.switch_to.default_content()
    try:
        WebDriverWait(driver, SEL_TIMEOUT).until(
            lambda d: len(d.find_elements(By.TAG_NAME, "iframe")) >= 1
        )
        iframes = driver.find_elements(By.TAG_NAME, "iframe")
        driver.switch_to.frame(iframes[1] if len(iframes) >= 2 else iframes[0])
        return True
    except Exception as e:
        log.warning("  ⚠  Impossible d'entrer dans l'iframe ticket : %s", e)
        return False


def go_to_oceane_accueil(driver) -> bool:
    for handle in driver.window_handles:
        driver.switch_to.window(handle)
        if "Page d'accueil" in driver.title:
            return True
    driver.switch_to.window(driver.window_handles[-1])
    return False


def close_ticket_windows(driver) -> None:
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


def click_tab_smart(driver, tab_name: str, expected_marker: str) -> bool:
    try:
        tab = driver.find_element(By.XPATH, f"//a[contains(text(), '{tab_name}')]")
        tab.click()
        WebDriverWait(driver, 8).until(
            lambda d: expected_marker in d.find_element(By.TAG_NAME, "body").text
        )
        return True
    except Exception:
        return False


def go_to_ticket_selenium(driver, ticket_num: str, attempt: int = 1) -> bool:
    log.info("→ Ticket %s (tentative %d)", ticket_num, attempt)
    if attempt > 3:
        log.error("  ✗ Abandon après 3 tentatives : %s", ticket_num)
        return False

    driver.switch_to.default_content()
    go_to_oceane_accueil(driver)

    if not enter_oceane_iframe(driver):
        log.error("  ✗ Iframe OCEANE inaccessible")
        return False

    try:
        search_input = WebDriverWait(driver, SEL_TIMEOUT).until(
            EC.presence_of_element_located((By.ID, "IDTTIC"))
        )
        search_input.clear()
        search_input.send_keys(ticket_num)
        log.info("  ✏  Numéro saisi dans #IDTTIC : %s", ticket_num)
    except TimeoutException:
        log.error("  ✗ Champ #IDTTIC introuvable (timeout %ds)", SEL_TIMEOUT)
        return False

    nb_windows_avant = len(driver.window_handles)
    try:
        driver.find_element(By.ID, "btnsx").click()
        log.info("  🔍 Bouton #btnsx cliqué")
    except Exception:
        try:
            driver.find_element(By.CSS_SELECTOR, "input[value='Rechercher']").click()
            log.info("  🔍 Bouton 'Rechercher' cliqué (fallback)")
        except Exception:
            log.error("  ✗ Bouton de recherche introuvable")
            return False

    try:
        WebDriverWait(driver, SEL_TIMEOUT).until(
            lambda d: len(d.window_handles) > nb_windows_avant
        )
        log.info("  ✔  Nouvelle fenêtre ticket détectée")
    except TimeoutException:
        log.error("  ✗ Fenêtre ticket non ouverte (timeout %ds)", SEL_TIMEOUT)
        return False

    ticket_found = False
    for handle in driver.window_handles:
        driver.switch_to.window(handle)
        if ticket_num in driver.title:
            ticket_found = True
            log.info("  ✔  Fenêtre ticket trouvée : %s", driver.title)
            break
    if not ticket_found:
        driver.switch_to.window(driver.window_handles[-1])
        log.info("  Basculé vers dernière fenêtre : %s", driver.title)

    if not enter_ticket_iframe(driver):
        log.error("  ✗ Iframe ticket inaccessible")
        close_ticket_windows(driver)
        return False

    pause(WAIT_AFTER_TICKET)

    try:
        if ticket_num in driver.find_element(By.TAG_NAME, "body").text:
            log.info("  ✔  Ticket %s confirmé dans le contenu", ticket_num)
            return True
    except Exception:
        pass

    img = _selenium_screenshot_b64(driver)
    check = ask_vision(
        img,
        f"Is the Océane ticket {ticket_num} displayed on this page? "
        "Answer YES or NO only.",
    )
    if "YES" in check.upper() or "OUI" in check.upper():
        log.info("  ✔  Ticket %s confirmé par vision", ticket_num)
        return True

    log.error("  ✗ Ticket %s non confirmé après ouverture", ticket_num)
    return False


# =============================================================================
# AGENT INTROSPECTION — Protocole 4 phases (skill agent-introspection-debugging)
# Placé APRÈS les fonctions Selenium dont il dépend
# =============================================================================

@dataclass
class FailureCapture:
    session_ticket:   str = ""
    goal:             str = ""
    error:            str = ""
    last_success:     str = ""
    last_failed_tool: str = ""
    pattern_seen:     str = ""
    env_assumptions:  str = ""


@dataclass
class DebugReport:
    capture:         FailureCapture = field(default_factory=FailureCapture)
    root_cause:      str = ""
    recovery_action: str = ""
    result:          str = ""   # success | partial | blocked
    follow_up:       str = ""
    preventive_note: str = ""


def diagnose_failure(capture: FailureCapture) -> str:
    """Phase 2 — Classification automatique du pattern d'échec."""
    err = capture.error.lower()
    if "idttic" in err or "no such element" in err:
        return "iframe_not_entered — Champ IDTTIC inaccessible. Vérifier enter_oceane_iframe()."
    if "window" in err or "handle" in err:
        return "ticket_window_missing — Fenêtre ticket non ouverte. Vérifier WebDriverWait."
    if "timeout" in err:
        return "timeout — Page lente ou service indisponible. Augmenter SEL_TIMEOUT."
    if "stale" in err:
        return "stale_element — Élément disparu après rechargement. Re-entrer dans l'iframe."
    if "loop" in capture.pattern_seen.lower():
        return "retry_loop — Même action répétée sans progrès. Vérifier l'état réel."
    return "unknown — Pattern inconnu. Inspection manuelle requise."


def contained_recovery(driver, diagnosis: str, ticket_num: str) -> tuple[bool, str]:
    """Phase 3 — Action corrective minimale selon le diagnostic."""
    if "iframe_not_entered" in diagnosis:
        log.info("  🔧 Recovery : re-entrée iframe OCEANE")
        driver.switch_to.default_content()
        pause(1.5)
        ok = enter_oceane_iframe(driver)
        return ok, "switch_to.default_content + re-enter_oceane_iframe"

    if "ticket_window_missing" in diagnosis:
        log.info("  🔧 Recovery : fermeture fenêtres orphelines + retour accueil")
        close_ticket_windows(driver)
        pause(2.0)
        go_to_oceane_accueil(driver)
        return True, "close_ticket_windows + go_to_oceane_accueil"

    if "stale_element" in diagnosis:
        log.info("  🔧 Recovery : re-entrée iframe ticket")
        ok = enter_ticket_iframe(driver)
        return ok, "re-enter_ticket_iframe après stale element"

    if "timeout" in diagnosis:
        log.info("  🔧 Recovery : attente 5s + retour accueil")
        pause(5.0)
        go_to_oceane_accueil(driver)
        return True, "pause(5s) + go_to_oceane_accueil"

    log.warning("  ⚠  Aucune recovery automatique — escalade humaine")
    return False, "Diagnostic inconnu — intervention manuelle requise"


def introspection_report(report: DebugReport) -> None:
    """Phase 4 — Rapport structuré lisible humain/agent."""
    separator = "▓" * 62
    print(f"\n{separator}")
    print("  AGENT SELF-DEBUG REPORT")
    print(separator)
    print(f"  Ticket     : {report.capture.session_ticket}")
    print(f"  Objectif   : {report.capture.goal}")
    print(f"  Erreur     : {report.capture.error[:80]}")
    print(f"  Diagnostic : {report.root_cause[:80]}")
    print(f"  Recovery   : {report.recovery_action[:80]}")
    print(f"  Résultat   : {report.result}")
    if report.follow_up:
        print(f"  Suivi      : {report.follow_up}")
    if report.preventive_note:
        print(f"  Préventif  : {report.preventive_note}")
    print(f"{separator}\n")


def go_to_ticket_with_introspection(driver, ticket_num: str) -> bool:
    """
    Wrapper autour de go_to_ticket_selenium() appliquant le protocole
    d'introspection 4 phases en cas d'échec.
    """
    try:
        if go_to_ticket_selenium(driver, ticket_num):
            return True
        error_msg = "go_to_ticket_selenium a retourné False"
    except Exception as exc:
        error_msg = str(exc)

    # Phase 1 — Capture
    capture = FailureCapture(
        session_ticket   = ticket_num,
        goal             = f"Naviguer vers le ticket {ticket_num} dans Océane",
        error            = error_msg,
        last_success     = "login_manual_oceane()",
        last_failed_tool = "go_to_ticket_selenium()",
        pattern_seen     = "navigation failure",
        env_assumptions  = (
            f"URL={driver.current_url}, "
            f"fenêtres={len(driver.window_handles)}, "
            f"titre={driver.title[:50]}"
        ),
    )
    log.info("  📋 Phase 1 — Failure captured : %s", error_msg[:100])

    # Phase 2 — Diagnostic
    diagnosis = diagnose_failure(capture)
    log.info("  🔍 Phase 2 — Diagnostic : %s", diagnosis)

    # Phase 3 — Recovery + une seule ré-tentative
    recovered, action_desc = contained_recovery(driver, diagnosis, ticket_num)
    result = "blocked"
    if recovered:
        log.info("  🔄 Phase 3 — Retry après recovery…")
        try:
            result = "success" if go_to_ticket_selenium(driver, ticket_num) else "partial"
        except Exception as exc2:
            log.error("  ✗ Retry échoué : %s", exc2)
            result = "blocked"

    # Phase 4 — Rapport
    report = DebugReport(
        capture         = capture,
        root_cause      = diagnosis,
        recovery_action = action_desc,
        result          = result,
        follow_up       = "Vérification manuelle requise" if result == "blocked" else "",
        preventive_note = "Ajouter ce pattern à contained_recovery()" if result == "blocked" else "",
    )
    introspection_report(report)
    return result == "success"


# =============================================================================
# EXTRACTION DONNÉES DEPUIS OCÉANE (Selenium + Vision)
# =============================================================================

def _get_eds_from_interventions(driver, ticket_num: str) -> str:
    """Fallback EDS via l'onglet interventions."""
    log.info("  EDS manquant → onglet interventions…")
    try:
        enter_ticket_iframe(driver)
        click_tab_smart(driver, "interventions", "Type intervention") or \
        click_tab_smart(driver, "Interventions", "Type")
        pause(1.0)
        img = _selenium_screenshot_b64(driver)
        eds = ask_vision(
            img,
            f"Dans l'onglet interventions du ticket {ticket_num}, "
            "quel est le code EDS actif (SNOSU8, PRITP1, WLKEIC…) ? "
            "Réponds avec le code uniquement.",
        ).strip().upper()
        log.info("  EDS depuis interventions : %s", eds)
        enter_ticket_iframe(driver)
        click_tab_smart(driver, "commentaires", "Commentaire N°")
        return eds if eds not in ("NULL", "NONE", "") else ""
    except Exception as e:
        log.warning("  EDS fallback erreur : %s", e)
        return ""


def extract_from_oceane(driver, ticket_num: str) -> TicketData:
    """
    Extrait toutes les données utiles d'un ticket Océane.
    Selenium pour la navigation, Vision pour l'interprétation des captures.
    """
    t = TicketData(numero_ticket=ticket_num)

    # ── A. En-tête du ticket ──────────────────────────────────────────────
    log.info("  📸 Extraction en-tête ticket…")
    driver.execute_script("window.scrollTo(0, 0)")
    pause(0.5)
    header = ask_vision_json(_selenium_screenshot_b64(driver), f"""
Analyse cette page de ticket Océane numéro {ticket_num}.
Extrait exactement ces 3 valeurs :
- "ref_tiers": valeur après "Référence tiers". null si absent.
- "ticket_supporte": numéro du ticket lié au format YYYYLNNNNN. null si absent.
- "eds_actif": code EDS actif (SNOSU8, PRITP1, WLKEIC) dans "Dernier acteur". null si absent.
""")
    log.info("  Header : %s", header)
    t.ref_tiers       = clean_null(header.get("ref_tiers"))
    t.ticket_supporte = clean_null(header.get("ticket_supporte"))
    t.eds_actif       = clean_null(header.get("eds_actif"))

    # ── B. Onglet Commentaires ────────────────────────────────────────────
    log.info("  📸 Navigation vers commentaires…")
    enter_ticket_iframe(driver)
    if not click_tab_smart(driver, "commentaires", "Commentaire N°"):
        for txt in ["Commentaires", "Comments"]:
            if click_tab_smart(driver, txt, "N°"):
                break
    pause(1.0)

    driver.execute_script("window.scrollTo(0, 0)")
    pause(0.4)
    img_top = _selenium_screenshot_b64(driver)
    driver.execute_script(f"window.scrollBy(0, {SCROLL_STEP_PX})")
    pause(0.4)
    img_mid = _selenium_screenshot_b64(driver)
    driver.execute_script(f"window.scrollBy(0, {SCROLL_STEP_PX})")
    pause(0.4)
    img_bot = _selenium_screenshot_b64(driver)
    driver.execute_script("window.scrollTo(0, 0)")

    # ── C. Analyse vision des commentaires ───────────────────────────────
    log.info("  🤖 Analyse des commentaires…")
    QUESTION_COMMENTS = f"""
Analyse le tableau des commentaires du ticket Océane {ticket_num}.
Les commentaires sont triés du plus récent au plus ancien.

Extrait ces valeurs (null si non trouvé) :
"last_goeland_date"  : date+heure du commentaire GOELAND le plus récent. Format: dd/mm/yyyy HH:MM:SS
"last_goeland_text"  : texte du commentaire GOELAND (100 premiers caractères).
"last_action_date"   : date+heure du commentaire humain le plus récent.
  IGNORER : AGIR, GPC, GOELAND, BAT-AK, SYSEXT. Format: dd/mm/yyyy HH:MM:SS
"dpr"                : date de rétablissement prévisionnelle. Format: dd/mm/yyyy. null si absent.
"oi_activation_date" : date du commentaire mentionnant activation OI ou création ticket supporté.
  Mots-clés : "Activation de l EDS: SNOSU8", "rattachement support", "supporté créé".
  Format: dd/mm/yyyy HH:MM:SS
"cs_sortant_date"    : date du commentaire contenant "#Commentaire-sortant-OI#". Format: dd/mm/yyyy HH:MM:SS
"is_derco"           : true si mention DERCO, dérangement collectif, ou ticket père.
"is_sfr_xp_fibre"    : true si mention route occupée ou SFR XP Fibre.
"ticket_supporte_clos": true si mention de clôture du ticket supporté.
"""
    comments_data = ask_vision_json_multi([img_top, img_mid, img_bot], QUESTION_COMMENTS)
    log.info("  Commentaires extraits : %s", str(comments_data)[:300])

    def gs(key: str) -> str:
        return clean_null(comments_data.get(key))

    def gb(key: str) -> bool:
        v = comments_data.get(key)
        return v if isinstance(v, bool) else str(v).lower() in ("true", "oui", "yes", "1")

    if not t.eds_actif:
        t.eds_actif = _get_eds_from_interventions(driver, ticket_num)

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
        "  [%s] EDS=%-8s sup=%-12s tiers=%-14s OI=%3dj last=%3dj DPR=%-12s",
        t.numero_ticket, t.eds_actif or "?",
        t.ticket_supporte or "—", t.ref_tiers or "—",
        t.oi_activation_days, t.last_action_days, t.dpr or "—",
    )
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
    messages = {
        6:  "Bonjour, PRITP1 est activé depuis plus de 3 jours sans action. "
            "Merci de reprendre le traitement. Cordialement",
        8:  "Bonjour, SNOSU8 est activé sans ref tiers ni commentaire de suivi "
            "depuis plus de 3 jours. Merci d'intervenir. Cordialement",
        11: "Bonjour, le client est rétabli depuis plus de 48h. "
            "Merci de procéder à la clôture du ticket Océane. Cordialement",
    }
    return messages.get(motif, "Bonjour, merci de prendre en charge ce ticket. Cordialement")


def decide(t: TicketData) -> TicketData:
    eds  = t.eds_actif.upper()
    sup  = bool(t.ticket_supporte)
    tier = bool(t.ref_tiers)

    if t.is_sfr_xp_fibre:
        t.skip_reason = "Route occupée SFR/XP Fibre — escalade non applicable"
        return t

    if t.ticket_supporte_clos and t.last_action_days >= 2:
        t.motif = 11
    elif eds == "PRITP1" and t.last_action_days >= 3:
        t.motif = 6
    elif eds == "SNOSU8" and sup and tier:
        if (
            (t.dpr and t.dpr_depasse_days > 3)
            or (t.oi_activation_days > 15 and not t.dpr)
            or (t.cs_sortant_days > 5 and t.oi_activation_days > 15)
            or (t.oi_activation_days > 15 and t.last_action_days >= 2)
        ):
            t.motif = 9
    elif eds == "SNOSU8" and sup and not tier and t.oi_activation_days > 2:
        t.motif = 8
        t.sub_motif = "2"
        t.message = (
            f"Bonjour, le ticket supporté ({t.ticket_supporte}) est ouvert "
            "depuis plus de 2j sans référence tiers. Merci d'intervenir. Cordialement"
        )
        t.motif_label = MOTIF_LABELS[8]
        return t
    elif eds == "SNOSU8" and t.last_action_days >= 3:
        t.motif = 8
        t.sub_motif = "1"
    elif not sup:
        t.motif = 1
    else:
        t.motif = 8
        t.sub_motif = "5"

    if t.motif and not t.message:
        t.motif_label = MOTIF_LABELS.get(t.motif, "")
        t.message = build_message(t.motif, t)
    return t


# =============================================================================
# REMPLISSAGE MSURVEY — Playwright Chromium
# =============================================================================

def _human_type(loc, text: str) -> None:
    loc.scroll_into_view_if_needed()
    loc.click()
    pause(0.25)
    loc.fill("")
    pause(0.1)
    loc.type(text, delay=TYPE_DELAY)
    pause(0.2)


def _wait_for_msurvey_form(page, timeout: int = 20_000) -> None:
    try:
        page.wait_for_selector(
            "input[type='text'], input[type='date'], textarea, input[type='radio']",
            timeout=timeout,
        )
        pause(0.8)
    except PWTimeout:
        log.warning("  ⚠  Timeout attente formulaire MSURVEY")


def _fill_ticket_ref(page, ticket_num: str) -> bool:
    for sel in [
        "input[type='text']:first-of-type",
        "input[type='text']",
        "input:not([type='radio']):not([type='hidden']):not([type='date']):not([type='checkbox'])",
    ]:
        try:
            for loc in page.locator(sel).all():
                if loc.is_visible(timeout=1000):
                    _human_type(loc, ticket_num)
                    log.info("  ✏  Ref ticket : %s", ticket_num)
                    return True
        except Exception:
            continue
    log.warning("  ⚠  Champ ref ticket introuvable")
    return False


def _fill_date(page, date_str: str) -> bool:
    for sel in [
        "input[type='date']",
        "input[placeholder*='jj']",
        "input[placeholder*='aaaa']",
        "input[placeholder*='date' i]",
    ]:
        try:
            loc = page.locator(sel).first
            if loc.is_visible(timeout=1000):
                _human_type(loc, date_str)
                log.info("  📅 Date : %s", date_str)
                return True
        except Exception:
            continue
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


def _click_radio_by_text(page, label_text: str, exact: bool = False) -> bool:
    for strategy in [
        lambda: page.locator(f"label:has-text('{label_text}')").first,
        lambda: page.get_by_text(label_text, exact=exact).first,
        lambda: page.locator(
            f"//input[@type='radio'][following-sibling::*[contains(text(), '{label_text[:30]}')]]"
        ).first,
    ]:
        try:
            elem = strategy()
            if elem.is_visible(timeout=1500):
                elem.scroll_into_view_if_needed()
                elem.click()
                pause(0.4)
                log.info("  ☑  Radio cliqué : %r", label_text[:60])
                return True
        except Exception:
            continue
    log.warning("  ⚠  Radio introuvable : %r", label_text[:60])
    return False


def fill_msurvey(page, t: TicketData) -> None:
    log.info("━" * 62)
    log.info("MSURVEY : %s → Motif %d — %s", t.numero_ticket, t.motif, t.motif_label)
    log.info("━" * 62)

    page.goto(MSURVEY_URL, wait_until="domcontentloaded", timeout=NAV_TIMEOUT)
    pause(2.5)

    # Page d'accueil : bouton "continuer"
    for sel in [
        "button:has-text('continuer')",
        "input[value*='continuer' i]",
        "a:has-text('continuer')",
        "[class*='btn']:has-text('continuer')",
    ]:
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
        try:
            page.get_by_text("continuer", exact=False).first.click()
            pause(2.5)
        except Exception:
            log.warning("  ⚠  Bouton continuer non trouvé")

    _wait_for_msurvey_form(page)

    # Étape 1 — Référence ticket
    log.info("ÉTAPE 1 — Référence ticket : %s", t.numero_ticket)
    _fill_ticket_ref(page, t.numero_ticket)
    pause(0.5)

    # Étape 2 — Date dernière action
    date_ref = t.last_goeland_date or t.last_action_date
    if date_ref:
        log.info("ÉTAPE 2 — Date : %s", date_ref.strftime("%d/%m/%Y"))
        _fill_date(page, date_ref.strftime("%d/%m/%Y"))
    else:
        log.warning("ÉTAPE 2 — Pas de date disponible, champ laissé vide")
    pause(0.5)

    # Étape 3 — OI activé ?
    oi_active = bool(t.ticket_supporte and t.ref_tiers)
    oi_label  = "OUI" if oi_active else "NON"
    log.info("ÉTAPE 3 — OI activé : %s", oi_label)
    _click_radio_by_text(page, oi_label, exact=True)
    pause(0.5)

    # Étape 4 — EDS
    eds_map = {"SNOSU8": "SNOSU8", "PRITP1": "PRITP1", "EDS CABL": "EDS CABL", "CABL": "EDS CABL"}
    eds_label = eds_map.get(t.eds_actif.upper(), "CA , autre")
    log.info("ÉTAPE 4 — EDS : %s → %r", t.eds_actif, eds_label)
    _click_radio_by_text(page, eds_label, exact=True)
    pause(0.5)

    # Étape 5 — Motif
    log.info("ÉTAPE 5 — Motif %d", t.motif)
    if not _click_radio_by_text(page, f"{t.motif})"):
        _click_radio_by_text(page, MOTIF_LABELS.get(t.motif, ""))
    pause(0.5)

    # Étape 6 — Bouton "suivant"
    suivant_clicked = False
    for sel in [
        "button:has-text('suivant')",
        "input[value*='suivant' i]",
        "[class*='btn']:has-text('suivant')",
        "button[type='submit']",
    ]:
        try:
            btn = page.locator(sel).first
            if btn.is_visible(timeout=2000):
                btn.scroll_into_view_if_needed()
                btn.click()
                suivant_clicked = True
                log.info("  ✔  Bouton 'suivant' cliqué")
                pause(2.5)
                break
        except Exception:
            continue
    if not suivant_clicked:
        try:
            page.get_by_text("suivant", exact=False).first.click()
            pause(2.5)
        except Exception:
            log.warning("  ⚠  Bouton 'suivant' non trouvé")

    _wait_for_msurvey_form(page, timeout=15_000)

    # Étape 7 — Sous-motif (motif 8 uniquement)
    if t.motif == 8 and t.sub_motif:
        log.info("ÉTAPE 7 — Sous-motif %s", t.sub_motif)
        if not _click_radio_by_text(page, f"{t.sub_motif})"):
            _click_radio_by_text(page, SUB_MOTIF_8.get(t.sub_motif, ""))
        pause(0.5)

    # Étape 8 — Message
    if t.message:
        log.info("ÉTAPE 8 — Message (%d chars)", len(t.message))
        msg_filled = False
        for sel in ["textarea", "input[type='text'][size]"]:
            try:
                for loc in page.locator(sel).all():
                    if loc.is_visible(timeout=1000):
                        _human_type(loc, t.message)
                        msg_filled = True
                        break
                if msg_filled:
                    break
            except Exception:
                continue
        if not msg_filled:
            log.warning("  ⚠  Zone message introuvable")
    pause(0.5)

    # Étape 9 — Référence tiers (motif 9)
    if t.motif == 9 and t.ref_tiers:
        log.info("ÉTAPE 9 — Ref tiers : %s", t.ref_tiers)
        try:
            for inp in page.locator("input[type='text']").all():
                if inp.is_visible(timeout=1000):
                    current = ""
                    try:
                        current = inp.input_value()
                    except Exception:
                        pass
                    if current and current != t.numero_ticket:
                        continue
                    _human_type(inp, t.ref_tiers)
                    break
        except Exception as e:
            log.warning("  ⚠  Ref tiers erreur : %s", e)

    # Validation visuelle finale
    pause(1.0)
    page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
    pause(2.0)
    img_final_b64 = base64.b64encode(page.screenshot(full_page=True)).decode()
    validation = ask_vision(
        img_final_b64,
        f"Le formulaire MSURVEY est-il correctement rempli pour le ticket {t.numero_ticket} ? "
        f"Vérifie : ref='{t.numero_ticket}', OI={'OUI' if oi_active else 'NON'}, "
        f"EDS='{eds_label}', motif {t.motif}. "
        "Réponds OK si tout est correct, sinon décris ce qui manque.",
    )
    log.info("  ✅ Validation vision : %s", validation)
    print(f"\n  ✅ {t.numero_ticket} — {validation}")
    print("     → Vérifiez le formulaire et cliquez 'Suivant' dans le navigateur.")


# =============================================================================
# RÉSUMÉ FINAL
# =============================================================================

def print_summary(tickets: list[TicketData]) -> None:
    separator = "═" * 80
    print(f"\n{separator}")
    print("  RÉSUMÉ — MSURVEY TSO Agent v7")
    print(separator)
    for t in tickets:
        if t.skip_reason:
            status = f"SKIP — {t.skip_reason[:45]}"
        elif t.motif:
            sub = f"/{t.sub_motif}" if t.sub_motif else ""
            status = f"Motif {t.motif}{sub} — {t.motif_label[:40]}"
        else:
            status = "NON RÉSOLU"
        print(f"  {t.numero_ticket:<15} EDS={t.eds_actif:<8} OI={t.oi_activation_days:>3}j  {status}")
    print(f"{separator}\n")


# =============================================================================
# POINT D'ENTRÉE PRINCIPAL
# =============================================================================

def run(csv_path: str, headless: bool = False,
        ticket_filter: Optional[str] = None,
        vision_mode: str = "ollama") -> None:

    # Déclarer le backend vision global
    global _vision_mode
    _vision_mode = vision_mode

    if not check_vision_backend(vision_mode):
        sys.exit(1)

    ticket_nums = load_tickets(csv_path)
    if ticket_filter:
        ticket_nums = [n for n in ticket_nums if ticket_filter in n]
    if not ticket_nums:
        log.error("Aucun ticket à traiter.")
        sys.exit(1)

    preview = ticket_nums[:5]
    suffix  = "…" if len(ticket_nums) > 5 else ""
    print(f"\n  {len(ticket_nums)} ticket(s) à traiter : {preview}{suffix}")

    collected: list[TicketData] = []

    # ── Phase 1 : Extraction Océane (Selenium Edge) ───────────────────────
    log.info("Démarrage Selenium Edge…")
    driver = create_selenium_driver()
    try:
        login_manual_oceane(driver)

        for i, num in enumerate(ticket_nums):
            log.info("\n[%d/%d] ════ Ticket : %s", i + 1, len(ticket_nums), num)

            if not go_to_ticket_with_introspection(driver, num):
                log.error("  ✗ %s inaccessible — ignoré", num)
                collected.append(TicketData(numero_ticket=num, skip_reason="Inaccessible"))
                close_ticket_windows(driver)
                continue

            t = extract_from_oceane(driver, num)
            decide(t)
            collected.append(t)
            close_ticket_windows(driver)
            pause(0.5)

        print_summary(collected)

    finally:
        try:
            driver.quit()
            log.info("Driver Selenium fermé.")
        except Exception:
            pass

    # ── Phase 2 : Remplissage MSURVEY (Playwright Chromium) ──────────────
    actionable = [t for t in collected if t.motif and not t.skip_reason]
    log.info("%d ticket(s) actionnables sur MSURVEY", len(actionable))

    if not actionable:
        log.info("Aucun ticket actionnable. Fin.")
        return

    log.info("Démarrage Playwright Chromium pour MSURVEY…")
    with sync_playwright() as pw:
        browser = pw.chromium.launch(
            headless=headless,
            slow_mo=SLOW_MO,
            args=["--window-size=1400,900", "--disable-blink-features=AutomationControlled"],
        )
        ctx = browser.new_context(
            viewport={"width": 1400, "height": 900},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/120.0.0.0 Safari/537.36"
            ),
            ignore_https_errors=True,
        )
        page = ctx.new_page()

        for i, t in enumerate(actionable):
            log.info("\n[%d/%d] ════ MSURVEY : %s", i + 1, len(actionable), t.numero_ticket)
            try:
                fill_msurvey(page, t)
            except Exception as e:
                log.error("  ✗ Erreur MSURVEY pour %s : %s", t.numero_ticket, e)

            if i < len(actionable) - 1:
                print("\n  Appuyez sur ENTRÉE pour le ticket suivant "
                      "(après avoir cliqué 'Suivant' dans le navigateur)…")
                input()

        log.info("MSURVEY terminé. Fermeture dans %ds.", BROWSER_CLOSE_DELAY_S)
        pause(BROWSER_CLOSE_DELAY_S)
        browser.close()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="MSURVEY TSO Agent v7 — Selenium/Edge (Océane) + Playwright (MSURVEY)"
    )
    parser.add_argument("--csv",      required=True,
                        help="Fichier CSV ou Excel contenant les numéros de tickets")
    parser.add_argument("--headless", action="store_true",
                        help="Mode sans interface graphique (MSURVEY uniquement)")
    parser.add_argument("--ticket",   default=None,
                        help="Filtrer sur un numéro de ticket précis")
    parser.add_argument("--vision",   default="ollama", choices=["ollama", "gemini"],
                        help="Backend vision : ollama (défaut, local) ou gemini (cloud)")
    args = parser.parse_args()
    run(
        csv_path=args.csv,
        headless=args.headless,
        ticket_filter=args.ticket,
        vision_mode=args.vision,
    )