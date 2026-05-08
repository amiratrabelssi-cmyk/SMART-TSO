"""
=============================================================================
MSURVEY TSO Agent — v8
=============================================================================
Nouveautés v8 (inspirées du skill data-scraper-agent) :
  ✓ Client Gemini avec fallback automatique sur 4 modèles (quota 429)
  ✓ config.yaml : tous les seuils métier et paramètres externalisés
  ✓ data/feedback.json : mémoire des décisions passées
  ✓ Feedback injecté dans les prompts vision pour améliorer l'extraction
  ✓ Apprentissage automatique après chaque run (save_feedback)
  ✓ Architecture v7 conservée intégralement (Selenium + Playwright)

Installation :
    pip install playwright pandas requests openpyxl selenium pyyaml
    pip install google-generativeai pillow   # si --vision gemini
    playwright install chromium
    # Placer msedgedriver.exe dans le dossier du script ou dans le PATH
    ollama pull llava                         # si --vision ollama (défaut)

Variables d'environnement :
    GEMINI_API_KEY=...    # requis uniquement avec --vision gemini

Usage :
    ollama serve
    python msurvey_agent_v8.py --csv MSURVEY.csv
    python msurvey_agent_v8.py --csv MSURVEY.csv --vision gemini
    python msurvey_agent_v8.py --csv MSURVEY.csv --ticket 2602I61858
=============================================================================
"""

from __future__ import annotations

import argparse
import base64
import hashlib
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
import yaml
from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.edge.options import Options as EdgeOptions
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.common.exceptions import TimeoutException


# =============================================================================
# CHARGEMENT DE LA CONFIGURATION
# =============================================================================

_CONFIG_PATH = Path(__file__).parent / "config.yaml"
_FEEDBACK_PATH = Path(__file__).parent / "data" / "feedback.json"

def _load_config() -> dict:
    if _CONFIG_PATH.exists():
        with open(_CONFIG_PATH, encoding="utf-8") as f:
            return yaml.safe_load(f) or {}
    return {}

CFG = _load_config()

def _c(*keys, default=None):
    """Accès sécurisé à une valeur imbriquée du config."""
    node = CFG
    for k in keys:
        if not isinstance(node, dict):
            return default
        node = node.get(k, default)
    return node if node is not None else default


# =============================================================================
# CONSTANTES (lues depuis config.yaml, valeurs par défaut intégrées)
# =============================================================================

MSI_URL    = "https://msi.sso.francetelecom.fr/monsi/index.html#/applications"
MSURVEY_URL = "https://msurvey.orange.com/Escalade_PILTSO?k=85546b9d060621c5"
OLLAMA_URL  = "http://localhost:11434/api/generate"

# Vision
OLLAMA_MODEL      = _c("vision", "ollama_model",      default="llava")
OLLAMA_TIMEOUT    = _c("vision", "ollama_timeout",    default=120)
OLLAMA_MAX_TOKENS = _c("vision", "ollama_max_tokens", default=600)
GEMINI_RATE_LIMIT = _c("vision", "gemini_rate_limit_s", default=7.0)
GEMINI_MODELS: list[str] = _c("vision", "gemini_fallback_models", default=[
    "gemini-2.0-flash-lite",
    "gemini-2.0-flash",
    "gemini-2.5-flash-lite-preview-06-17",
    "gemini-2.5-flash",
])

# Selenium / Océane
SEL_TIMEOUT       = _c("oceane", "sel_timeout",       default=15)
WAIT_AFTER_TICKET = _c("oceane", "wait_after_ticket", default=3.5)
SCROLL_STEP_PX    = _c("oceane", "scroll_step_px",    default=700)
MAX_SCROLL_ITER   = _c("oceane", "max_scroll_iter",   default=40)

# Playwright / MSURVEY
SLOW_MO               = _c("msurvey", "slow_mo",               default=80)
TYPE_DELAY            = _c("msurvey", "type_delay",            default=40)
NAV_TIMEOUT           = _c("msurvey", "nav_timeout",           default=30_000)
BROWSER_CLOSE_DELAY_S = _c("msurvey", "browser_close_delay_s", default=60)

# Seuils métier
T_OI_ESCALADE   = _c("thresholds", "oi_activation_days_escalade_oi",    default=15)
T_DPR_DEPASSE   = _c("thresholds", "dpr_depasse_days_escalade_oi",      default=3)
T_CS_SORTANT    = _c("thresholds", "cs_sortant_days_escalade_oi",       default=5)
T_PRITP1        = _c("thresholds", "last_action_days_pritp1",           default=3)
T_SNOSU8        = _c("thresholds", "last_action_days_snosu8",           default=3)
T_REF_TIERS     = _c("thresholds", "oi_activation_days_ref_tiers",      default=2)
T_RETABLI       = _c("thresholds", "client_retabli_days",               default=2)

# Feedback
FEEDBACK_ENABLED  = _c("feedback", "enabled",      default=True)
FEEDBACK_MAX_EX   = _c("feedback", "max_examples", default=15)


# =============================================================================
# LOGGING
# =============================================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger("msurvey_v8")


# =============================================================================
# MODÈLE DE DONNÉES TICKET
# =============================================================================

@dataclass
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
        log.error("✗ Erreur lecture : %s", e)
        sys.exit(1)


# =============================================================================
# FEEDBACK / MÉMOIRE (inspiré du skill data-scraper-agent)
# =============================================================================

def load_feedback() -> dict:
    """Charge l'historique des décisions passées."""
    if _FEEDBACK_PATH.exists():
        try:
            return json.loads(_FEEDBACK_PATH.read_text(encoding="utf-8"))
        except (json.JSONDecodeError, OSError):
            pass
    return {
        "motif_9_patterns": [], "motif_8_patterns": [],
        "motif_6_patterns": [], "motif_11_patterns": [],
        "skip_patterns": [], "history": [],
    }


def save_feedback(fb: dict) -> None:
    """Persiste le feedback sur disque."""
    _FEEDBACK_PATH.parent.mkdir(parents=True, exist_ok=True)
    _FEEDBACK_PATH.write_text(json.dumps(fb, ensure_ascii=False, indent=2), encoding="utf-8")


def record_decision(fb: dict, t: TicketData) -> dict:
    """Enregistre la décision prise pour un ticket dans le feedback."""
    entry = {
        "ticket":    t.numero_ticket,
        "eds":       t.eds_actif,
        "motif":     t.motif,
        "sub_motif": t.sub_motif,
        "skip":      bool(t.skip_reason),
        "timestamp": datetime.now().isoformat(),
        "oi_days":   t.oi_activation_days,
        "last_days": t.last_action_days,
        "dpr":       t.dpr,
    }

    # Enrichit les patterns par motif pour les futurs prompts
    summary = (
        f"EDS={t.eds_actif} OI={t.oi_activation_days}j "
        f"last={t.last_action_days}j DPR={t.dpr or '—'}"
    )

    if t.skip_reason:
        fb.setdefault("skip_patterns", []).append(summary)
    elif t.motif == 9:
        fb.setdefault("motif_9_patterns", []).append(summary)
    elif t.motif == 8:
        fb.setdefault("motif_8_patterns", []).append(summary)
    elif t.motif == 6:
        fb.setdefault("motif_6_patterns", []).append(summary)
    elif t.motif == 11:
        fb.setdefault("motif_11_patterns", []).append(summary)

    fb.setdefault("history", []).append(entry)

    # Taille max : garder les N derniers exemples par catégorie
    for key in ("motif_9_patterns", "motif_8_patterns", "motif_6_patterns",
                "motif_11_patterns", "skip_patterns"):
        if len(fb.get(key, [])) > FEEDBACK_MAX_EX:
            fb[key] = fb[key][-FEEDBACK_MAX_EX:]
    if len(fb.get("history", [])) > 200:
        fb["history"] = fb["history"][-200:]

    return fb


def build_feedback_prompt(fb: dict) -> str:
    """
    Convertit l'historique en section de prompt pour biaiser
    l'extraction vision sur les tickets similaires.
    """
    if not fb or not FEEDBACK_ENABLED:
        return ""

    lines = ["# Historique des décisions passées (aide à l'extraction) :"]
    mapping = {
        "motif_9_patterns":  "Tickets ayant déclenché une escalade vers l'OI (motif 9)",
        "motif_8_patterns":  "Tickets ayant déclenché une escalade PILTSO (motif 8)",
        "motif_6_patterns":  "Tickets ayant déclenché une escalade PRITP1 (motif 6)",
        "motif_11_patterns": "Tickets clôturés client rétabli (motif 11)",
        "skip_patterns":     "Tickets ignorés (SFR/DERCO/non applicable)",
    }
    has_content = False
    for key, label in mapping.items():
        examples = fb.get(key, [])
        if examples:
            has_content = True
            lines.append(f"\n{label} :")
            for ex in examples[-5:]:  # 5 exemples max par catégorie dans le prompt
                lines.append(f"  - {ex}")

    return "\n".join(lines) if has_content else ""


# =============================================================================
# COUCHE VISION — Ollama LLaVA + Gemini avec fallback 4 modèles
# =============================================================================

_vision_mode: str = "ollama"
_gemini_last_call: float = 0.0


def check_vision_backend(mode: str = "ollama") -> bool:
    global _vision_mode
    _vision_mode = mode

    if mode == "gemini":
        key = os.environ.get("GEMINI_API_KEY", "")
        if not key:
            log.error(
                "GEMINI_API_KEY manquante.\n"
                "  → Windows : $env:GEMINI_API_KEY= AIzaSyBlGL7PPJXCREI_Sg2xi5b3yfK2diisPo0 \n"
                
            )
            return False
        log.info("Vision : Gemini (fallback 4 modèles) — clé trouvée")
        return True

    try:
        r = requests.get("http://localhost:11434/api/tags", timeout=3)
        models = [m["name"] for m in r.json().get("models", [])]
        ok = any(OLLAMA_MODEL in m for m in models)
        if not ok:
            log.error("Modèle '%s' absent. → ollama pull %s", OLLAMA_MODEL, OLLAMA_MODEL)
        else:
            log.info("Vision : Ollama LLaVA (%s) prêt", OLLAMA_MODEL)
        return ok
    except requests.ConnectionError:
        log.error("Ollama non démarré. → ollama serve")
        return False


def _selenium_screenshot_b64(driver) -> str:
    return base64.b64encode(driver.get_screenshot_as_png()).decode()


def _scroll_and_capture(driver, max_iter: int = MAX_SCROLL_ITER,
                        step_px: int = SCROLL_STEP_PX) -> list[str]:
    """Scroll de haut en bas et capture un screenshot à chaque étape (dédoublonnage par MD5)."""
    driver.execute_script("window.scrollTo(0, 0)")
    pause(0.4)

    screenshots: list[str] = []
    seen: set[str] = set()

    for _ in range(max_iter):
        try:
            img_bytes = driver.get_screenshot_as_png()
            if not img_bytes:
                pause(0.6)
                img_bytes = driver.get_screenshot_as_png()
            if not img_bytes:
                log.warning("  ⚠  Screenshot vide — arrêt scroll")
                break
        except Exception as exc:
            log.warning("  ⚠  Screenshot erreur : %s — arrêt scroll", exc)
            break

        h = hashlib.md5(img_bytes).hexdigest()
        if h not in seen:
            screenshots.append(base64.b64encode(img_bytes).decode())
            seen.add(h)

        try:
            at_bottom = driver.execute_script(
                "return (window.innerHeight + window.scrollY) >= document.body.scrollHeight - 10"
            )
        except Exception:
            break
        if at_bottom:
            break

        driver.execute_script(f"window.scrollBy(0, {step_px})")
        pause(0.4)

    log.info("  Scroll : %d captures uniques", len(screenshots))
    driver.execute_script("window.scrollTo(0, 0)")
    return screenshots


def _ask_vision_ollama(images_b64: list[str], question: str) -> str:
    """Ollama Vision llava:7b - Optimisé timeout."""
    
    # Config (adapte tes variables)
    payload = {
        "model": "llava:7b",  # ou OLLAMA_MODEL si défini
        "prompt": question[:2000],  # Tronque long prompt
        "images": images_b64[:2],  # Max 2 images (perf)
        "stream": False,
        "options": {
            "temperature": 0.1,
            "num_predict": 300,  # Réponse courte
            "top_p": 0.9
        }
    }
    
    try:
        r = requests.post('http://localhost:11434/api/generate', 
                         json=payload, 
                         timeout=45)  # 45s strict
        
        r.raise_for_status()
        result = r.json().get("response", "").strip()
        
        if result:
            log.info("✅ Ollama OK (%d chars)", len(result))
            return result
        else:
            log.warning("⚠ Ollama vide")
            return '{"error": "empty_response"}'
            
    except requests.Timeout:
        log.warning("⏰ Ollama timeout (120s)")
        return '{"error": "timeout"}'
    except requests.HTTPError as e:
        log.warning("❌ Ollama HTTP %s", e.response.status_code)
        return '{"error": "http_error"}'
    except Exception as e:
        log.warning("❌ Ollama exception: %s", str(e)[:50])
        return '{"error": "exception"}'
    

def _wait_keeping_driver_alive(driver, total_seconds: float) -> None:
    """Attend total_seconds en pingant le driver toutes les 10s pour éviter le timeout Edge."""
    elapsed = 0.0
    while elapsed < total_seconds:
        chunk = min(10.0, total_seconds - elapsed)
        time.sleep(chunk)
        elapsed += chunk
        try:
            _ = driver.window_handles  # ping keepalive
        except Exception:
            break

def _ask_vision_gemini(images_b64: list[str], question: str,  driver=None) -> str:
    """
    Envoie toutes les images en UN SEUL appel Gemini (économise le quota free tier).
    Fallback automatique sur 4 modèles. Sur 429 global : attente 60s et nouvelle tentative.
    """
    global _gemini_last_call

    try:
        from google import genai as _gai
        import PIL.Image
        import io as _io
    except ImportError:
        log.error("google-genai non installé. → pip install google-genai pillow")
        return ""

    key = os.environ.get("GEMINI_API_KEY", "")
    if not key:
        log.error("GEMINI_API_KEY manquante. → $env:GEMINI_API_KEY='votre_cle'")
        return ""

    elapsed = time.time() - _gemini_last_call
    if elapsed < GEMINI_RATE_LIMIT:
        pause(GEMINI_RATE_LIMIT - elapsed)

    client = _gai.Client(api_key=key)
    imgs = [PIL.Image.open(_io.BytesIO(base64.b64decode(b))) for b in images_b64]
    contents = [question] + imgs

    def _try_models(wait_on_429: float) -> str:
        for model_name in GEMINI_MODELS:
            try:
                _gemini_last_call = time.time()
                response = client.models.generate_content(model=model_name, contents=contents)
                if response.text:
                    log.info("  Vision OK via %s (%d image(s))", model_name, len(imgs))
                    return response.text.strip()
            except Exception as e:
                err_str = str(e).lower()
                if "429" in err_str or "quota" in err_str or "resource_exhausted" in err_str:
                    log.warning("  ⚠  %s quota → attente %.0fs + modèle suivant", model_name, wait_on_429)
                    pause(wait_on_429)
                    continue
                if "503" in err_str or "unavailable" in err_str or "overloaded" in err_str:
                    log.warning("  ⚠  %s surchargé → modèle suivant", model_name)
                    pause(4.0)
                    continue
                if "404" in err_str or "not_found" in err_str:
                    log.warning("  ⚠  %s non disponible → modèle suivant", model_name)
                    continue
                log.warning("  ⚠  Gemini %s erreur : %s", model_name, e)
                break
        return ""

    result = _try_models(wait_on_429=5.0)
    if result:
        return result

    # Tous les modèles ont échoué → attente 60s (reset quota free tier) et une dernière tentative
    log.warning("  ⚠  Quota épuisé sur tous les modèles — attente 60s (reset free tier)…")
    _wait_keeping_driver_alive(driver, 60.0)
    result = _try_models(wait_on_429=10.0)
    if result:
        return result

    log.error("  ✗ Tous les modèles Gemini ont échoué après retry")
    return ""


def ask_vision(images_b64: list[str], question: str,  driver=None) -> str:
    """Appel vision sur une seule image."""
    if _vision_mode == "gemini":
        return _ask_vision_gemini([images_b64], question)
    return _ask_vision_ollama([images_b64], question)


def ask_vision_multi(images_b64: list[str], question: str,  driver=None) -> str:
    """Appel vision sur plusieurs images en un seul appel (économise le quota)."""
    if not images_b64:
        return ""
    if _vision_mode == "gemini":
        return _ask_vision_gemini(images_b64, question)
    return _ask_vision_ollama(images_b64, question)


def ask_vision_json(images_b64: list[str], question: str,  driver=None) -> dict:
    prompt = (
        question
        + "\n\nIMPORTANT : Réponds UNIQUEMENT avec un objet JSON valide. "
          "Pas de texte avant ni après. Pas de balises ```json. "
          "Utilise null pour les valeurs non trouvées."
    )
    raw = ask_vision(images_b64, prompt)
    raw_clean = re.sub(r"```json|```", "", raw, flags=re.IGNORECASE).strip()
    match = re.search(r"\{.*\}", raw_clean, re.DOTALL)
    if match:
        try:
            return json.loads(match.group(0))
        except json.JSONDecodeError:
            pass
    log.warning("  ⚠  JSON invalide : %r", raw_clean[:200])
    return {}


def ask_vision_json_multi(images_b64: list[str], question: str,
                          feedback_prompt: str = "") -> dict:
    """
    Envoie TOUTES les captures en un seul appel vision.
    Un seul appel = économie de quota (surtout critique sur le free tier Gemini).
    """
    if not images_b64:
        return {}

    full_question = (
        question
        + "\n\nIMPORTANT : Réponds UNIQUEMENT avec un objet JSON valide. "
          "Pas de texte avant ni après. Pas de balises ```json. "
          "Utilise null pour les valeurs non trouvées."
    )
    if feedback_prompt:
        full_question += "\n\n" + feedback_prompt
    if len(images_b64) > 1:
        full_question += (
            f"\n\n({len(images_b64)} captures de la page, de haut en bas. "
            "La première capture contient les commentaires les plus récents.)"
        )

    raw = ask_vision_multi(images_b64, full_question)
    raw_clean = re.sub(r"```json|```", "", raw, flags=re.IGNORECASE).strip()
    match = re.search(r"\{.*\}", raw_clean, re.DOTALL)
    if match:
        try:
            return json.loads(match.group(0))
        except json.JSONDecodeError:
            pass
    log.warning("  ⚠  JSON invalide (multi) : %r", raw_clean[:200])
    return {}


# =============================================================================
# COUCHE SELENIUM — NAVIGATION OCÉANE (inchangée depuis v7)
# =============================================================================

def create_selenium_driver() -> webdriver.Edge:
    options = EdgeOptions()
    temp_profile = os.path.join(tempfile.gettempdir(), "edge_msurvey_v8_profile")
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
    print("  3. Attendez que la page d'accueil Océane soit bien chargée.")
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
        log.error("  ✗ Abandon : %s", ticket_num)
        return False

    driver.switch_to.default_content()
    go_to_oceane_accueil(driver)

    if not enter_oceane_iframe(driver):
        return False

    try:
        field = WebDriverWait(driver, SEL_TIMEOUT).until(
            EC.presence_of_element_located((By.ID, "IDTTIC"))
        )
        field.clear()
        field.send_keys(ticket_num)
    except TimeoutException:
        log.error("  ✗ #IDTTIC introuvable (timeout %ds)", SEL_TIMEOUT)
        return False

    nb_before = len(driver.window_handles)
    try:
        driver.find_element(By.ID, "btnsx").click()
    except Exception:
        try:
            driver.find_element(By.CSS_SELECTOR, "input[value='Rechercher']").click()
        except Exception:
            log.error("  ✗ Bouton de recherche introuvable")
            return False

    try:
        WebDriverWait(driver, SEL_TIMEOUT).until(
            lambda d: len(d.window_handles) > nb_before
        )
    except TimeoutException:
        log.error("  ✗ Fenêtre ticket non ouverte")
        return False

    ticket_found = False
    for handle in driver.window_handles:
        driver.switch_to.window(handle)
        if ticket_num in driver.title:
            ticket_found = True
            break
    if not ticket_found:
        driver.switch_to.window(driver.window_handles[-1])

    if not enter_ticket_iframe(driver):
        close_ticket_windows(driver)
        return False

    pause(WAIT_AFTER_TICKET)

    try:
        if ticket_num in driver.find_element(By.TAG_NAME, "body").text:
            log.info("  ✔  Ticket %s confirmé", ticket_num)
            return True
    except Exception:
        pass

    img = _selenium_screenshot_b64(driver)
    check = ask_vision(img, f"Is ticket {ticket_num} on this page? Answer YES or NO only.")
    if "YES" in check.upper() or "OUI" in check.upper():
        log.info("  ✔  Ticket %s confirmé par vision", ticket_num)
        return True

    log.error("  ✗ Ticket %s non confirmé", ticket_num)
    return False


# =============================================================================
# INTROSPECTION (inchangée depuis v7)
# =============================================================================

@dataclass
class FailureCapture:
    session_ticket: str = ""
    goal: str = ""
    error: str = ""
    last_success: str = ""
    last_failed_tool: str = ""
    pattern_seen: str = ""
    env_assumptions: str = ""


@dataclass
class DebugReport:
    capture: FailureCapture = field(default_factory=FailureCapture)
    root_cause: str = ""
    recovery_action: str = ""
    result: str = ""
    follow_up: str = ""
    preventive_note: str = ""


def diagnose_failure(capture: FailureCapture) -> str:
    err = capture.error.lower()
    if "idttic" in err or "no such element" in err:
        return "iframe_not_entered — #IDTTIC inaccessible."
    if "window" in err or "handle" in err:
        return "ticket_window_missing — Fenêtre ticket non ouverte."
    if "timeout" in err:
        return "timeout — Page lente. Augmenter SEL_TIMEOUT dans config.yaml."
    if "stale" in err:
        return "stale_element — Re-entrer dans l'iframe."
    return "unknown — Inspection manuelle requise."


def contained_recovery(driver, diagnosis: str, ticket_num: str) -> tuple[bool, str]:
    if "iframe_not_entered" in diagnosis:
        driver.switch_to.default_content()
        pause(1.5)
        return enter_oceane_iframe(driver), "default_content + re-enter_oceane_iframe"
    if "ticket_window_missing" in diagnosis:
        close_ticket_windows(driver)
        pause(2.0)
        go_to_oceane_accueil(driver)
        return True, "close_ticket_windows + accueil"
    if "stale_element" in diagnosis:
        return enter_ticket_iframe(driver), "re-enter_ticket_iframe"
    if "timeout" in diagnosis:
        pause(5.0)
        go_to_oceane_accueil(driver)
        return True, "pause(5s) + accueil"
    return False, "Diagnostic inconnu — escalade humaine"


def introspection_report(report: DebugReport) -> None:
    sep = "▓" * 62
    print(f"\n{sep}\n  AGENT SELF-DEBUG REPORT")
    print(f"  Ticket     : {report.capture.session_ticket}")
    print(f"  Erreur     : {report.capture.error[:80]}")
    print(f"  Diagnostic : {report.root_cause[:80]}")
    print(f"  Recovery   : {report.recovery_action[:80]}")
    print(f"  Résultat   : {report.result}")
    if report.follow_up:
        print(f"  Suivi      : {report.follow_up}")
    print(f"{sep}\n")


def go_to_ticket_with_introspection(driver, ticket_num: str) -> bool:
    try:
        if go_to_ticket_selenium(driver, ticket_num):
            return True
        error_msg = "go_to_ticket_selenium retourné False"
    except Exception as exc:
        error_msg = str(exc)

    # If the WebDriver connection itself is dead, skip recovery — the driver can't be used
    _is_dead_connection = any(
        kw in error_msg for kw in ("ConnectionResetError", "ConnectionRefusedError",
                                   "WinError 10054", "WinError 10061", "WebDriverException")
    )

    try:
        env_assumptions = f"URL={driver.current_url}, fenêtres={len(driver.window_handles)}"
    except Exception:
        env_assumptions = "WebDriver inaccessible (connexion perdue)"

    capture = FailureCapture(
        session_ticket=ticket_num,
        goal=f"Naviguer vers {ticket_num}",
        error=error_msg,
        last_success="login_manual_oceane()",
        last_failed_tool="go_to_ticket_selenium()",
        pattern_seen="navigation failure",
        env_assumptions=env_assumptions,
    )

    if _is_dead_connection:
        log.error("  ✗ Connexion WebDriver perdue pour %s — ticket ignoré", ticket_num)
        return False

    diagnosis = diagnose_failure(capture)
    recovered, action_desc = contained_recovery(driver, diagnosis, ticket_num)
    result = "blocked"
    if recovered:
        try:
            result = "success" if go_to_ticket_selenium(driver, ticket_num) else "partial"
        except Exception:
            result = "blocked"

    introspection_report(DebugReport(
        capture=capture, root_cause=diagnosis, recovery_action=action_desc,
        result=result,
        follow_up="Vérification manuelle" if result == "blocked" else "",
        preventive_note="Ajouter pattern à contained_recovery()" if result == "blocked" else "",
    ))
    return result == "success"


# =============================================================================
# EXTRACTION OCÉANE — avec feedback injecté dans les prompts
# =============================================================================

def _get_eds_from_interventions(driver, ticket_num: str) -> str:
    log.info("  EDS manquant → onglet interventions…")
    try:
        enter_ticket_iframe(driver)
        click_tab_smart(driver, "interventions", "Type intervention") or \
        click_tab_smart(driver, "Interventions", "Type")
        pause(1.0)
        eds = ""
        for img in _scroll_and_capture(driver):
            r = ask_vision(
                img,
                f"Dans l'onglet interventions du ticket {ticket_num}, "
                "quel est le code EDS actif (SNOSU8, PRITP1, WLKEIC…) ? Code uniquement.",
            ).strip().upper()
            if r and r not in ("NULL", "NONE", ""):
                eds = r
                break
        enter_ticket_iframe(driver)
        click_tab_smart(driver, "commentaires", "Commentaire N°")
        return eds
    except Exception as e:
        log.warning("  EDS fallback erreur : %s", e)
        return ""


def extract_from_oceane(driver, ticket_num: str, feedback_prompt: str = "") -> TicketData:
    """
    Extrait les données d'un ticket Océane.
    Le feedback_prompt issu de l'historique est injecté dans les prompts vision
    pour améliorer la précision de l'extraction au fil du temps.
    """
    t = TicketData(numero_ticket=ticket_num)

    # En-tête
    driver.execute_script("window.scrollTo(0, 0)")
    pause(0.5)
    header = ask_vision_json(_selenium_screenshot_b64(driver), f"""
Analyse cette page de ticket Océane numéro {ticket_num}.
Extrait :
- "ref_tiers": valeur après "Référence tiers". null si absent.
- "ticket_supporte": numéro ticket lié format YYYYLNNNNN. null si absent.
- "eds_actif": code EDS actif (SNOSU8, PRITP1, WLKEIC) dans "Dernier acteur". null si absent.
""" , driver=driver)
    t.ref_tiers       = clean_null(header.get("ref_tiers"))
    t.ticket_supporte = clean_null(header.get("ticket_supporte"))
    t.eds_actif       = clean_null(header.get("eds_actif"))
    log.info("  Header : ref=%s sup=%s eds=%s", t.ref_tiers or "—",
             t.ticket_supporte or "—", t.eds_actif or "—")

    # Onglet commentaires
    enter_ticket_iframe(driver)
    if not click_tab_smart(driver, "commentaires", "Commentaire N°"):
        for txt in ["Commentaires", "Comments"]:
            if click_tab_smart(driver, txt, "N°"):
                break
    pause(1.0)

    imgs = _scroll_and_capture(driver)

    QUESTION = f"""
Analyse le tableau des commentaires du ticket Océane {ticket_num}.
Commentaires triés du plus récent au plus ancien.

Extrait (null si non trouvé) :
"last_goeland_date"   : date+heure commentaire GOELAND le plus récent. Format dd/mm/yyyy HH:MM:SS
"last_goeland_text"   : texte GOELAND (100 premiers caractères).
"last_action_date"    : date+heure commentaire humain le plus récent.
  IGNORER : AGIR, GPC, GOELAND, BAT-AK, SYSEXT. Format dd/mm/yyyy HH:MM:SS
"dpr"                 : date rétablissement prévisionnelle. Format dd/mm/yyyy. null si absent.
"oi_activation_date"  : date activation OI ou création ticket supporté.
  Mots-clés : "Activation de l EDS: SNOSU8", "rattachement support", "supporté créé".
  Format dd/mm/yyyy HH:MM:SS
"cs_sortant_date"     : date commentaire "#Commentaire-sortant-OI#". Format dd/mm/yyyy HH:MM:SS
"is_derco"            : true si DERCO / dérangement collectif / ticket père.
"is_sfr_xp_fibre"     : true si route occupée / SFR XP Fibre.
"ticket_supporte_clos": true si mention clôture ticket supporté.
"""
    comments_data = ask_vision_json_multi(imgs, QUESTION, feedback_prompt=feedback_prompt)
    log.info("  Commentaires : %s", str(comments_data)[:300])

    def gs(k): return clean_null(comments_data.get(k))
    def gb(k):
        v = comments_data.get(k)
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
        "  [%s] EDS=%-8s sup=%-12s tiers=%-12s OI=%3dj last=%3dj DPR=%-10s",
        t.numero_ticket, t.eds_actif or "?",
        t.ticket_supporte or "—", t.ref_tiers or "—",
        t.oi_activation_days, t.last_action_days, t.dpr or "—",
    )
    return t


# =============================================================================
# MOTEUR DE DÉCISION TSO — seuils lus depuis config.yaml
# =============================================================================

def build_message(motif: int, t: TicketData) -> str:
    if motif == 9:
        if t.dpr and t.dpr_depasse_days > T_DPR_DEPASSE:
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
        6:  f"Bonjour, PRITP1 est activé depuis plus de {T_PRITP1} jours sans action. "
            "Merci de reprendre le traitement. Cordialement",
        8:  f"Bonjour, SNOSU8 est activé sans ref tiers ni commentaire de suivi "
            f"depuis plus de {T_SNOSU8} jours. Merci d'intervenir. Cordialement",
        11: "Bonjour, le client est rétabli depuis plus de 48h. "
            "Merci de procéder à la clôture du ticket Océane. Cordialement",
    }
    return messages.get(motif, "Bonjour, merci de prendre en charge ce ticket. Cordialement")


def decide(t: TicketData) -> TicketData:
    """Moteur de décision utilisant les seuils du config.yaml."""
    eds  = t.eds_actif.upper()
    sup  = bool(t.ticket_supporte)
    tier = bool(t.ref_tiers)

    if t.is_sfr_xp_fibre:
        t.skip_reason = "Route occupée SFR/XP Fibre — escalade non applicable"
        return t

    if t.ticket_supporte_clos and t.last_action_days >= T_RETABLI:
        t.motif = 11
    elif eds == "PRITP1" and t.last_action_days >= T_PRITP1:
        t.motif = 6
    elif eds == "SNOSU8" and sup and tier:
        if (
            (t.dpr and t.dpr_depasse_days > T_DPR_DEPASSE)
            or (t.oi_activation_days > T_OI_ESCALADE and not t.dpr)
            or (t.cs_sortant_days > T_CS_SORTANT and t.oi_activation_days > T_OI_ESCALADE)
            or (t.oi_activation_days > T_OI_ESCALADE and t.last_action_days >= 2)
        ):
            t.motif = 9
    elif eds == "SNOSU8" and sup and not tier and t.oi_activation_days > T_REF_TIERS:
        t.motif = 8
        t.sub_motif = "2"
        t.motif_label = MOTIF_LABELS[8]
        t.message = (
            f"Bonjour, le ticket supporté ({t.ticket_supporte}) est ouvert "
            f"depuis plus de {T_REF_TIERS}j sans référence tiers. "
            "Merci d'intervenir. Cordialement"
        )
        return t
    elif eds == "SNOSU8" and t.last_action_days >= T_SNOSU8:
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
# REMPLISSAGE MSURVEY — Playwright (inchangé depuis v7)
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
        "input[type='text']:first-of-type", "input[type='text']",
        "input:not([type='radio']):not([type='hidden']):not([type='date']):not([type='checkbox'])",
    ]:
        try:
            for loc in page.locator(sel).all():
                if loc.is_visible(timeout=1000):
                    _human_type(loc, ticket_num)
                    return True
        except Exception:
            continue
    log.warning("  ⚠  Champ ref ticket introuvable")
    return False


def _fill_date(page, date_str: str) -> bool:
    for sel in ["input[type='date']", "input[placeholder*='jj']",
                "input[placeholder*='aaaa']", "input[placeholder*='date' i]"]:
        try:
            loc = page.locator(sel).first
            if loc.is_visible(timeout=1000):
                _human_type(loc, date_str)
                return True
        except Exception:
            continue
    try:
        inputs = page.locator("input[type='text']").all()
        if len(inputs) >= 2:
            _human_type(inputs[1], date_str)
            return True
    except Exception:
        pass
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

    for sel in ["button:has-text('continuer')", "input[value*='continuer' i]",
                "a:has-text('continuer')", "[class*='btn']:has-text('continuer')"]:
        try:
            btn = page.locator(sel).first
            if btn.is_visible(timeout=2000):
                btn.click()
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

    log.info("ÉTAPE 1 — Ref ticket : %s", t.numero_ticket)
    _fill_ticket_ref(page, t.numero_ticket)
    pause(0.5)

    date_ref = t.last_goeland_date or t.last_action_date
    if date_ref:
        log.info("ÉTAPE 2 — Date : %s", date_ref.strftime("%d/%m/%Y"))
        _fill_date(page, date_ref.strftime("%d/%m/%Y"))
    pause(0.5)

    oi_active = bool(t.ticket_supporte and t.ref_tiers)
    log.info("ÉTAPE 3 — OI : %s", "OUI" if oi_active else "NON")
    _click_radio_by_text(page, "OUI" if oi_active else "NON", exact=True)
    pause(0.5)

    eds_map = {"SNOSU8": "SNOSU8", "PRITP1": "PRITP1", "EDS CABL": "EDS CABL", "CABL": "EDS CABL"}
    eds_label = eds_map.get(t.eds_actif.upper(), "CA , autre")
    log.info("ÉTAPE 4 — EDS : %r", eds_label)
    _click_radio_by_text(page, eds_label, exact=True)
    pause(0.5)

    log.info("ÉTAPE 5 — Motif %d", t.motif)
    if not _click_radio_by_text(page, f"{t.motif})"):
        _click_radio_by_text(page, MOTIF_LABELS.get(t.motif, ""))
    pause(0.5)

    suivant_ok = False
    for sel in ["button:has-text('suivant')", "input[value*='suivant' i]",
                "[class*='btn']:has-text('suivant')", "button[type='submit']"]:
        try:
            btn = page.locator(sel).first
            if btn.is_visible(timeout=2000):
                btn.scroll_into_view_if_needed()
                btn.click()
                suivant_ok = True
                pause(2.5)
                break
        except Exception:
            continue
    if not suivant_ok:
        try:
            page.get_by_text("suivant", exact=False).first.click()
            pause(2.5)
        except Exception:
            log.warning("  ⚠  Bouton 'suivant' non trouvé")

    _wait_for_msurvey_form(page, timeout=15_000)

    if t.motif == 8 and t.sub_motif:
        log.info("ÉTAPE 7 — Sous-motif %s", t.sub_motif)
        if not _click_radio_by_text(page, f"{t.sub_motif})"):
            _click_radio_by_text(page, SUB_MOTIF_8.get(t.sub_motif, ""))
        pause(0.5)

    if t.message:
        log.info("ÉTAPE 8 — Message (%d chars)", len(t.message))
        msg_ok = False
        for sel in ["textarea", "input[type='text'][size]"]:
            try:
                for loc in page.locator(sel).all():
                    if loc.is_visible(timeout=1000):
                        _human_type(loc, t.message)
                        msg_ok = True
                        break
                if msg_ok:
                    break
            except Exception:
                continue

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

    pause(1.0)
    page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
    pause(2.0)
    img_b64 = base64.b64encode(page.screenshot(full_page=True)).decode()
    validation = ask_vision(
        img_b64,
        f"Le formulaire MSURVEY est-il correctement rempli pour le ticket {t.numero_ticket} ? "
        f"ref='{t.numero_ticket}', OI='{'OUI' if oi_active else 'NON'}', "
        f"EDS='{eds_label}', motif {t.motif}. "
        "Réponds OK ou décris ce qui manque.",
    )
    log.info("  ✅ Validation : %s", validation)
    print(f"\n  ✅ {t.numero_ticket} — {validation}")
    print("     → Vérifiez et cliquez 'Suivant' dans le navigateur.")


# =============================================================================
# RÉSUMÉ
# =============================================================================

def print_summary(tickets: list[TicketData]) -> None:
    sep = "═" * 80
    print(f"\n{sep}\n  RÉSUMÉ — MSURVEY TSO Agent v8\n{sep}")
    for t in tickets:
        if t.skip_reason:
            status = f"SKIP — {t.skip_reason[:45]}"
        elif t.motif:
            sub = f"/{t.sub_motif}" if t.sub_motif else ""
            status = f"Motif {t.motif}{sub} — {t.motif_label[:40]}"
        else:
            status = "NON RÉSOLU"
        print(f"  {t.numero_ticket:<15} EDS={t.eds_actif:<8} OI={t.oi_activation_days:>3}j  {status}")
    print(f"{sep}\n")


# =============================================================================
# POINT D'ENTRÉE
# =============================================================================

def run(csv_path: str, headless: bool = False,
        ticket_filter: Optional[str] = None,
        vision_mode: str = "ollama") -> None:

    if not check_vision_backend(vision_mode):
        sys.exit(1)

    ticket_nums = load_tickets(csv_path)
    if ticket_filter:
        ticket_nums = [n for n in ticket_nums if ticket_filter in n]
    if not ticket_nums:
        log.error("Aucun ticket à traiter.")
        sys.exit(1)

    print(f"\n  {len(ticket_nums)} ticket(s) : "
          f"{ticket_nums[:5]}{'…' if len(ticket_nums) > 5 else ''}")

    # Charger l'historique des décisions passées
    fb = load_feedback() if FEEDBACK_ENABLED else {}
    feedback_prompt = build_feedback_prompt(fb)
    if feedback_prompt:
        log.info("Feedback : %d entrées d'historique injectées dans les prompts",
                 len(fb.get("history", [])))

    collected: list[TicketData] = []

    # ── Phase 1 : Extraction Océane ───────────────────────────────────────
    log.info("Démarrage Selenium Edge…")
    driver = create_selenium_driver()
    try:
        login_manual_oceane(driver)

        for i, num in enumerate(ticket_nums):
            log.info("\n[%d/%d] ════ Ticket : %s", i + 1, len(ticket_nums), num)

            if not go_to_ticket_with_introspection(driver, num):
                t = TicketData(numero_ticket=num, skip_reason="Inaccessible")
                collected.append(t)
                fb = record_decision(fb, t)
                close_ticket_windows(driver)
                continue

            # Extraction avec feedback injecté
            t = extract_from_oceane(driver, num, feedback_prompt=feedback_prompt)
            decide(t)
            collected.append(t)

            # Enregistrer la décision dans le feedback
            fb = record_decision(fb, t)

            close_ticket_windows(driver)
            pause(0.5)

        print_summary(collected)

    finally:
        try:
            driver.quit()
            log.info("Driver Selenium fermé.")
        except BaseException:
            pass

    # Sauvegarder le feedback mis à jour
    if FEEDBACK_ENABLED:
        save_feedback(fb)
        log.info("Feedback sauvegardé → %s", _FEEDBACK_PATH)

    # ── Phase 2 : MSURVEY ────────────────────────────────────────────────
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
                "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
            ),
            ignore_https_errors=True,
        )
        page = ctx.new_page()

        for i, t in enumerate(actionable):
            log.info("\n[%d/%d] ════ MSURVEY : %s", i + 1, len(actionable), t.numero_ticket)
            try:
                fill_msurvey(page, t)
            except Exception as e:
                log.error("  ✗ Erreur MSURVEY %s : %s", t.numero_ticket, e)

            if i < len(actionable) - 1:
                print("\n  Appuyez sur ENTRÉE pour le ticket suivant…")
                input()

        log.info("Terminé. Fermeture dans %ds.", BROWSER_CLOSE_DELAY_S)
        pause(BROWSER_CLOSE_DELAY_S)
        browser.close()


if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="MSURVEY TSO Agent v8 — Gemini fallback + config.yaml + feedback"
    )
    parser.add_argument("--csv",      required=True)
    parser.add_argument("--headless", action="store_true")
    parser.add_argument("--ticket",   default=None)
    parser.add_argument("--vision",   default="ollama", choices=["ollama", "gemini"])
    args = parser.parse_args()
    run(csv_path=args.csv, headless=args.headless,
        ticket_filter=args.ticket, vision_mode=args.vision)