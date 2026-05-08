# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

**MSURVEY TSO Agent** — a Python automation agent for Orange/Océane ticket escalation management. It reads ticket data from a CSV file, navigates the Océane web portal via Selenium to extract ticket details, applies a business logic decision engine to select an escalation motif (1–11), then fills and partially submits the MSURVEY web form via Playwright.

## Setup

```powershell
# Create and activate virtual environment
python -m venv .venv
.\.venv\Scripts\Activate.ps1

# Install dependencies
pip install -r requirements.txt
playwright install chromium

# (Optional) Generate synthetic test data
python generate_test_excel.py   # creates tickets_test.xlsx
```

Vision AI requires either:
- **Ollama** running locally with the LLaVA model (`ollama pull llava`)
- **Gemini API key** set as `GEMINI_API_KEY` environment variable (fallback when Ollama quota fails)

`msedgedriver.exe` is included in the repo root and must remain there (or be in PATH) for Selenium/Edge to work.

## Running the Agent

```powershell
# Start Ollama first (if using local vision)
ollama serve

# Process all tickets from CSV (default: Ollama vision)
python agent4.py --csv MSURVEY.csv

# Use Gemini vision instead of Ollama
python agent4.py --csv MSURVEY.csv --vision gemini

# Process a single ticket by ID
python agent4.py --csv MSURVEY.csv --ticket 2602I61858
```

`agent4.py` is the current production version (internally versioned as v8). Previous versions (`agent0.py`, `agent1.py`, `agent2.py`, `agentv3.py`) are retained for reference only — `agent0.py` is the original prototype using only Excel input and Playwright (no Selenium, no vision AI).

## Architecture

The agent is a single monolithic file (`agent4.py`, ~1,400 lines) organized into logical sections:

### Data Flow
```
MSURVEY.csv
    → CSV/Excel parser (pandas)
    → Selenium + Edge: navigate Océane portal, screenshot ticket details
    → Vision AI (LLaVA / Gemini): extract structured fields from screenshots
    → Motif decision engine: apply 11-rule priority logic
    → Playwright + Chromium: fill MSURVEY form fields, scroll to review
    → Manual submit (operator clicks the submit button)
```

### Key Components (by line range in agent4.py)

| Lines | Component | Purpose |
|-------|-----------|---------|
| 60–128 | Configuration | Loads `config.yaml`; falls back to hardcoded constants |
| 143–174 | `TicketData` dataclass | 30+ fields: ticket number, EDS type, OI days, DPR dates, motif, message |
| 177–200 | Business referentials | `MOTIF_LABELS` dict (motifs 1–11), `SUB_MOTIF_8` dict (sub-cases 1–5) |
| 204–256 | Utilities | Date parsing, file I/O, session cleanup |
| 259–352 | Feedback system | `data/feedback.json` — records past decisions; injects examples into vision prompts (max 200 entries, 15 per pattern) |
| 355–520 | Vision layer | `ask_vision_ollama()` (local) + `ask_vision_gemini()` (cloud, 7 s rate limit); auto-fallback on 429 across 4 Gemini models |
| 523–835 | Selenium layer | Edge WebDriver setup, Océane login (manual), iframe navigation, multi-window management |
| 837–1039 | Business logic | `decide()` — 8+ priority rules based on EDS type, OI activation days, DPR exceed, last action; `generate_message()` |
| 1040–1250 | Playwright layer | `fill_msurvey()` — form filling with human-like keystroke delays (40 ms default, 80 ms slow_mo) |
| 1270+ | CLI / main | `argparse` entry point, job orchestration loop |

### Decision Engine (`decide()`)

Selects one of 11 escalation motifs based on priority rules (evaluated top-to-bottom):

| Priority | Condition | Result |
|----------|-----------|--------|
| 1 | DERCO en cours (ticket père présent) | Skip |
| 2 | Route occupée SFR/XP Fibre | Skip |
| 3 | EDS = PRITP1 AND last action ≥ 3j | **6** — Escalade Téléperformance |
| 4a | EDS = SNOSU8 + supporté + tiers AND DPR dépassée > 3j | **9** — Escalade OI (msg DPR) |
| 4b | EDS = SNOSU8 + supporté + tiers AND OI > 15j AND pas DPR | **9** — Escalade OI |
| 4c | EDS = SNOSU8 + supporté + tiers AND cs_attente > 5j AND OI > 15j | **9** — Escalade OI |
| 5 | EDS = SNOSU8 + supporté AND pas tiers AND OI > 2j | **8** (sous-cas 2) |
| 6 | EDS = SNOSU8 AND last_action ≥ 3j | **8** (sous-cas 1) |
| 7 | Pas de ticket supporté | **1** — Activer l'OI |
| 8 | Fallback | **8** (sous-cas 5) |

To add a new rule: edit `decide()` in `agent4.py`, inserting before the fallback block. To change a message template: edit `generate_message()` or the `MESSAGES` constants.

### Dual Browser Strategy

- **Selenium + Edge**: navigates the internal Océane ticketing portal (requires manual login confirmation from operator)
- **Playwright + Chromium**: fills the MSURVEY external web form; operator manually clicks final submit

### Configuration (`config.yaml`)

Externalizes all tunable values — vision model, timeouts, keystroke delays, and business thresholds (OI days, DPR exceed days, PRITP1 delay). **`config.yaml` does not ship in the repo.** If absent, the agent falls back to hardcoded defaults in the constants block (lines 60–128). Create one only to override defaults.

### Runtime Artifacts

- `orange_session/` — Edge browser session data (avoids repeated Océane logins; do not delete during a session)
- `data/feedback.json` — auto-created on first run; stores past vision decisions for prompt injection (max 200 entries)

## Important Behavioral Notes

- The agent **never auto-submits** the MSURVEY form; it fills it and scrolls to review, leaving the final click to the operator.
- Selenium login to Océane is **semi-manual**: the agent opens the browser and waits for the operator to confirm login before proceeding.
- Vision calls to Gemini are rate-limited to 7 s/call and auto-fall back across 4 models (`gemini-2.0-flash-lite` → `gemini-2.0-flash` → `gemini-2.5-flash-lite` → `gemini-2.5-flash`) when a 429 is received.
- Ollama → Gemini fallback is also automatic on 429.
