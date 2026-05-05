# MSURVEY TSO Escalation Agent

Automated agent that reads Océane tickets from the scraper Excel export,
applies TSO business rules to choose the correct MSURVEY escalation motif,
and fills the form via a visible Playwright browser.

---

## Architecture

```
scraper.py  ──►  tickets.xlsx  ──►  agent.py  ──►  MSURVEY form (browser)
                 (multi-sheet)       │
                                     ├── Excel parser    (extract fields)
                                     ├── Decision engine (choose motif 1-11)
                                     └── Playwright      (fill + scroll + type)
```

---

## Files

| File | Role |
|------|------|
| `agent.py` | Main agent — parser + decision engine + Playwright automation |
| `generate_test_excel.py` | Generates a synthetic `tickets_test.xlsx` for validation |
| `requirements.txt` | Python dependencies |

---

## Setup (once)

```bash
# 1. Create virtual environment
python -m venv venv
source venv/bin/activate          # Windows: venv\Scripts\activate

# 2. Install dependencies
pip install -r requirements.txt

# 3. Install Chromium browser for Playwright
playwright install chromium
```

---

## Usage

### Test with synthetic data first
```bash
python generate_test_excel.py     # creates tickets_test.xlsx
python agent.py --excel tickets_test.xlsx
```

### Run on real scraper output
```bash
python agent.py --excel tickets.xlsx
```

### Options
```
--excel   Path to the scraper Excel file (required)
--headless  Run without browser window (CI/server mode)
--sheet     Process only sheets whose name contains this string
```

### Examples
```bash
# Only one specific ticket
python agent.py --excel tickets.xlsx --sheet INC-2303Z39991

# Server/headless mode (no visible browser)
python agent.py --excel tickets.xlsx --headless
```

---

## Decision engine — motif selection rules

| Priority | Condition | Motif |
|----------|-----------|-------|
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

---

## Messages générés automatiquement

| Motif | Message |
|-------|---------|
| 9 (OI >15j) | "Bonjour, l'OI est activé depuis Nj sans communication de DPR ni état d'avancement. Merci de nous fournir une mise à jour. Cordialement" |
| 9 (DPR dépassée) | "Bonjour, la DPR communiquée (dd/mm/yyyy) est dépassée de Nj. Merci de nous indiquer la situation et de nous fournir une nouvelle DPR. Cordialement" |
| 6 | "Bonjour, PRITP1 est activé depuis plus de 3j sans action enregistrée. Merci de reprendre le traitement. Cordialement" |
| 8 | "Bonjour, SNOSU8 est activé sans ref tiers ni commentaire de suivi depuis plus de 3j. Merci d'intervenir. Cordialement" |

---

## What the agent does visibly (form filling steps)

1. Navigates to MSURVEY URL
2. Types the **référence support** (with human-like keystroke delay)
3. Types the **date de dernière action**
4. Clicks **OUI/NON** for OI activé
5. Clicks the correct **EDS radio** (SNOSU8 / PRITP1 / CA / EDS CABL)
6. Clicks the correct **besoin radio** (motif 1-11)
7. If motif 8: clicks the **sous-motif** radio
8. Types the generated **message** in the text area
9. If motif 9: types the **référence tiers** in the OI field
10. Scrolls to bottom for human review before submit

> **Note**: Final submit (`Suivant`) is intentionally left to manual click
> so the operator can review before sending. To fully automate, uncomment
> the `page.get_by_role("button", ...)` line in `agent.py`.

---

## Extending the agent

### Add a new motif rule
Edit the `decide()` function in `agent.py`. Rules are evaluated in priority
order — insert before the fallback block.

### Change a message template
Edit the `MESSAGES` dict or the `dpr_message()` / `oi_no_dpr_message()` 
functions in `agent.py`.

### Support a different Excel column layout
Edit `COLUMN_ALIASES` dict — add alternative column name spellings for your
scraper output.
