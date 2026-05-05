"""
generate_test_excel.py
======================
Generates a synthetic tickets.xlsx with 4 sheets (one per test scenario)
so you can validate the agent logic without a real Océane export.

Usage:
    python generate_test_excel.py
    python agent.py --excel tickets_test.xlsx
"""

from datetime import datetime, timedelta
import pandas as pd
from openpyxl import load_workbook

def make_row(date: datetime, eds: str, auteur: str, commentaire: str, type_="Interne") -> dict:
    return {
        "Date": date.strftime("%d/%m/%Y %H:%M:%S"),
        "Type": type_,
        "Auteur": auteur,
        "EDS / Intervenant": eds,
        "Commentaire": commentaire,
    }

now = datetime.now()

# ---------------------------------------------------------------------------
# Ticket 1 — SNOSU8, OI >15j, pas de DPR → Motif 9
# ---------------------------------------------------------------------------
sheet1 = [
    make_row(now - timedelta(days=18), "SNOSU8",  "AGIR",    "#INFO AGIR# Ticket supporté 2404X54737 créé. Ref tiers OI : 20240417T0663"),
    make_row(now - timedelta(days=18), "SNOSU8",  "GOELAND", "Activation OI reçue. Ref tiers : 20240417T0663"),
    make_row(now - timedelta(days=7),  "SNOSU8",  "AGIR",    "#Commentaire-sortant-OI# Pouvez-vous nous communiquer une DPR ?"),
    make_row(now - timedelta(days=6),  "SNOSU8",  "GPC",     "Dernier retour OI sans DPR. Attente réponse."),
]

# ---------------------------------------------------------------------------
# Ticket 2 — PRITP1 > 3j sans action → Motif 6
# ---------------------------------------------------------------------------
sheet2 = [
    make_row(now - timedelta(days=5),  "PRITP1",  "AGIR",    "ROI planifiée. Technicien sous 48h. Ref tiers : SFR-2304-00188"),
    make_row(now - timedelta(days=5),  "PRITP1",  "GPC",     "DI 2304X00122 Intervention prévue le 10/04/2024"),
    make_row(now - timedelta(days=4),  "PRITP1",  "PRITP1",  "Prise en charge du ticket"),
    # No action since 4 days → last_action_days = 4 ≥ 3
]

# ---------------------------------------------------------------------------
# Ticket 3 — SNOSU8, DPR dépassée > 3j → Motif 9 (DPR message)
# ---------------------------------------------------------------------------
dpr_date = (now - timedelta(days=5)).strftime("%d/%m/%Y")
sheet3 = [
    make_row(now - timedelta(days=22), "SNOSU8",  "AGIR",    f"Ref tiers OI : FREE-88210-TK. Activation OI il y a 22j."),
    make_row(now - timedelta(days=10), "GOELAND", "GOELAND", f"INFO : DPR communiquée par l'OI : {dpr_date}"),
    make_row(now - timedelta(days=6),  "SNOSU8",  "AGIR",    f"#INFO AGIR# DPR reçue : {dpr_date}. En attente rétablissement."),
    make_row(now - timedelta(days=5),  "SNOSU8",  "GPC",     "Pas de retour OI depuis la DPR."),
]

# ---------------------------------------------------------------------------
# Ticket 4 — SNOSU8, pas de ref tiers > 2j → Motif 8 sous-cas 2
# ---------------------------------------------------------------------------
sheet4 = [
    make_row(now - timedelta(days=3),  "SNOSU8",  "AGIR",    "Ticket supporté 2405X12233 créé. Ref tiers : en attente"),
    make_row(now - timedelta(days=3),  "SNOSU8",  "AGIR",    "#INFO AGIR# OI activé. Attente ref tiers."),
    make_row(now - timedelta(days=2),  "SNOSU8",  "GPC",     "Pas de ref tiers reçue à ce jour."),
]

sheets = {
    "INC-2303Z39991": pd.DataFrame(sheet1),
    "INC-2304A12044": pd.DataFrame(sheet2),
    "INC-2304B88210": pd.DataFrame(sheet3),
    "INC-2305C00144": pd.DataFrame(sheet4),
}

output = "tickets_test.xlsx"
with pd.ExcelWriter(output, engine="openpyxl") as writer:
    for name, df in sheets.items():
        df.to_excel(writer, sheet_name=name, index=False)

print(f"✅ Fichier généré: {output} ({len(sheets)} feuilles)")
print("   Lancer: python agent.py --excel tickets_test.xlsx")
