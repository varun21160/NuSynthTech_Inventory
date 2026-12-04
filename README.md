# NuSynthTech Inventory & Purchase Workflow

**Live app:** https://nusynthtechinventory-prjwfr4y7cxskdp2y8ctox.streamlit.app/  
**GitHub:** https://github.com/varun21160/NuSynthTech_Inventory  
**Planning baseline:** 1-Dec-2026

## What was built

A Streamlit prototype connecting inventory visibility, lab material requests, and purchase workflows.

| Level | Deliverable | Status |
|---|---|---|
| 1 — Inventory | Stock position, reorder analysis, expiry visibility, and data-quality log | Complete |
| 2 — Purchase | Vendor-wise draft POs considering open POs, lead times, and MOQ/MOV | Complete |
| 3 — Requests & quotes | Structured WhatsApp requests, normalized quote comparison, review flags, repeatability checks | Complete |
| 4 — Storekeeper workflow | Request intake, stock check, issue/draft PO, approval, and GRN receiving | Complete |
| 5 — Strategy | One-page integration roadmap for stores, purchase, R&D, logistics, and partner manufacturing | Strategy documented; future integrations proposed |

## Run locally

```bash
git clone https://github.com/varun21160/NuSynthTech_Inventory.git
cd NuSynthTech_Inventory
python -m venv .venv
# Windows: .venv\Scripts\activate
# macOS/Linux: source .venv/bin/activate
python -m pip install -r requirements.txt
streamlit run app.py
```

Open the local URL printed by Streamlit (normally `http://localhost:8501`). The original assignment workbook is supplied separately; place it in the expected local data path when running locally. **Do not commit or publicly upload the source workbook, raw messages/quotes, or data-bearing generated workbooks.** For a public deployment, use a sanitized synthetic/demo dataset only.

## Assumptions and controls

- Inventory calculations use **1-Dec-2026** as the baseline.
- Expired lots remain visible in book stock but are excluded from usable stock.
- Duplicate GRNs are treated as duplicates pending confirmation.
- DCM PO-26-019: 50 L was used provisionally against a 500 L GRN entry; the mismatch remains flagged.
- Silica gel T00988 remains at the recorded 26 kg issue, producing negative stock; confirmation is required.
- Open POs are considered before recommending new orders. MOQ/MOV shortfalls and ambiguous requests are held for review.
- Quote rates are normalized to stock units and tax basis where possible; this is not a landed-cost supplier award.

## Limitations

The role selector is a demo control, not secure authentication. SQLite is for a prototype, not concurrent multi-site operations. WhatsApp, ERP, logistics, and partner-manufacturing APIs are not connected. Ambiguous requests, master-data gaps, expired chemicals, and stock discrepancies require authorized human confirmation. No autonomous purchasing is enabled.

## AI tool disclosure

**Antigravity** assisted with Streamlit application development (Level 4). **Claude** assisted with analysis and implementation reasoning for Levels 1, 2, 3, and 5. Task 3's documented prompts are in `Task3_Prompts.md`; the fuller disclosure is in `AI_Usage_and_Prompts.md`.

## Documentation

- [Task1_Data_Quality_Log.md](Task1_Data_Quality_Log.md) — Detailed review of all Task 1 inventory data-quality issues, cleaning actions, expired/negative stock treatment, and open business questions.
- [Task2_Purchase_Recommendation_Review.md](Task2_Purchase_Recommendation_Review.md) — Review of Task 2 draft purchase orders, open PO follow-ups, vendor MOQ/MOV holds, lead-time assumptions, and item-level order decisions.
- [README_Task3.md](README_Task3.md) — Documentation of Task 3's deterministic WhatsApp request parser, vendor quote normalization, and optional `--llm` second-reader cross-check.
