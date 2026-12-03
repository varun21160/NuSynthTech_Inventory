# NuSynthTech Lab Inventory & Purchase Automation

An inventory, replenishment, request-intake, vendor-quote comparison, and storekeeper workflow prototype built for the NuSynthTech 24-hour build assignment.

**Planning baseline:** 1-Dec-2026  
**Implemented application level:** Level 4  
**Level 5 deliverable:** Integration strategy and three-month roadmap documented; enterprise-wide integrations are proposed, not yet implemented.

## Project overview

The project turns fragmented inventory and purchasing data into a traceable workflow for stores, purchase, and R&D teams.

| Assignment level | Deliverable | Status |
|---|---|---|
| Level 1 — Inventory baseline | Cleaned stock ledger, stock position, reorder analysis, and data-quality flags | Complete |
| Level 2 — Purchase planning | Vendor-wise draft purchase orders considering open POs, lead times, and MOQ constraints | Complete |
| Level 3 — Request and quote structuring | Structured WhatsApp requests, normalized vendor-quote comparison, human-review flags, and documented prompts | Complete |
| Level 4 — Storekeeper workflow | Streamlit application for request intake, stock checks, issue/draft PO, approval, and GRN receiving | Complete |
| Level 5 — Bigger picture | One-page integration strategy covering connected data, months 1–3, and key risks | Strategy documented; future integrations not implemented |

## Level 4 application workflow

1. **Request intake:** Paste a WhatsApp-style request or enter material details through the guided form.
2. **Stock check:** View book stock, expired/blocked stock, usable stock, and open purchase-order quantity.
3. **Issue or draft purchase order:** Issue available usable stock or create a draft PO when a shortage exists. Reorder and MOQ checks are applied.
4. **Manager review:** The demo role selector distinguishes the storekeeper and purchase approver. Draft POs can be approved, held, or rejected.
5. **Goods receipt:** Record a GRN against an eligible PO and update the PO status and stock position.

The application is a working prototype. The role selector is not production authentication, and SQLite is intended for a single-site demonstration rather than concurrent multi-site production use.

## Repository structure

```text
.
├── app.py
├── main_updated.py
├── src/
│   ├── db.py
│   ├── inventory_engine.py
│   └── task3.py
├── data/
│   └── AI & Data Intern — 24h Build — Data Pack.xlsx
├── outputs/
├── Level_5_Strategy.md
├── README_Task3.md
├── Task3_Prompts.md
├── Task3_Validation_Report.md
└── requirements.txt
```

## Run locally

### 1. Clone the repository

```bash
git clone https://github.com/varun21160/NuSynthTech_Inventory.git
cd NuSynthTech_Inventory
```

### 2. Create and activate a virtual environment

**Windows PowerShell**

```powershell
python -m venv venv
.\venv\Scripts\Activate.ps1
```

**macOS / Linux**

```bash
python3 -m venv venv
source venv/bin/activate
```

### 3. Install dependencies

```bash
python -m pip install -r requirements.txt
```

### 4. Start the application

```bash
streamlit run app.py
```

Open the local URL printed by Streamlit, usually `http://localhost:8501`.

On first launch, the application initializes its SQLite database using the source workbook and available generated analysis outputs. Use **Reset Demo Data** when you need to restore the demonstration baseline. Resetting demo data should be treated as destructive to changes made during that demo session.

## Level 1–3 outputs and data handling

- **Level 1:** Inventory balances, reorder analysis, and data-quality findings are generated from the stock ledger and item/vendor masters.
- **Level 2:** Draft purchase recommendations are grouped by vendor and consider existing open PO quantities, supplier lead times, and MOQ constraints.
- **Level 3:** The request parser uses deterministic rules and item aliases rather than a live generative-AI call. It preserves source details, converts recognized quantities to stock units, and flags ambiguous or incomplete requests for human review.
- **Quote comparison:** Vendor quote lines are normalized to a common item/stock-unit basis where the source data supports conversion. GST treatment, pack size, MOQ, freight, delivery terms, payment terms, and quote validity must still be considered before selecting a supplier. A normalized unit rate is not automatically a landed-cost comparison.

See `README_Task3.md`, `Task3_Prompts.md`, and `Task3_Validation_Report.md` for the Level 3 method, prompts/specification, and validation notes.

## Key assumptions and controls

- The analytical baseline date is **1-Dec-2026**. New app transactions are timestamped when the user performs the action.
- Expired chemical lots remain visible in book stock for auditability but are excluded from usable stock and must not be issued to a lab.
- Ambiguous quantities, missing dates, unknown material names, possible aliases, stock discrepancies, and cancellation messages require human review. The parser must not silently invent missing information.
- A request mentioning an item absent from the Item Master cannot be fulfilled safely until the master data is updated and the item is confirmed.
- Open PO quantities are considered during replenishment planning to reduce duplicate ordering.
- Draft POs below supplier MOQ/MOV constraints are flagged for review rather than silently increasing the requested quantity.
- The quote comparison is a normalized comparison where possible, not a final supplier award or landed-cost decision.

## Known limitations

- **Database:** SQLite is suitable for this prototype and single-site demonstration. Production multi-user use should move to a managed database such as PostgreSQL with backups, migrations, and concurrency controls.
- **Authentication and authorization:** The role selector is for demonstration only. Production use requires real authentication, role-based permissions, and an auditable approval trail.
- **Integrations:** WhatsApp messages are pasted into the app; there is no live WhatsApp Business API integration. ERP, logistics, and partner-manufacturing integrations are not implemented.
- **Master data:** Unlisted or ambiguous materials need authorized Item Master updates before operational use.
- **Inventory costing and traceability:** The prototype does not replace a validated ERP inventory subledger. Lot-level allocation, valuation, and regulated chemical controls require further design and testing.
- **Supplier comparison:** Freight, taxes, pack sizes, MOQs, payment terms, delivery commitments, and quote validity can change the commercial decision. Verify current supplier terms before placing an order.
- **Forecasting:** No autonomous purchasing or predictive replenishment decision is enabled. Human approval remains necessary.

## Level 5 — Integration roadmap

`Level_5_Strategy.md` describes how the prototype could become part of a shared operations-intelligence layer connecting stores, purchasing, R&D projects, logistics, and partner manufacturing.

- **Month 1 — Reliable foundation:** Standardize item, vendor, project, unit, and batch identifiers; centralize inventory, GRN, and PO data; establish access controls and audit history; publish stock, expiry, reorder, and open-PO visibility.
- **Month 2 — Connected request-to-procurement workflow:** Link R&D material requests to projects; automate stock checks and draft PO preparation; compare normalized quotes and supplier lead times; add approval, delivery, GRN, and project-consumption visibility.
- **Month 3 — Extended operations visibility:** Connect logistics and partner-manufacturing updates through APIs or controlled data uploads; track dispatch, receipt, consumption, rejection, and returns; introduce delay alerts, traceability, and carefully validated demand indicators.

These are proposed next steps, not features claimed as currently deployed. Data quality, access control, supplier/partner data delays, and safe handling of expired or restricted materials are key rollout risks.

## Deployment

The app can be deployed using [Streamlit Community Cloud](https://share.streamlit.io/):

1. Sign in to Streamlit Community Cloud and connect the GitHub repository.
2. Select the repository's `main` branch and set `app.py` as the main file.
3. Configure any required secrets, then deploy.
4. Add the generated public application URL here after deployment succeeds.

**Live application:** https://nusynthtechinventory-prjwfr4y7cxskdp2y8ctox.streamlit.app/

Do not treat the GitHub repository URL as the live application URL.

## Safety and intended use

This repository is an assignment prototype, not a production procurement, laboratory-safety, or regulatory system. Verify stock, item identity, units, expiry, supplier terms, and approvals before any real material issue or purchase. Human review is required wherever the source data is ambiguous or the application raises a warning.
