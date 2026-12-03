# NuSynthTech Lab Inventory & Purchase Automation (Levels 1–4)

An end-to-end inventory, replenishment, AI-assisted request/quote structuring, and storekeeper workflow app built for **NuSynthTech** (as-of baseline date: **1-Dec-2026**).

---

## Level Reached: **Level 4 (Complete)**

- **Level 1 (`main_updated.py`)**: Cleans 6 months of messy Stock Ledger data (Jun–Nov 2026), resolves aliases, removes duplicate GRNs, reconciles GRN-vs-PO mismatches, separates expired lot balances from usable stock, flags negative stock (`REA-018`) and chronology issues (`T00196`), and identifies 8 items below reorder level.
- **Level 2 (`outputs/Task_2_Draft_Purchase_Orders.xlsx`)**: Drafts purchase orders grouped by vendor taking open POs (`PO-26-066`, `PO-26-067`, `PO-26-068`), vendor lead times, and vendor Minimum Order Values (MOQ) into account.
- **Level 3 (`src/task3.py`, `Task3_Prompts.md`)**: Deterministically parses all 15 WhatsApp messages into 19 structured request rows with human-check flags, and normalizes all 4 vendor quotes (Q1–Q4) to Rs per Item Master stock unit (ex-GST & incl-GST).
- **Level 4 (`app.py`, `src/db.py`, `src/inventory_engine.py`)**: Interactive **Streamlit + SQLite** web app built for a non-technical storekeeper and purchase approver:
  1. **Incoming Request**: Paste a messy WhatsApp message (deterministic parser splits items, converts units, resolves dates, and flags ambiguities) or use a guided form.
  2. **Live Stock Check**: Instantly checks **Book Stock**, **Expired Stock (Blocked)**, **Usable Stock**, and **Open PO Qty**.
  3. **Issue or Draft PO**: One-click material issue updates the ledger & stock immediately (with automatic post-issue reorder alerts); shortages/expired items offer one-click Draft POs with Level 3 quote hints and vendor MOQ checks.
  4. **Manager Approval**: Role switcher (`Storekeeper (Manju)` vs `Purchase Manager (Approver)`) lets the approver Approve, Hold, or Reject Draft POs.
  5. **GRN Receiving & Live Update**: Recording a Goods Received Note (GRN) against an approved/open PO updates PO status (`Partially Received` / `Closed`) and increments live Book & Usable Stock.

---

## How to Run Locally

```bash
# 1. Create/activate virtual environment (or use existing venv)
python -m venv venv
# Windows PowerShell:
.\venv\Scripts\Activate.ps1
# macOS/Linux:
# source venv/bin/activate

# 2. Install dependencies
pip install -r requirements.txt

# 3. Launch the Level 4 app
streamlit run app.py
```

The app initializes `data/inventory_app.db` automatically from `data/AI & Data Intern — 24h Build — Data Pack.xlsx` and the Level 2/3 outputs on first run. Use **Reset Demo Data** in the sidebar at any time to restore the 1-Dec-2026 baseline.

### Deploying to a Public Link (Streamlit Community Cloud)
1. Push this repository (including `app.py`, `src/`, `data/AI & Data Intern — 24h Build — Data Pack.xlsx`, `outputs/`, `requirements.txt`, `.streamlit/config.toml`) to GitHub.
2. Go to [share.streamlit.io](https://share.streamlit.io), select the repo, set main file to `app.py`, and deploy.
3. Share the generated URL (Anyone with the link can open and run it directly in the browser).

---

## Key Assumptions

- **Planning baseline date**: `1-Dec-2026` (all Level 1–3 balances, expired lot checks, and overdue POs are anchored here; live GRNs/issues performed in the app timestamp with the current action date).
- **Expired stock safety**: Expired lots (`L106` THF, `L123` NaBH4, `L128` Pd/C, `L135` Hydrazine hydrate) remain in Book Stock for auditability but are excluded from **Usable Stock** and blocked from lab issuance until disposed/written off or replenished by fresh GRNs.
- **No silent guesses**: Unlisted items (`Celite`, `CDCl3`, `Molecular sieves 4A`), missing quantities (`"same as last week"`, `"1 bottle THF"`), and `REA-018` negative stock (`-3 kg` due to `T00988` 26 kg vs 2.6 kg) remain flagged for human confirmation.
- **Vendor MOQ guard**: Draft POs below the vendor's Minimum Order Value (e.g., `V03 Rasayan` Rs 15,000, `V02 Deccan` Rs 5,000, `V01 Sai Chem` Rs 10,000) are placed in `On Hold - Check Needed` rather than silently inflating order quantities.
- **Deterministic request parsing**: Uses explicit rules and Item Master aliases rather than a stochastic LLM call, ensuring identical output on repeated runs.

---

## What Doesn't Work Yet / Limitations

- **Single-file SQLite concurrency**: Ideal for single-site stores/demo use; multi-lab concurrent writes in production should move to PostgreSQL (Level 5).
- **Authentication**: Uses a sidebar role switcher (`Storekeeper` vs `Purchase Manager`) for frictionless evaluation rather than password/SSO login.
- **Unlisted items & WhatsApp webhook**: `Celite` and `CDCl3` require adding to Item Master before issuing; WhatsApp messages are pasted into the intake box rather than pulled via live WhatsApp Business API webhook.
- **Lot-level FIFO deduction on issue**: Baseline issues lacked lot numbers, so new issues deduct from aggregate Usable Stock while newly received GRN lots and explicit expired-lot write-offs are tracked by lot.
