# AI Tool Usage & Prompt Disclosure — NuSynthTech Assignment

## 1. Tools used

| Tool | Workstream | How it was used |
|---|---|---|
| **Antigravity** | Level 4 — Streamlit application | Assisted with application development, UI/workflow implementation, and iterative debugging of the Streamlit prototype. |
| **Claude** | Levels 1, 2, 3, and 5 | Assisted with analytical reasoning, data-cleaning logic, purchase-planning decisions, request/quote structuring, and the Level 5 integration strategy. |

AI assistance was used openly. Outputs were reviewed and adjusted against the supplied workbook, business rules, and assignment requirements. Human-review flags were retained where the source data was ambiguous.

## 2. Task 3 documented prompts

The following are the documented prompts included in `Task3_Prompts.md` and in the Task 3 workbook's Prompts sheet.

### Prompt 1 — Lab request extraction

> You are a deterministic procurement data extractor. Read each Lab Requests message. Extract one row per requested item with request number, message date, requester, item code/name, quantity, source unit, quantity in Item Master stock unit, project (RD-101 to RD-104), needed-by date and human-check flags. Use only Item Master mappings. Convert g to kg, mL to L, and other units only when an explicit conversion is supported. Do not invent missing quantities, projects, item codes or dates. Resolve tomorrow/weekday phrases relative to the message date in 2026. Mark vague references such as 'same as last week', bottle without size, unlisted products, possible duplicate requests and cancellations for human review. Preserve original message. Same input must yield identical rows.

### Prompt 2 — Vendor quote normalization

> You are a deterministic vendor quote normalizer. Transcribe each product, vendor, quoted rate, quoted unit, tax basis, pack size/MOQ, lead time, freight, payment terms and validity. Normalize each rate to Rs per Item Master stock unit excluding GST. If a quote is GST-inclusive, divide by 1.18. If quoted per pack or bag, divide by stated pack quantity first. If quoted per kg for an L-stocked solvent, multiply by Item Master density (kg/L) before GST normalization. Do not allocate freight when the quote does not provide an allocation basis. Flag assumptions, unmatched items, different MOQ/packing, and missing terms. Never claim a lowest landed cost when freight/MOQ differ.

### Prompt 3 — Reproducibility

> Use explicit rules and fixed mappings only. Do not use random sampling, temperature-based generation, current web data or unstated assumptions. Preserve source row IDs and source text. Re-running against the same workbook must produce identical output values and row ordering.

## 3. Task-level prompt summaries for the other workstreams

The following are concise summaries of the instructions used to guide the work. They are not represented as verbatim exports of every conversation.

### Claude — Level 1: Inventory analysis

> Analyze the supplied inventory workbook using 1-Dec-2026 as the reporting date. Calculate stock by Item Master code and stock unit from the transaction ledger. Apply only supported unit/density conversions, account for duplicate GRNs and open transactions, identify below-reorder items, and separately identify expired lots. Do not silently correct source data. Produce a cleaning log with transaction ID, issue, action, assumption, and question for the company. Preserve negative stock and discrepancies as visible exceptions.

### Claude — Level 2: Purchase planning

> Prepare vendor-wise draft purchase recommendations from the verified stock position. Calculate usable stock separately from expired stock, subtract valid open PO quantities before recommending duplicate orders, and use Item Master reorder quantities and vendor lead times/MOQ/MOV. Show item, quantity, rate, indicative delivery date, and vendor grouping. Hold recommendations where a discrepancy or minimum-order constraint requires confirmation. Explain the reason for every order, hold, or follow-up.

### Claude — Level 5: Integration strategy

> Write a one-page proposal showing how the inventory/request workflow could connect stores, purchasing, R&D project tracking, logistics, and partner manufacturing into a shared operations-intelligence layer. Identify the data entities and common identifiers, define a practical month 1, month 2, and month 3 roadmap, and explain implementation risks with mitigations. Clearly separate the existing prototype from proposed future integrations.

### Antigravity — Level 4: Streamlit application

> Build a usable Streamlit storekeeper workflow around the inventory and procurement logic. Support material request intake, item/stock checks, usable versus expired stock, issue when stock is available, draft PO creation for shortages, approval/review, and goods receipt updates. Keep the interface understandable to a nontechnical storekeeper, preserve validation warnings, and do not silently approve or purchase materials when required data is missing.

## 4. Deterministic vs. optional LLM execution note

Task 3's default execution (`python src/task3.py`) is **100% rule-based and deterministic**; it does not call a live LLM at runtime. An optional `--llm` flag (`python src/task3.py --llm`) enables a Claude second-reader cross-check at `temperature=0` with disk caching under `outputs/llm_cache/` (keyed by SHA-256 of model, prompt, and message) so re-runs remain identical; any disagreement is surfaced in the Human Review Queue and the LLM never overrides the deterministic rules. Built-in regression assertions (`check_expected` for 15 messages / 19 rows and `check_quotes` for 16 normalized quote lines) run on every execution and print `Regression checks: PASS`.

## 5. Chat export note

This document records tool attribution and the principal task prompts. It is **not** a substitute for raw chat exports. If the submission form specifically expects chat transcripts, attach the original Claude and Antigravity conversation exports/screenshots from those tools as separate files. Do not label these reconstructed task summaries as verbatim chat history.
