# Task 3 — Lab Requests and Vendor Quote Normalization

## Run

From the project root:

```bash
pip install -r requirements.txt

# Default: deterministic rules only (no API key required)
python src/task3.py

# Optional: also run Claude as a second-reader cross-check (requires ANTHROPIC_API_KEY and anthropic package)
python src/task3.py --llm
```

- **Input**: `data/AI & Data Intern — 24h Build — Data Pack.xlsx` (plus `outputs/Task_1_Inventory_Analysis.xlsx` if present)
- **Output**: `outputs/Task_3_AI_Requests_and_Quote_Comparison.xlsx`

## How It Works

1. **Deterministic Rule Engine (Default & Authoritative)**:
   - **Lab Requests**: `inventory_engine.parse_whatsapp_message` reads each of the 15 WhatsApp messages, splits multi-item messages into 19 item/event rows, maps Item Master codes/aliases, converts units (`500 g` -> `0.5 kg`, `500 mL` -> `0.5 L`), resolves relative dates (`tomorrow`, `Monday`, `next Thursday`, explicit dates) against the message date, and flags ambiguities for human review.
   - **Vendor Quotes**: `parse_quote` parses all 4 raw vendor quotes (`Q1`–`Q4`) using regular expressions, normalizes all 16 product lines to Rs per Item Master stock unit **ex-GST** (dividing GST-inclusive quotes by `1.18`, converting kg-priced liquids via Item Master density, and dividing pack/bag prices by stated pack size), and computes landed cost at the Item Master reorder quantity.
2. **Optional LLM Second Reader (`--llm`)**:
   - When `--llm` is passed, `src/task3.py` calls Claude (`ANTHROPIC_MODEL`, default `claude-sonnet-5-5`) at `temperature=0` to read each message independently.
   - Any disagreement between the LLM reading and the deterministic rule output is added to the **Human Review Queue**; **the LLM never overrides the deterministic rule output**.
3. **Caching & Repeatability**:
   - Default runs are 100% deterministic Python code.
   - Optional `--llm` responses are cached on disk under `outputs/llm_cache/` keyed by SHA-256 of `(model, prompt, message)`, so re-runs read from cache and produce identical output.

## Workbook Sheets

Default execution writes **6 sheets**:
- **Structured Requests** — 19 item/event rows from 15 WhatsApp messages with original quantity/unit, stock-unit quantity, project, needed-by date, status, and human-check flags.
- **Human Review Queue** — 13 flagged items/messages requiring human confirmation (missing project/date/quantity, unlisted `Celite`/`CDCl3`, ambiguous `1 bottle THF` / `10 g ampoules`, duplicate `#8`, cancellation `#2`/`#15`, and any `--llm` disagreements).
- **Quote Comparison** — 16 normalized quote lines from `Q1`–`Q4` (ex-GST and incl-GST Rs per stock unit, MOQ, freight, lead time, payment terms, and landed cost at reorder qty).
- **Raw Quote Text** — all four original quote texts retained verbatim.
- **Prompts** — exact system prompts (used when `--llm` is enabled) and determinism specification.
- **Assumptions** — explicit assumptions covering AI use, quote parsing, normalization, landed-cost basis, freight treatment, and unpriced terms.

Optional `--llm` execution adds a **7th sheet**:
- **AI Cross-check** — independent Claude second-reader comparison against the deterministic rule output (`Agree` vs disagreements routed to Human Review Queue).

## Assumptions & Validation Checks

- Planning/as-of date: **1-Dec-2026**; relative dates earlier than `1-Dec-2026` are flagged for confirmation.
- Unlisted items (`Celite`, `CDCl3`) and missing/ambiguous quantities (`"same as last week"`, `"1 bottle THF"`) are left blank and flagged rather than guessed.
- Built-in regression assertions (`EXPECTED_REQUESTS` for all 15 messages -> 19 rows, `check_quotes` for all 16 quote lines) run automatically on every execution and print `Regression checks: PASS`.
