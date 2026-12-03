# Task 3 — Lab Requests and Vendor Quote Normalization

## Run

From the project root, install dependencies and run:

```bash
pip install -r requirements.txt
python src/task3.py
```

Input: `data/AI & Data Intern — 24h Build — Data Pack.xlsx`  
Output: `outputs/Task_3_AI_Requests_and_Quote_Comparison.xlsx`

## Workbook sheets

- **Structured Requests** — one row per requested item/event, original message, source quantity/unit, stock-unit quantity, project, needed-by date and review flags.
- **Human Review Queue** — unresolved/missing details grouped by source message.
- **Quote Comparison** — all 16 quoted product lines normalized to Rs per Item Master stock unit excluding GST, with tax-inclusive equivalent and commercial terms.
- **Raw Quote Text** — all four original quote texts retained verbatim.
- **Prompts** — exact extraction, normalization and reproducibility specifications.

## Determinism

The implementation uses fixed Python rules and mappings, not an external generative AI call. Date parsing, unit conversions, source mappings and quote calculations are explicit. Regression assertions check the known date conversions, source coverage, key quantity conversions, cancellation linkage and quote-line count. Re-running the same script against the same source workbook produces the same cell values and row order.

## Assumptions and limitations

- Planning/as-of date: **1-Dec-2026**.
- All Lab Requests timestamps are November 2026, as provided in the source sheet.
- “Tomorrow”, “Monday” and “next Thursday” are resolved relative to the message date. A resolved date before 1-Dec-2026 is flagged as potentially stale/outstanding, not silently discarded.
- 500 g is converted to 0.5 kg; 500 mL is converted to 0.5 L. Original quantity and unit remain in separate columns.
- Celite and CDCl3 are not in Item Master. Their item codes/stock units are left unassigned and flagged.
- “1 bottle THF” has no bottle size; quantity in litres is blank and flagged.
- “Same as last week” has no prior-week quantities in the provided workbook; quantities remain blank and flagged.
- Request #15 is a cancellation linked to request #2. Both source messages remain visible for audit; request #2 is marked cancelled by #15.
- Request #8 may duplicate/reconfirm request #1; it is not automatically merged.
- Missing project/date/quantity fields are left blank and appear in the Human Review Queue.
- Q2 rates are per kg while Item Master liquid solvents are stocked in L. Density converts the rate to Rs/L; quoted 200 L drum MOQ is preserved. Density-based price conversion assumes the Item Master density applies to the quoted product grade/temperature.
- Q3 pack rates are divided by 2.5 L; Q4 bag rates are divided by 25 kg. GST is normalized to ex-GST using 18% where quotes say inclusive.
- Freight is not allocated because the quotes do not supply a defensible per-item allocation basis. Therefore the comparison is normalized unit price, **not landed cost**. MOQ, freight, delivery and payment terms remain visible.
- A prompt/specification sheet is supplied, but no external AI model is invoked. The processing is deterministic Python to guarantee repeatability and auditability.

## Validation

The script asserts 15 source messages, all four quotes, 16 normalized quote lines, the 500 g and 500 mL conversions, request #2 cancellation linkage, and the relative-date examples. It prints a PASS status when these checks succeed.
