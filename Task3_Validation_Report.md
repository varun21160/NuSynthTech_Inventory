# Task 3 validation report

**Result: PASS — implementation complete; source ambiguities are explicitly surfaced for human review.**

## Coverage

- 15/15 source WhatsApp messages processed.
- 19 structured item/event rows generated; multi-item messages are split into item rows.
- Original quantity/unit retained separately from the converted stock-unit quantity.
- 500 g potassium carbonate -> 0.5 kg.
- 500 mL hydrazine hydrate -> 0.5 L.
- Celite and CDCl3 remain unmapped because they are absent from Item Master; their stock-unit quantities are blank rather than guessed.
- THF bottle volume and “same as last week” quantities remain blank and are flagged.
- Request #15 is represented as a cancellation event linked to request #2; request #2 is marked cancelled, not active demand.
- Missing projects, needed-by dates, ambiguous product/pack details, possible duplicate requests, and stale relative dates are flagged.
- 12 source messages appear in the human review queue; this is intentional output, not unfinished implementation.

## Quote comparison

- All 4 source quotes retained verbatim.
- 16 product quote lines normalized.
- Every normalized rate is expressed in Rs per Item Master stock unit, excluding GST; an incl-GST equivalent is also provided.
- GST-inclusive prices are divided by 1.18.
- Q2 kg-priced solvents are converted to Rs/L using Item Master density before GST removal.
- Q3 2.5 L pack prices and Q4 25 kg bag prices are divided by their stated pack quantity.
- Freight, MOQ/packaging, delivery, payment and validity terms are preserved. Freight is not allocated because the source quotes do not provide a defensible allocation basis; the workbook does not claim landed-cost comparison.

## Reproducibility test

The script was run twice against the same source workbook. The two generated workbooks were compared sheet-by-sheet and cell-by-cell, including row order. All five sheets and every cell value matched exactly.

## Workbook sheets

1. Structured Requests
2. Human Review Queue
3. Quote Comparison
4. Raw Quote Text
5. Prompts

## Important interpretation

The implementation has no outstanding coding or output-generation tasks. The human-review entries are deliberately retained because the source messages themselves omit or make information ambiguous. Filling those values without confirmation would violate the assignment's no-silent-assumptions requirement.
