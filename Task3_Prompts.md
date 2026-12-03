# Task 3 — Exact prompts / deterministic processing specifications

**Execution note:** This deliverable uses deterministic Python rules and explicit mappings. The following prompts are the written specifications used to design and validate those rules. No external LLM API is called, so there is no stochastic model output to vary between runs.

## Prompt 1 — Lab request extraction

Treat each row in Lab Requests as an immutable source message. Split multi-item messages into one item row per requested product. Extract source request number, message date, requester, original message, item code/name, original quantity and unit, quantity in Item Master stock unit, project, needed-by date and human-check flags. Use Item Master for codes and stock units only. Convert 500 g to 0.5 kg and 500 mL to 0.5 L while preserving the original quantity/unit. Never infer missing quantities, project, item code or date. Resolve tomorrow, Monday and next Thursday relative to the message date in 2026. Flag missing dates, missing quantities, unlisted items, ambiguous pack sizes, possible duplicates and cancellation messages. Preserve cancellation as an event linked to its original request; do not create a new active demand. Flag any relative date earlier than 1-Dec-2026 for confirmation.

## Prompt 2 — Vendor quote normalization

Transcribe all product lines and commercial terms from all four Vendor Quotes. Normalize each price to Rs per Item Master stock unit excluding GST. For GST-inclusive rates divide by 1.18. For Q2 kg-priced liquids whose Item Master stock unit is L, multiply Rs/kg by density in kg/L (numerically equal to g/mL), then remove GST. For a pack/bag price divide by the stated pack quantity before GST treatment. Preserve quoted packaging, MOQ, delivery, freight, payment and validity. Do not allocate freight without an explicit allocation basis. Distinguish unit-price comparison from landed-cost comparison; do not recommend a winner solely from normalized price.

## Prompt 3 — Determinism and auditability

Use fixed rules, fixed mappings, source row identifiers and stable sorting. Do not call a stochastic model, use random sampling, use current web data or invent missing fields. Preserve raw source text. The same workbook and script version must yield identical cell values and row ordering on every run. Put every unresolved interpretation into a human-review field rather than silently resolving it.
