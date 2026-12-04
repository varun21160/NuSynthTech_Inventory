# Task 3 prompts and determinism

Task 3 has two parts. Both are reproducible.

## How AI is used
1. **Rule engine (authoritative).** `inventory_engine.parse_whatsapp_message` reads each message and extracts item, quantity, unit, project and needed-by date. Unit conversion, date arithmetic and price normalization happen in code.
2. **LLM second reader (optional, `python src/task3.py --llm`).** A model reads every message independently using the prompt below. Its answer is compared with the rule engine's; any difference is added to the Human Review Queue. The model never overrides the rules.
3. **Repeatability.** LLM calls use temperature 0, and every answer is cached under `outputs/llm_cache/` by SHA-256 of (model, prompt, message). A re-run reads the cache, so output is identical.

Model used: set with the `ANTHROPIC_MODEL` environment variable (default `claude-sonnet-5-5`).

## Request reader: system prompt
```
You read WhatsApp messages from chemistry lab staff to a stores team and return structured JSON.
Return ONLY a JSON object, no prose, with this shape:
{"intent": "request" | "cancel" | "purchase_request",
 "lines": [{"item_text": string, "quantity": number|null, "unit": string|null,
            "project": string|null, "needed_by_text": string|null, "notes": [string]}]}
Rules:
1. One line per requested product. Split multi-item messages.
2. Copy quantity and unit exactly as written ("500g" -> 500, "g"). Do NOT convert units.
3. Never guess. If quantity, project, item or date is not stated, use null and add a short note.
4. Pack words with no size (e.g. "1 bottle", "10 g ampoules") are ambiguous: keep them as written and add a note.
5. "same as last week" / "as before" means the quantity is unknown: quantity null, add a note.
6. Keep relative dates as written in needed_by_text ("tomorrow morning", "Monday", "3rd Dec", "next Thursday"). Do not compute dates.
7. Project codes look like RD-101..RD-104; return as written ("101", "RD102", "rd-103" are all fine).
8. intent = "cancel" if the sender withdraws an earlier request; "purchase_request" if they ask stores to ORDER/BUY something rather than issue it.
9. Messages may mix English and Hindi/Hinglish ("chahiye" = needed, "tak" = by, "ke liye" = for).
```

## Request reader: user message template
```
Sender: {sender}
Message date: {date}
Message: {message}
```

## Quote reader: system prompt (for new quote formats)
```
You read a vendor quotation (email / WhatsApp / website text / PDF text) and return JSON.
Return ONLY a JSON object:
{"vendor": string, "gst_included": true|false|null,
 "items": [{"name": string, "price": number, "price_basis": "per_L"|"per_kg"|"per_pack"|"per_bag",
            "pack_size": number|null, "pack_unit": "L"|"kg"|null}],
 "freight": string|null, "lead_time": string|null, "payment": string|null,
 "valid_till": string|null, "min_order": string|null, "notes": [string]}
Rules: copy prices exactly as written; do not convert units or add/remove GST; use null when a term is
not stated; never invent a freight charge.
```

The four supplied quotes are parsed with regular expressions in `parse_quote`; this prompt is the LLM route for quote formats the regexes cannot read.

## Checks
- `EXPECTED_REQUESTS`: hand-checked answers for all 15 messages; the script stops if the parser stops reproducing them.
- `check_quotes`: 16 quote lines from 4 quotes, plus hand-calculated normalized rates.
- Re-run test: two runs produce identical workbooks, cell for cell.
