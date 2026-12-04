"""Task 3: structure messy WhatsApp requests and normalize vendor quotes.

Run from the project root:
    python src/task3.py            # deterministic rules only (default, no API key needed)
    python src/task3.py --llm      # also asks an LLM (temperature 0, cached) to read every
                                   # message independently and cross-checks it against the rules

HOW IT WORKS
  * The rule engine (inventory_engine.parse_whatsapp_message) READS THE MESSAGE TEXT and extracts
    item, quantity, unit, project and needed-by date. This is the same parser the Streamlit app
    uses for new requests, so there is one source of truth.
  * Unit conversion, date arithmetic and price normalization are done in code, never by an LLM.
  * The optional LLM pass is a SECOND READER. Its answers are cached on disk by a hash of
    (model + prompt + message), so a re-run gives identical output. Any disagreement with the
    rules goes to the human review queue; the LLM never overrides the rules.
  * Quotes are parsed from the raw quote text with regular expressions, then normalized to
    Rs per Item Master stock unit, ex-GST, with a landed cost at the Item Master reorder quantity.
  * Hand-checked expected answers (EXPECTED_REQUESTS) act as a regression test: the script stops
    if the parser stops reproducing them.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
import re
import sys
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

sys.path.insert(0, str(Path(__file__).resolve().parent))
import inventory_engine as ie  # noqa: E402  (rule parser, aliases, unit conversion)

BASE_DIR = Path(__file__).resolve().parents[1]
DATA_FILE = BASE_DIR / "data" / "AI & Data Intern — 24h Build — Data Pack.xlsx"
TASK1_FILE = BASE_DIR / "outputs" / "Task_1_Inventory_Analysis.xlsx"
OUTPUT_DIR = BASE_DIR / "outputs"
CACHE_DIR = OUTPUT_DIR / "llm_cache"
OUTPUT_FILE = OUTPUT_DIR / "Task_3_AI_Requests_and_Quote_Comparison.xlsx"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

AS_OF = pd.Timestamp("2026-12-01")
GST = 0.18
LLM_MODEL = os.environ.get("ANTHROPIC_MODEL", "claude-sonnet-5-5")

# ---------------------------------------------------------------------------
# Prompts (exactly what is sent when --llm is used; also written to the Prompts sheet)
# ---------------------------------------------------------------------------
REQUEST_SYSTEM_PROMPT = """You read WhatsApp messages from chemistry lab staff to a stores team and return structured JSON.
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
"""
REQUEST_USER_TEMPLATE = "Sender: {sender}\nMessage date: {date}\nMessage: {message}"

QUOTE_SYSTEM_PROMPT = """You read a vendor quotation (email / WhatsApp / website text / PDF text) and return JSON.
Return ONLY a JSON object:
{"vendor": string, "gst_included": true|false|null,
 "items": [{"name": string, "price": number, "price_basis": "per_L"|"per_kg"|"per_pack"|"per_bag",
            "pack_size": number|null, "pack_unit": "L"|"kg"|null}],
 "freight": string|null, "lead_time": string|null, "payment": string|null,
 "valid_till": string|null, "min_order": string|null, "notes": [string]}
Rules: copy prices exactly as written; do not convert units or add/remove GST; use null when a term is
not stated; never invent a freight charge.
"""

# ---------------------------------------------------------------------------
# Hand-checked expected results: (item code, qty as written, unit as written, qty in stock unit, project)
# The parser must reproduce these. If it does not, the script stops.
# ---------------------------------------------------------------------------
EXPECTED_REQUESTS = {
    1: [("SOL-001", 2, "L", 2, "RD-101"), ("REA-001", 500, "g", 0.5, "RD-101")],
    2: [("SOL-006", 1, "bottle", None, "RD-103")],
    3: [(None, 5, "kg", None, "RD-102")],
    4: [("CON-001", 2, "box", 2, None), ("CON-002", 1, "box", 1, None)],
    5: [("SOL-002", None, None, None, "RD-104"), ("SOL-004", None, None, None, "RD-104")],
    6: [("REA-018", 25, "kg", 25, "RD-102")],
    7: [("REA-013", 50, "g", 50, "RD-101")],
    8: [("SOL-001", 2, "L", 2, "RD-101"), ("REA-001", 0.5, "kg", 0.5, "RD-101")],
    9: [("SOL-009", 4, "L", 4, None)],
    10: [("REA-010", 1, "L", 1, "RD-103")],
    11: [("CON-003", 2, "pack", 2, None)],
    12: [(None, 10, "g ampoules", None, None)],
    13: [("SOL-005", 20, "L", 20, "RD-104")],
    14: [("REA-020", 500, "mL", 0.5, "RD-102")],
    15: [("SOL-006", None, None, None, "RD-103")],
}


# ===========================================================================
# PART A: LAB REQUESTS
# ===========================================================================
def parse_message_date(value) -> pd.Timestamp:
    """'28-Nov 09:12' -> 2026-11-28 (all source messages are Nov 2026)."""
    day = int(str(value).split()[0].split("-")[0])
    return pd.Timestamp(year=2026, month=11, day=day)


def is_next_weekday_ambiguous(message: str, msg_date: pd.Timestamp) -> tuple[bool, str | None]:
    """'next Thursday' sent early in the week could mean this week's or next week's Thursday."""
    m = re.search(r"\bnext\s+(monday|tuesday|wednesday|thursday|friday|saturday|sunday)\b", message.lower())
    if not m:
        return False, None
    wd = ["monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday"].index(m.group(1))
    coming = msg_date + pd.Timedelta(days=(wd - msg_date.dayofweek) % 7 or 7)
    if coming.isocalendar()[1] == msg_date.isocalendar()[1]:  # same calendar week -> ambiguous
        later = coming + pd.Timedelta(days=7)
        return True, (f"'next {m.group(1).title()}' is ambiguous: {coming.strftime('%d-%b-%Y')} (this week) "
                      f"or {later.strftime('%d-%b-%Y')} (next week); earlier date used until confirmed")
    return False, None


def load_usable_stock() -> dict[str, float]:
    """Usable stock from the Task 1 workbook, if present (used only for an informational column)."""
    if not TASK1_FILE.exists():
        return {}
    try:
        df = pd.read_excel(TASK1_FILE, sheet_name="Stock")
        return dict(zip(df["Item Code"], df["Usable Stock"]))
    except Exception:  # missing sheet/column: skip quietly, it is only informational
        return {}


def build_requests(req_src: pd.DataFrame, items_by_code: dict) -> pd.DataFrame:
    usable = load_usable_stock()
    rows: list[dict] = []
    for _, src in req_src.iterrows():
        n = int(src["#"])
        msg_dt = parse_message_date(src["Time"])
        sender, text = str(src["From"]), str(src["Message"])
        ambiguous, amb_note = is_next_weekday_ambiguous(text, msg_dt)
        purchase = bool(re.search(r"\b(pls\s+)?(order|purchase|buy)\b", text.lower())) and "cancel" not in text.lower()
        for p in ie.parse_whatsapp_message(text, msg_dt, items_by_code, as_of_date=AS_OF):
            flags = list(p.human_check_flags)
            basis = p.needed_by_basis
            if ambiguous and p.needed_by_date:
                flags.append(amb_note)
                basis += " (ambiguous - see flags)"
            if purchase and p.request_status == "Active":
                flags.append("Wording asks stores to ORDER, i.e. a purchase request, not an issue from stock")
            rtype = ("Cancellation" if p.request_status == "Cancellation"
                     else "Purchase request" if purchase else "Issue request")
            need = pd.Timestamp(p.needed_by_date) if p.needed_by_date else pd.NaT
            stock_note = ""
            if p.item_code and p.stock_unit_qty is not None and rtype == "Issue request" and p.item_code in usable:
                u = float(usable[p.item_code])
                stock_note = (f"OK: {u:g} {p.stock_unit} usable" if u >= p.stock_unit_qty
                              else f"SHORT: requested {p.stock_unit_qty:g}, usable {u:g} {p.stock_unit}")
            rows.append({
                "Source Request #": n, "Message Date": msg_dt, "Requester": sender, "Original Message": text,
                "Item Code": p.item_code, "Item Name": p.item_name,
                "Requested Quantity (original)": p.requested_qty, "Original Unit": p.original_unit,
                "Quantity in Stock Unit": p.stock_unit_qty, "Stock Unit": p.stock_unit,
                "Project": p.project, "Needed-by Date": need, "Needed-by Basis": basis,
                "Request Status": "Active" if p.request_status == "Active" else p.request_status,
                "Human Check Required": "Yes" if flags else "No", "Human Check Flags": "; ".join(flags),
                "Request Type": rtype, "Usable Stock Check (Task 1)": stock_note,
            })
    df = pd.DataFrame(rows)

    # --- link cancellations to the latest earlier request by the same person for the same item
    for i, c in df[df["Request Status"] == "Cancellation"].iterrows():
        earlier = df[(df["Source Request #"] < c["Source Request #"]) & (df["Requester"] == c["Requester"])
                     & (df["Item Code"] == c["Item Code"]) & (df["Request Status"] == "Active")]
        if earlier.empty:
            df.at[i, "Human Check Flags"] += "; Could not find the request this cancels"
            continue
        j = earlier.index[-1]
        n_orig, n_cancel = int(df.at[j, "Source Request #"]), int(c["Source Request #"])
        df.at[j, "Request Status"] = f"Cancelled by request #{n_cancel}"
        df.at[j, "Human Check Flags"] = (df.at[j, "Human Check Flags"] + "; " if df.at[j, "Human Check Flags"] else "") \
            + f"Cancelled by request #{n_cancel}; verify cancellation and close request"
        df.at[j, "Human Check Required"] = "Yes"
        if pd.isna(df.at[i, "Project"]):
            df.at[i, "Project"] = df.at[j, "Project"]
        df.at[i, "Human Check Flags"] = f"Cancellation event linked to request #{n_orig}; confirm the original request is closed"
        df.at[i, "Human Check Required"] = "Yes"

    # --- flag probable duplicates (same item, same quantity in stock unit, same project, within 2 days)
    df["_q"] = df["Quantity in Stock Unit"].where(df["Quantity in Stock Unit"].notna(), df["Requested Quantity (original)"])
    active = df[df["Request Status"] == "Active"]
    for i, r in active.iterrows():
        if pd.isna(r["Item Code"]) or pd.isna(r["_q"]):
            continue
        prior = active[(active["Source Request #"] < r["Source Request #"]) & (active["Item Code"] == r["Item Code"])
                       & (active["Project"] == r["Project"]) & ((active["_q"] - r["_q"]).abs() < 1e-9)
                       & ((r["Message Date"] - active["Message Date"]).dt.days <= 2)]
        if not prior.empty:
            k = int(prior.iloc[0]["Source Request #"])
            df.at[i, "Human Check Flags"] = (df.at[i, "Human Check Flags"] + "; " if df.at[i, "Human Check Flags"] else "") \
                + f"Possible duplicate/reconfirmation of request #{k}; verify before combining"
            df.at[i, "Human Check Required"] = "Yes"
    df = df.drop(columns="_q")
    return df


def check_expected(df: pd.DataFrame) -> None:
    """Regression test: the parser must reproduce the hand-checked answers."""
    problems = []
    for n, expected in EXPECTED_REQUESTS.items():
        got = df[df["Source Request #"] == n]
        got_t = []
        for _, r in got.iterrows():
            nz = lambda v: None if pd.isna(v) else (float(v) if not isinstance(v, str) else v)  # noqa: E731
            got_t.append((None if pd.isna(r["Item Code"]) else r["Item Code"], nz(r["Requested Quantity (original)"]),
                          nz(r["Original Unit"]), nz(r["Quantity in Stock Unit"]), nz(r["Project"])))
        exp_t = [(c, None if q is None else float(q), u, None if s is None else float(s), p) for c, q, u, s, p in expected]
        if got_t != exp_t:
            problems.append(f"message {n}: expected {exp_t}, got {got_t}")
    if problems:
        raise AssertionError("Parser no longer reproduces the hand-checked answers:\n  " + "\n  ".join(problems))
    assert df.loc[df["Source Request #"] == 2, "Request Status"].iloc[0] == "Cancelled by request #15"
    assert pd.Timestamp("2026-11-29") == df.loc[(df["Source Request #"] == 1), "Needed-by Date"].iloc[0]
    assert pd.Timestamp("2026-11-30") == df.loc[(df["Source Request #"] == 6), "Needed-by Date"].iloc[0]
    assert len(df["Source Request #"].unique()) == 15


# ---------------------------------------------------------------------------
# Optional LLM second reader (cached => repeatable)
# ---------------------------------------------------------------------------
def llm_call(system: str, user: str) -> dict:
    """Call the model once; reuse the saved answer on every later run."""
    key = hashlib.sha256(json.dumps([LLM_MODEL, system, user]).encode()).hexdigest()
    path = CACHE_DIR / f"{key}.json"
    if path.exists():
        return json.loads(path.read_text(encoding="utf-8"))
    try:
        import anthropic  # imported lazily so the default run needs no extra package
    except ImportError as exc:
        raise SystemExit("--llm needs the 'anthropic' package: pip install anthropic") from exc
    client = anthropic.Anthropic()  # reads ANTHROPIC_API_KEY from the environment
    kwargs = dict(model=LLM_MODEL, max_tokens=1500, system=system, messages=[{"role": "user", "content": user}])
    try:
        resp = client.messages.create(temperature=0, **kwargs)
    except Exception:  # some models reject the temperature argument: retry without it
        resp = client.messages.create(**kwargs)
    text = "".join(b.text for b in resp.content if getattr(b, "type", "") == "text").strip()
    text = re.sub(r"^```(?:json)?|```$", "", text, flags=re.MULTILINE).strip()
    data = json.loads(text)
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, indent=2, sort_keys=True), encoding="utf-8")
    return data


def llm_cross_check(req_src: pd.DataFrame, requests: pd.DataFrame, items_by_code: dict) -> pd.DataFrame:
    """Compare the LLM's reading of each message with the rule parser's reading."""
    out = []
    for _, src in req_src.iterrows():
        n = int(src["#"])
        msg_dt = parse_message_date(src["Time"])
        user = REQUEST_USER_TEMPLATE.format(sender=src["From"], date=msg_dt.strftime("%d-%b-%Y"), message=src["Message"])
        try:
            data = llm_call(REQUEST_SYSTEM_PROMPT, user)
        except Exception as exc:  # keep going: one bad answer must not stop the run
            out.append({"Source Request #": n, "Agreement": "ERROR", "Details": f"LLM call failed: {exc}"})
            continue
        llm_set = set()
        for ln in data.get("lines", []):
            code, _ = ie._match_item_in_fragment(str(ln.get("item_text", "")), items_by_code)
            q = ln.get("quantity")
            llm_set.add((code, None if q is None else float(q), (ln.get("unit") or "").lower().replace(" ", "") or None))
        rules_set = set()
        for _, r in requests[requests["Source Request #"] == n].iterrows():
            q = r["Requested Quantity (original)"]
            u = r["Original Unit"]
            rules_set.add((None if pd.isna(r["Item Code"]) else r["Item Code"], None if pd.isna(q) else float(q),
                           None if pd.isna(u) else str(u).lower().replace(" ", "")))
        agree = "Agree" if llm_set == rules_set else "DISAGREE"
        out.append({"Source Request #": n, "Original Message": src["Message"], "LLM intent": data.get("intent"),
                    "Agreement": agree,
                    "Details": "" if agree == "Agree" else f"LLM read {sorted(map(str, llm_set))}; rules read {sorted(map(str, rules_set))}"})
    return pd.DataFrame(out)


# ===========================================================================
# PART B: VENDOR QUOTES
# ===========================================================================
def _num(s: str) -> float:
    return float(s.replace(",", ""))


def _phrase_map(items: dict) -> dict[str, str]:
    """Aliases plus full Item Master names (so 'Dichloromethane' is found as well as 'MDC')."""
    m = dict(ie.RAW_ALIASES)
    for code, it in items.items():
        full = str(it["Item Name"]).lower()
        m[full] = code
        m[re.sub(r",\s*(?:box|pack)\s+of\s+\d+.*$", "", full)] = code
        m[re.sub(r"\s*\([^)]*\)", "", full).strip()] = code   # "Acetonitrile (HPLC)" -> "acetonitrile"
    return m


def _mentions(text: str, phrase_map: dict[str, str]) -> list[tuple[int, int, str]]:
    """Find item names in a quote (longest phrase first, no overlaps). Returns (start, end, item_code)."""
    phrases = sorted(phrase_map.keys(), key=len, reverse=True)
    found: list[tuple[int, int, str]] = []
    taken = [False] * len(text)
    for ph in phrases:
        for m in re.finditer(rf"(?<![a-z0-9]){re.escape(ph)}(?![a-z0-9])", text.lower()):
            if not any(taken[m.start():m.end()]):
                found.append((m.start(), m.end(), phrase_map[ph]))
                for k in range(m.start(), m.end()):
                    taken[k] = True
    return sorted(found)


def parse_quote(qid: str, source: str, text: str, vendors: pd.DataFrame, phrase_map: dict[str, str]) -> dict:
    """Read prices and commercial terms out of the raw quote text."""
    vendor_code, vendor_name = None, None
    for _, v in vendors.iterrows():
        if str(v["Vendor Name"]).lower() in source.lower():
            vendor_code, vendor_name = v["Vendor Code"], v["Vendor Name"]
    low = text.lower()
    if re.search(r"incl(?:usive|\.)?\s*(?:of\s*)?gst", low):
        gst_included = True
    elif re.search(r"ex-?\s?gst|gst\s*\d+%\s*extra|gst extra", low):
        gst_included = False
    else:
        gst_included = None

    lines = []
    ms = _mentions(text, phrase_map)
    for k, (s, e, code) in enumerate(ms):
        seg = text[e:(ms[k + 1][0] if k + 1 < len(ms) else len(text))]
        a = re.search(r"Rs\.?\s*([\d,]+(?:\.\d+)?)\s*/\s*(L|kg)\b", seg)
        b = re.search(r"(\d+(?:\.\d+)?)\s*(L|kg)\s*(bag|pack|bottle)?\s*[:\-–,]?\s*Rs\.?\s*([\d,]+(?:\.\d+)?)", seg)
        if a:
            lines.append({"code": code, "price": _num(a.group(1)), "raw_unit": a.group(2), "pack_size": None, "pack_unit": a.group(2)})
        elif b:
            size, unit = float(b.group(1)), b.group(2)
            lines.append({"code": code, "price": _num(b.group(4)), "raw_unit": f"{size:g} {unit} {'bag' if b.group(3) == 'bag' else 'pack'}",
                          "pack_size": size, "pack_unit": unit})

    def grab(pattern, default="Not stated", group=1, flags=re.I):
        m = re.search(pattern, text, flags)
        return m.group(group).strip() if m else default

    freight = grab(r"((?:free\s+next-day\s+delivery|freight)[^.]*)")
    free_above = re.search(r"free[^.]*?above\s+Rs\.?\s*([\d,]+)", text, re.I)
    per_trip = re.search(r"freight\s+Rs\.?\s*([\d,]+)\s*per trip", text, re.I)
    else_charge = re.search(r"else\s+Rs\.?\s*([\d,]+)", text, re.I)
    drum = re.search(r"(\d+)\s*L\s+HDPE drum\s*\(min\s+(\d+)\s+drum", text, re.I)
    packing = re.search(r"Packing\s+(\d+(?:\.\d+)?)\s*L\s+([a-z ]+?)\.", text, re.I)
    lead = ("Next-day delivery (Bengaluru)" if re.search(r"next-day", low) else
            grab(r"(?:delivery|dispatch|lead time)\s+(\d+(?:-\d+)?\s*(?:working\s+)?days(?:\s+from PO)?)"))
    pay = grab(r"payment\s+((?:100% advance|\d+ days))") if re.search(r"payment", low) else grab(r"(\d+ days credit)")
    return {
        "qid": qid, "vendor_code": vendor_code, "vendor_name": vendor_name, "gst_included": gst_included, "lines": lines,
        "lead": lead, "freight_text": freight, "payment": pay,
        "valid_till": grab(r"valid till\s+([0-9a-z\-]+)"),
        "free_above": _num(free_above.group(1)) if free_above else None,
        "freight_flat": (_num(else_charge.group(1)) if else_charge else None),
        "freight_per_trip": _num(per_trip.group(1)) if per_trip else None,
        "freight_unknown": bool(re.search(r"at actuals", low)),
        "drum_l": float(drum.group(1)) if drum else None,
        "pack_text": (f"{drum.group(1)} L HDPE drum" if drum else
                      f"{packing.group(1)} L {packing.group(2)}" if packing else None),
        "moq_text": (f"Minimum {drum.group(2)} x {drum.group(1)} L drum per product" if drum else None),
        "packing_l": float(packing.group(1)) if packing else None,
    }


def build_quotes(quote_src: pd.DataFrame, vendors: pd.DataFrame, items: dict, reorder_qty: dict) -> pd.DataFrame:
    rows = []
    phrase_map = _phrase_map(items)
    for _, q in quote_src.iterrows():
        p = parse_quote(str(q["Quote"]), str(q["Source"]), str(q["Text as received"]), vendors, phrase_map)
        if p["gst_included"] is None:
            raise ValueError(f"{p['qid']}: GST basis not found in quote text")
        for ln in p["lines"]:
            code = ln["code"]
            it = items[code]
            stock_unit, density = it["Stock Unit"], it["Density (g/mL)"]
            # 1) price per quoted base unit (divide pack/bag price by pack size)
            per_base = ln["price"] / ln["pack_size"] if ln["pack_size"] else ln["price"]
            base_unit = ln["pack_unit"]
            # 2) base unit -> stock unit (kg price -> L price multiplies by density in kg/L)
            if base_unit == stock_unit:
                per_stock = per_base
            elif base_unit == "kg" and stock_unit == "L":
                per_stock = per_base * float(density)
            elif base_unit == "L" and stock_unit == "kg":
                per_stock = per_base / float(density)
            else:
                raise ValueError(f"Unsupported quote conversion {code}: {base_unit}->{stock_unit}")
            ex = per_stock / (1 + GST) if p["gst_included"] else per_stock
            incl = ex * (1 + GST)

            # --- landed cost at the Item Master reorder quantity (explicit assumptions, see Assumptions sheet)
            pack_stock = (ln["pack_size"] if ln["pack_size"] and ln["pack_unit"] == stock_unit else None) or \
                         (p["packing_l"] if stock_unit == "L" else None) or 1.0
            qty = math.ceil(reorder_qty[code] / pack_stock) * pack_stock
            moq_stock = None
            if p["drum_l"] and stock_unit == "L":
                moq_stock = p["drum_l"]
                qty = max(qty, p["drum_l"])
            material = qty * ex
            stated_basis_value = qty * (incl if p["gst_included"] else ex)  # compare threshold on the vendor's own basis
            freight, fnote = None, ""
            if p["freight_per_trip"] is not None:
                freight, fnote = p["freight_per_trip"], "Per-trip freight charged to this item alone (one product per trip assumed)"
            elif p["free_above"] is not None:
                if stated_basis_value > p["free_above"]:
                    freight, fnote = 0.0, f"Free: order value above Rs {p['free_above']:,.0f}"
                elif p["freight_flat"] is not None:
                    freight, fnote = p["freight_flat"], f"Order below Rs {p['free_above']:,.0f}: flat Rs {p['freight_flat']:,.0f}"
                else:
                    fnote = "Order below the free-delivery threshold; charge not stated in quote (freight unknown)"
            elif p["freight_unknown"]:
                fnote = "Freight at actuals, not quoted (freight unknown)"
            else:
                fnote = "Freight not stated"
            landed = (material + freight) / qty if freight is not None else None
            rows.append({
                "Quote ID": p["qid"], "Vendor Code": p["vendor_code"], "Vendor": p["vendor_name"], "Item Code": code,
                "Item": it["Item Name"], "Stock Unit": stock_unit, "Raw Quoted Price (Rs)": ln["price"],
                "Raw Quote Unit": ln["raw_unit"], "Tax Basis in Quote": "incl-GST" if p["gst_included"] else "ex-GST",
                "Normalized Rate (Rs / stock unit, ex-GST)": ex, "Normalized Rate (Rs / stock unit, incl-GST)": incl,
                "Pack Description": p["pack_text"] or ln["raw_unit"],
                "MOQ / Pack Rule": p["moq_text"] or (f"1 {ln['raw_unit']}" if ln["pack_size"] else "No product MOQ stated"),
                "MOQ Equivalent (stock units)": moq_stock if moq_stock else (ln["pack_size"] or p["packing_l"]),
                "Lead / Delivery": p["lead"], "Freight / Delivery Charge": p["freight_text"],
                "Payment Terms": p["payment"], "Quote Validity": p["valid_till"],
                "Normalization Method": ("Per kg x density -> per L; " if base_unit == "kg" and stock_unit == "L" else
                                         "Pack price / pack size; " if ln["pack_size"] else "Quoted per stock unit; ")
                                        + ("GST removed (/1.18)" if p["gst_included"] else "Already ex-GST"),
                # --- new columns (appended so existing readers are unaffected)
                "Comparison Order Qty (stock units)": qty, "Material Cost ex-GST (Rs)": material,
                "Freight (Rs)": freight, "Landed Rate (Rs / stock unit, ex-GST)": landed,
                "Excess over Reorder Qty (stock units)": qty - reorder_qty[code],
                "Landed Cost Notes": fnote,
            })
    q = pd.DataFrame(rows)
    q["Number of Quotes for Item"] = q.groupby("Item Code")["Quote ID"].transform("count")
    q["Ex-GST Price Rank for Item"] = q.groupby("Item Code")["Normalized Rate (Rs / stock unit, ex-GST)"].rank(method="min").astype(int)
    q["Landed Rank for Item"] = q.groupby("Item Code")["Landed Rate (Rs / stock unit, ex-GST)"].rank(method="min")
    q["Landed Cost Included?"] = q["Freight (Rs)"].apply(lambda f: "No - freight unknown, excluded" if pd.isna(f) else "Yes - at Item Master reorder qty")
    q["Comparison Caveat"] = "Compare landed rate at the stated order quantity; MOQ/drum size, payment terms, grade and lead time still differ between vendors."
    q.loc[q["Number of Quotes for Item"] == 1, "Comparison Caveat"] = "Only one quote exists for this item; no cross-vendor comparison is possible."
    return q


def check_quotes(q: pd.DataFrame) -> None:
    """Regression test on hand-calculated values."""
    def rate(qid, code):
        return float(q[(q["Quote ID"] == qid) & (q["Item Code"] == code)]["Normalized Rate (Rs / stock unit, ex-GST)"].iloc[0])
    assert len(q) == 16 and q["Quote ID"].nunique() == 4, f"expected 16 lines / 4 quotes, got {len(q)}"
    assert abs(rate("Q1", "SOL-002") - 82.0) < 1e-6
    assert abs(rate("Q2", "SOL-002") - 68 / 1.18 * 0.792) < 1e-6      # kg -> L via density, GST removed
    assert abs(rate("Q3", "SOL-002") - 290 / 2.5 / 1.18) < 1e-6       # 2.5 L pack, GST removed
    assert abs(rate("Q4", "REA-001") - 4625 / 25) < 1e-6              # 25 kg bag, already ex-GST


# ===========================================================================
# OUTPUT
# ===========================================================================
def build_review_queue(requests: pd.DataFrame, cross: pd.DataFrame | None) -> pd.DataFrame:
    rows = []
    for n, g in requests.groupby("Source Request #", sort=True):
        flags = sorted({f.strip() for v in g["Human Check Flags"].fillna("") for f in v.split(";") if f.strip()})
        if cross is not None and not cross.empty:
            x = cross[cross["Source Request #"] == n]
            if not x.empty and x.iloc[0]["Agreement"] in ("DISAGREE", "ERROR"):
                flags.append(f"AI second reader {x.iloc[0]['Agreement'].lower()}s with rules: {x.iloc[0]['Details']}")
        if flags:
            f = g.iloc[0]
            rows.append({
                "Source Request #": n, "Requester": f["Requester"], "Message Date": f["Message Date"],
                "Items": ", ".join(g["Item Name"].astype(str)),
                "Project(s)": ", ".join(sorted({str(x) for x in g["Project"].dropna()})),
                "Needed-by Date(s)": ", ".join(sorted({x.strftime("%d-%b-%Y") for x in g["Needed-by Date"] if pd.notna(x)})) or "Not stated",
                "Review Flags": "; ".join(flags), "Original Message": f["Original Message"]})
    return pd.DataFrame(rows)


ASSUMPTIONS = [
    ["Planning date", "1-Dec-2026. Request dates before it are flagged, not dropped."],
    ["Request parsing", "Done by the rule engine in inventory_engine.py from the message text. Ambiguity is flagged, never guessed."],
    ["AI use", "Optional --llm pass: model reads each message independently at temperature 0; answers cached by hash so reruns match. "
               "Disagreements go to human review; the model never changes the rule output."],
    ["Quote parsing", "Prices and terms are read from the raw quote text with regular expressions (no hand-typed prices)."],
    ["Normalization", "Rs per Item Master stock unit, ex-GST. GST 18% removed where the quote says inclusive. "
                      "kg-priced liquids use Item Master density (assumes the density matches the quoted grade)."],
    ["Landed cost basis", "Order quantity = Item Master Reorder Qty, rounded up to whole packs, and raised to the vendor MOQ (Omkar: one 200 L drum). "
                          "Free-delivery thresholds are tested on the vendor's own price basis. Per-trip freight is charged to the single item (one product per trip)."],
    ["Freight not quoted", "Labmart below Rs 2,000 and Rasayan 'at actuals' have no stated charge, so those rows show freight unknown and no landed rate. No figure is invented."],
    ["Freight GST", "Freight is taken as quoted; its GST treatment is not stated."],
    ["Not compared", "Grade differences (AR vs LR vs unspecified), payment terms (advance vs credit) and lead times are shown but not priced."],
]


def write_workbook(sheets: dict[str, pd.DataFrame]) -> None:
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl", datetime_format="dd-mmm-yyyy") as writer:
        for name, df in sheets.items():
            df.to_excel(writer, sheet_name=name, index=False)
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            ws.row_dimensions[1].height = 38
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="1F4E78")
                c.alignment = Alignment(wrap_text=True, vertical="center")
            for col in ws.columns:
                width = max((len(str(c.value)) if c.value is not None else 0) for c in col)
                ws.column_dimensions[get_column_letter(col[0].column)].width = min(max(width + 2, 12), 52)
            for row in ws.iter_rows(min_row=2):
                for c in row:
                    c.alignment = Alignment(wrap_text=True, vertical="top")


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--llm", action="store_true", help="add an LLM second-reader cross-check (needs ANTHROPIC_API_KEY)")
    args = ap.parse_args()
    if not DATA_FILE.exists():
        raise FileNotFoundError(f"Source workbook not found: {DATA_FILE}")

    req_src = pd.read_excel(DATA_FILE, sheet_name="Lab Requests")
    item_src = pd.read_excel(DATA_FILE, sheet_name="Item Master")
    vendors = pd.read_excel(DATA_FILE, sheet_name="Vendor Master")
    quote_src = pd.read_excel(DATA_FILE, sheet_name="Vendor Quotes")
    items = item_src.set_index("Item Code").to_dict("index")
    items_by_code = {c: {"item_name": r["Item Name"], "stock_unit": r["Stock Unit"], "density": r["Density (g/mL)"]}
                     for c, r in items.items()}
    reorder_qty = {c: float(r["Reorder Qty"]) for c, r in items.items()}

    requests = build_requests(req_src, items_by_code)
    check_expected(requests)
    cross = llm_cross_check(req_src, requests, items_by_code) if args.llm else None
    review = build_review_queue(requests, cross)

    quotes = build_quotes(quote_src, vendors, items, reorder_qty)
    check_quotes(quotes)
    raw_quotes = quote_src.copy()
    raw_quotes["Processing Method"] = "Prices and terms parsed from this text by task3.py; text retained verbatim"

    prompts = pd.DataFrame([
        ["Request reader (system prompt, sent with --llm)", REQUEST_SYSTEM_PROMPT],
        ["Request reader (user message template)", REQUEST_USER_TEMPLATE],
        ["Quote reader (system prompt, reserved for LLM extraction of new quote formats)", QUOTE_SYSTEM_PROMPT],
        ["Determinism", "Rules are fixed code. LLM calls use temperature 0 and every answer is cached under outputs/llm_cache by "
                        "SHA-256 of (model, prompt, message); reruns read the cache so output is identical. The rule output is authoritative."],
    ], columns=["Purpose", "Exact prompt / specification"])

    sheets = {"Structured Requests": requests, "Human Review Queue": review, "Quote Comparison": quotes,
              "Raw Quote Text": raw_quotes, "Prompts": prompts,
              "Assumptions": pd.DataFrame(ASSUMPTIONS, columns=["Topic", "Assumption"])}
    if cross is not None:
        sheets["AI Cross-check"] = cross
    write_workbook(sheets)

    print(f"Created: {OUTPUT_FILE}")
    print(f"Messages parsed from text: {len(req_src)} -> {len(requests)} rows; in human review: {len(review)}")
    print(f"Quote lines parsed from text: {len(quotes)}")
    if cross is not None:
        print(f"AI cross-check: {(cross['Agreement'] == 'Agree').sum()} agree, {(cross['Agreement'] != 'Agree').sum()} need a look")
    print("Regression checks: PASS")


if __name__ == "__main__":
    main()
