"""Core inventory cleaning, unit conversion, and deterministic WhatsApp request parser.

Reuses the exact Level 1-3 business rules so the interactive Level 4 app starts from
the verified 1-Dec-2026 baseline and applies identical rules to new live inputs.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import pandas as pd

BASE_DIR = Path(__file__).resolve().parents[1]
DATA_FILE = BASE_DIR / "data" / "AI & Data Intern — 24h Build — Data Pack.xlsx"
TASK2_FILE = BASE_DIR / "outputs" / "Task_2_Draft_Purchase_Orders.xlsx"
TASK3_FILE = BASE_DIR / "outputs" / "Task_3_AI_Requests_and_Quote_Comparison.xlsx"

AS_OF_DATE = pd.Timestamp("2026-12-01")
GST_RATE = 0.18

RISKY_ALIASES: dict[str, tuple[str, str]] = {
    "kimwipes": ("CON-014", "Kimwipes may not be equivalent to a generic tissue roll."),
    "foil": ("CON-012", "'Foil' is ambiguous; assumed aluminium foil roll."),
    "alfoil": ("CON-012", "'Al foil' is assumed to mean aluminium foil roll."),
}

RAW_ALIASES: dict[str, str] = {
    "dcm": "SOL-001", "mdc": "SOL-001", "methylene chloride": "SOL-001",
    "methanol": "SOL-002", "meoh": "SOL-002", "methyl alcohol": "SOL-002",
    "ethanol": "SOL-003", "etoh": "SOL-003",
    "ea": "SOL-004", "etoac": "SOL-004", "ethyl acetate": "SOL-004",
    "toluol": "SOL-005", "toluene": "SOL-005",
    "thf": "SOL-006", "tetrahydrofuran": "SOL-006",
    "acetone": "SOL-007",
    "hexane": "SOL-008", "hexanes": "SOL-008", "n-hexane": "SOL-008",
    "acn": "SOL-009", "acetonitrile": "SOL-009", "acetonitrile hplc": "SOL-009",
    "dmf": "SOL-010", "dimethylformamide": "SOL-010",
    "dmso": "SOL-011", "dimethyl sulfoxide": "SOL-011",
    "ipa": "SOL-012", "2-propanol": "SOL-012", "isopropyl alcohol": "SOL-012",
    "chcl3": "SOL-013", "chloroform": "SOL-013",
    "mtbe": "SOL-014", "methyl tert-butyl ether": "SOL-014",
    "dioxane": "SOL-015", "1,4-dioxane": "SOL-015",
    "potassium carbonate": "REA-001", "pot carbonate": "REA-001", "k2co3": "REA-001",
    "caustic soda": "REA-002", "naoh": "REA-002", "sodium hydroxide": "REA-002",
    "sodium hydroxide pellets": "REA-002",
    "nahco3": "REA-003", "sodium bicarbonate": "REA-003", "soda bicarb": "REA-003",
    "hcl": "REA-004", "conc hcl": "REA-004", "hydrochloric acid": "REA-004",
    "h2so4": "REA-005", "sulphuric acid": "REA-005", "sulfuric acid": "REA-005",
    "sodium sulfate": "REA-006", "sodium sulphate": "REA-006", "na2so4": "REA-006",
    "sodium sulphate anhydrous": "REA-006",
    "triethylamine": "REA-007", "et3n": "REA-007", "tea": "REA-007",
    "nabh4": "REA-008", "sodium borohydride": "REA-008",
    "pocl3": "REA-009", "phosphorus oxychloride": "REA-009",
    "socl2": "REA-010", "thionyl chloride": "REA-010",
    "ac2o": "REA-011", "acetic anhydride": "REA-011",
    "acoh": "REA-012", "acetic acid": "REA-012", "glacial acetic acid": "REA-012",
    "pd/c": "REA-013", "pdc": "REA-013", "pd-c": "REA-013", "pd c 10": "REA-013",
    "pdc 10": "REA-013", "palladium on carbon": "REA-013", "palladium on carbon 10": "REA-013",
    "nbs": "REA-014", "n-bromosuccinimide": "REA-014",
    "naome": "REA-015", "sodium methoxide": "REA-015",
    "nh4cl": "REA-016", "ammonium chloride": "REA-016",
    "mgso4": "REA-017", "magnesium sulphate": "REA-017", "magnesium sulfate": "REA-017",
    "silica": "REA-018", "silica gel": "REA-018", "silica gel 60-120 mesh": "REA-018",
    "charcoal": "REA-019", "activated charcoal": "REA-019",
    "hydrazine hydrate": "REA-020", "hydrazine hydrate 80": "REA-020",
    "2,3-dichloropyridine": "KSM-001", "dichloropyridine": "KSM-001",
    "4-chlorobenzaldehyde": "KSM-002", "p-chlorobenzaldehyde": "KSM-002",
    "dem": "KSM-003", "diethyl maleate": "KSM-003",
    "3-nitrotoluene": "KSM-004", "m-nitrotoluene": "KSM-004",
    "br2": "KSM-005", "bromine": "KSM-005",
    "nitrile gloves m": "CON-001", "nitrile gloves medium": "CON-001",
    "gloves nitrile medium": "CON-001", "gloves nitrile m": "CON-001",
    "nitrile gloves (m)": "CON-001",
    "nitrile gloves l": "CON-002", "nitrile gloves large": "CON-002",
    "gloves nitrile large": "CON-002", "nitrile gloves (l)": "CON-002",
    "tlc": "CON-003", "tlc plates": "CON-003", "tlc plates silica f254": "CON-003",
    "whatman 1": "CON-004", "whatman no 1": "CON-004", "filter paper": "CON-004",
    "syringe filter": "CON-005", "syringe filters": "CON-005",
    "pasteur pipettes": "CON-006", "disposable pasteur pipettes": "CON-006",
    "rbf 250": "CON-007", "round bottom flask": "CON-007", "round bottom flask 250 ml": "CON-007",
    "lab coat": "CON-008", "lab coats": "CON-008",
    "safety goggles": "CON-009", "goggles": "CON-009",
    "nmr tubes": "CON-010",
    "hplc vials": "CON-011",
    "foil": "CON-012", "al foil": "CON-012", "aluminium foil": "CON-012", "aluminium foil roll": "CON-012",
    "parafilm": "CON-013", "parafilm roll": "CON-013",
    "tissue": "CON-014", "tissue roll": "CON-014", "kimwipes": "CON-014",
    "weighing boats": "CON-015",
}

UNLISTED_PATTERNS: list[tuple[str, str]] = [
    (r"\bcelite(?:\s*545)?\b", "Celite"),
    (r"\bcdcl3\b|deuterated\s+chloroform", "CDCl3 (deuterated chloroform)"),
    (r"\bmol(?:ecular)?\s*sieves?(?:\s*4a)?\b", "Molecular sieves 4A"),
]


def normalize_text(value: Any) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    return re.sub(r"[^a-z0-9]", "", str(value).lower())


ALIASES: dict[str, str] = {normalize_text(k): v for k, v in RAW_ALIASES.items()}
RISKY_ALIASES_NORM: dict[str, tuple[str, str]] = {
    normalize_text(k): v for k, v in RISKY_ALIASES.items()
}


def normalize_project(value: Any) -> str | None:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return None
    text = str(value).strip()
    if not text:
        return None
    m = re.search(r"(?:r\s*&?\s*d\s*-?\s*|project\s+|for\s+)(10[1-9])\b", text, re.IGNORECASE)
    if m:
        return f"RD-{m.group(1)}"
    # Also accept standalone canonical RD-101..RD-109
    m2 = re.search(r"\b(RD-\d{3})\b", text, re.IGNORECASE)
    if m2:
        return m2.group(1).upper()
    return None


def convert_to_stock_unit(qty: float, source_unit: str, stock_unit: str, density: float | None = None) -> float:
    """Convert a quantity from source_unit into the Item Master stock_unit."""
    src = str(source_unit).strip().lower()
    stk = str(stock_unit).strip().lower()
    val = float(qty)
    # Normalize plural/variant unit strings
    unit_map = {
        "l": "l", "litre": "l", "litres": "l", "liter": "l", "liters": "l",
        "ml": "ml", "millilitre": "ml", "millilitres": "ml",
        "kg": "kg", "kgs": "kg", "kilogram": "kg", "kilograms": "kg",
        "g": "g", "gm": "g", "gms": "g", "gram": "g", "grams": "g",
        "box": "box", "boxes": "box",
        "pack": "pack", "packs": "pack", "pkt": "pack", "pkts": "pack",
        "nos": "nos", "no": "nos", "pc": "nos", "pcs": "nos", "roll": "nos", "rolls": "nos",
    }
    src = unit_map.get(src, src)
    stk = unit_map.get(stk, stk)

    if src == stk:
        return val
    direct = {
        ("g", "kg"): val / 1000.0,
        ("kg", "g"): val * 1000.0,
        ("ml", "l"): val / 1000.0,
        ("l", "ml"): val * 1000.0,
    }
    if (src, stk) in direct:
        return direct[(src, stk)]
    if (src, stk) in [("kg", "l"), ("g", "l"), ("l", "kg"), ("ml", "kg")]:
        if density is None or pd.isna(density) or float(density) <= 0:
            raise ValueError("Missing or invalid density for mass/volume conversion")
        d = float(density)
        if src == "kg" and stk == "l":
            return val / d
        if src == "g" and stk == "l":
            return (val / 1000.0) / d
        if src == "l" and stk == "kg":
            return val * d
        if src == "ml" and stk == "kg":
            return (val / 1000.0) * d
    raise ValueError(f"Unsupported unit conversion: {source_unit} -> {stock_unit}")


def parse_needed_by_date(message: str, msg_date: pd.Timestamp) -> tuple[pd.Timestamp | None, str]:
    """Deterministic date parser matching Level 3 rules."""
    t = message.lower()
    if "today" in t or "immediately" in t:
        return msg_date, "Relative date: today, from message date"
    if "tomorrow" in t:
        return msg_date + pd.Timedelta(days=1), "Relative date: tomorrow, from message date"

    # Explicit ISO date YYYY-MM-DD
    iso = re.search(r"\b(202\d-\d{2}-\d{2})\b", t)
    if iso:
        dt = pd.Timestamp(iso.group(1))
        return dt, f"Explicit date: {dt.strftime('%d-%b-%Y')}"

    # Explicit day+month like "2 Dec", "3rd Dec", "10 Dec 2026"
    dm = re.search(
        r"\b(\d{1,2})(?:st|nd|rd|th)?\s+(jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*(?:\s+(202\d))?\b",
        t,
    )
    if dm:
        day = int(dm.group(1))
        mon_str = dm.group(2)[:3].title()
        yr = int(dm.group(3)) if dm.group(3) else msg_date.year
        dt = pd.Timestamp(f"{day}-{mon_str}-{yr}")
        return dt, f"Explicit date: {dt.strftime('%d-%b-%Y')}"

    weekdays = {
        "monday": 0, "tuesday": 1, "wednesday": 2, "thursday": 3,
        "friday": 4, "saturday": 5, "sunday": 6,
    }
    for name, wd in weekdays.items():
        if re.search(rf"\bnext\s+{name}\b", t):
            days = (wd - msg_date.dayofweek) % 7 or 7
            return msg_date + pd.Timedelta(days=days), f"Relative date: next {name.title()}, from message date"
        if re.search(rf"\b{name}\b", t):
            days = (wd - msg_date.dayofweek) % 7
            return msg_date + pd.Timedelta(days=days), f"Relative date: {name.title()}, from message date"

    return None, "Not stated in message"


@dataclass
class ParsedRequestItem:
    item_code: str | None
    item_name: str
    requested_qty: float | None
    original_unit: str | None
    stock_unit_qty: float | None
    stock_unit: str
    project: str | None
    needed_by_date: str | None
    needed_by_basis: str
    request_status: str = "Active"
    human_check_flags: list[str] = field(default_factory=list)


def _match_item_in_fragment(fragment: str, items_by_code: dict[str, dict], prev_code: str | None = None) -> tuple[str | None, str]:
    """Find an Item Master item or known unlisted item inside a text fragment."""
    low = fragment.lower()
    for pat, label in UNLISTED_PATTERNS:
        if re.search(pat, low):
            return None, label

    # Context carryover for multi-size glove requests like "nitrile gloves medium 2 boxes and large 1 box"
    if prev_code in ("CON-001", "CON-002"):
        if re.search(r"\blarge\b", low) and "glove" not in low:
            return "CON-002", items_by_code["CON-002"]["item_name"]
        if re.search(r"\bmedium\b", low) and "glove" not in low:
            return "CON-001", items_by_code["CON-001"]["item_name"]

    # Build candidate phrases sorted longest-first so "nitrile gloves medium" beats "nitrile gloves"
    candidates: list[tuple[str, str]] = []
    for code, info in items_by_code.items():
        candidates.append((info["item_name"].lower(), code))
        # Strip only packaging suffix like ", box of 100" or ", pack of 20" — never split chemical names like 1,4-Dioxane
        short_name = re.sub(r",\s*(?:box|pack)\s+of\s+\d+.*$", "", info["item_name"], flags=re.IGNORECASE).strip().lower()
        if len(short_name) >= 3:
            candidates.append((short_name, code))
    for alias_raw, code in RAW_ALIASES.items():
        candidates.append((alias_raw.lower(), code))

    candidates.sort(key=lambda x: len(x[0]), reverse=True)
    for phrase, code in candidates:
        esc = re.escape(phrase)
        if re.search(rf"(?<![a-z0-9]){esc}(?![a-z0-9])", low):
            return code, items_by_code[code]["item_name"]
    return None, fragment.strip()[:60]


def _extract_qty_unit(fragment: str, full_message_low: str = "") -> tuple[float | None, str | None, list[str]]:
    """Extract numeric quantity and unit from a fragment."""
    flags: list[str] = []
    low = fragment.lower()
    if "same as last week" in low or "same as last week" in full_message_low or "same as previous" in full_message_low:
        flags.append("Quantity not stated: 'same as last week' requires prior request lookup")
        return None, None, flags

    # Check ambiguous container words without explicit size
    ambig = re.search(r"\b(\d+(?:\.\d+)?)\s*(bottle|bottles|ampoule|ampoules|drum|drums)\b", low)
    if ambig:
        qty = float(ambig.group(1))
        unit = ambig.group(2)
        flags.append(f"Container size not stated for '{qty:g} {unit}'; cannot convert to stock unit")
        return qty, unit, flags

    # Check explicit pattern like "25 kg bag" -> 25 kg
    bag_match = re.search(r"\b(\d+(?:\.\d+)?)\s*(kg|g|l|ml)\s*(?:bag|pack|bottle|drum|can)\b", low)
    if bag_match:
        return float(bag_match.group(1)), bag_match.group(2), flags

    # Check "10 g ampoules" ambiguity
    amp_match = re.search(r"\b(\d+(?:\.\d+)?)\s*(g|mg|ml|l)\s+(ampoules?|bottles?)\b", low)
    if amp_match:
        qty = float(amp_match.group(1))
        unit = f"{amp_match.group(2)} {amp_match.group(3)}"
        flags.append(f"'{qty:g} {unit}' is ambiguous: total quantity or per container?")
        return qty, unit, flags

    # Standard qty + unit (avoid matching "10%", "250 mL" inside flask name, or "RD-101" / "60-120")
    cleaned = re.sub(r"\b(?:rd|r&d)\s*-?\s*\d+\b", " ", low)
    cleaned = re.sub(r"\b\d+\s*%", " ", cleaned)
    cleaned = re.sub(r"\b10[1-9]\b", " ", cleaned)
    m = re.search(
        r"\b(\d+(?:\.\d+)?)\s*(kg|kgs|kilograms?|gm?s?|grams?|ml|millilitres?|litres?|liters?|l|boxes?|box|packs?|pack|pkts?|nos|rolls?)\b",
        cleaned,
    )
    if m:
        qty = float(m.group(1))
        raw_u = m.group(2)
        norm_u_map = {
            "l": "L", "litre": "L", "litres": "L", "liter": "L", "liters": "L",
            "ml": "mL", "millilitre": "mL", "millilitres": "mL",
            "kg": "kg", "kgs": "kg", "kilogram": "kg", "kilograms": "kg",
            "g": "g", "gm": "g", "gms": "g", "gram": "g", "grams": "g",
            "box": "box", "boxes": "box",
            "pack": "pack", "packs": "pack", "pkt": "pack", "pkts": "pack",
            "nos": "nos", "roll": "nos", "rolls": "nos",
        }
        return qty, norm_u_map.get(raw_u, raw_u), flags

    return None, None, ["Quantity not stated in message"]


def parse_whatsapp_message(
    message: str,
    msg_date: pd.Timestamp,
    items_by_code: dict[str, dict],
    as_of_date: pd.Timestamp = AS_OF_DATE,
) -> list[ParsedRequestItem]:
    """Deterministically parse a free-text WhatsApp lab request into structured items."""
    text = str(message).strip()
    low = text.lower()
    project = normalize_project(text)
    needed_dt, needed_basis = parse_needed_by_date(text, msg_date)
    needed_str = needed_dt.strftime("%Y-%m-%d") if needed_dt is not None else None

    # Cancellation detection
    if re.search(r"\b(cancel|cancelled|canceled|ignore my|drop my)\b", low):
        code, name = _match_item_in_fragment(text, items_by_code)
        stock_unit = items_by_code[code]["stock_unit"] if code else "Unconfirmed"
        return [
            ParsedRequestItem(
                item_code=code,
                item_name=name,
                requested_qty=None,
                original_unit=None,
                stock_unit_qty=None,
                stock_unit=stock_unit,
                project=project,
                needed_by_date=needed_str,
                needed_by_basis=needed_basis,
                request_status="Cancellation",
                human_check_flags=["Cancellation message; confirm linked original request is closed"],
            )
        ]

    # Split multi-item messages carefully without breaking chemical names like 1,4-dioxane or N,N-DMF
    protected = re.sub(r"(\d),(\d)", r"\1__COMMA__\2", text)
    protected = re.sub(r"\b([Nn]),([Nn])-", r"\1__COMMA__\2-", protected)
    raw_parts = re.split(r"\s*(?:\+|;|\n|\band\b|,(?!\s*(?:urgent|pls|please|for|by|project|tomorrow|monday|next)))\s*", protected, flags=re.IGNORECASE)
    parts = [p.replace("__COMMA__", ",").strip() for p in raw_parts if p.strip()]
    if not parts:
        parts = [text]

    parsed_items: list[ParsedRequestItem] = []
    prev_code: str | None = None
    for part in parts:
        # Skip trailing non-item clauses like "urgent" or "for RD-101"
        code, name = _match_item_in_fragment(part, items_by_code, prev_code=prev_code)
        is_unlisted = any(re.search(pat, part.lower()) for pat, _ in UNLISTED_PATTERNS)
        if code is None and not is_unlisted:
            continue
        if code:
            prev_code = code

        # Handle shorthand like "nitrile gloves medium 2 boxes and large 1 box"
        qty, unit, qflags = _extract_qty_unit(part, full_message_low=low)
        flags = list(qflags)

        if code is None:
            stock_unit = "Unconfirmed"
            stock_qty = None
            flags.insert(0, f"{name} is not listed in Item Master; confirm item code and stock unit")
        else:
            stock_unit = items_by_code[code]["stock_unit"]
            density = items_by_code[code].get("density")
            if qty is not None and unit is not None and not any("ambiguous" in f.lower() or "container size" in f.lower() for f in qflags):
                try:
                    stock_qty = round(convert_to_stock_unit(qty, unit, stock_unit, density), 4)
                except ValueError:
                    stock_qty = None
                    flags.append(f"Cannot convert '{unit}' to stock unit '{stock_unit}'")
            else:
                stock_qty = None

        if project is None:
            flags.append("Project not stated")
        if needed_dt is None:
            flags.append("Needed-by date not stated")
        elif needed_dt.normalize() < as_of_date.normalize():
            flags.append(f"Needed-by date ({needed_dt.strftime('%d-%b-%Y')}) is before {as_of_date.strftime('%d-%b-%Y')}; confirm still open")
        if "urgent" in low and needed_dt is None:
            flags.append("Urgency stated without calendar needed-by date")

        parsed_items.append(
            ParsedRequestItem(
                item_code=code,
                item_name=name,
                requested_qty=qty,
                original_unit=unit,
                stock_unit_qty=stock_qty,
                stock_unit=stock_unit,
                project=project,
                needed_by_date=needed_str,
                needed_by_basis=needed_basis,
                request_status="Active",
                human_check_flags=flags,
            )
        )

    # Fallback if splitting didn't match any item (e.g., whole message has 1 item)
    if not parsed_items:
        code, name = _match_item_in_fragment(text, items_by_code)
        qty, unit, qflags = _extract_qty_unit(text)
        flags = list(qflags)
        if code is None:
            stock_unit = "Unconfirmed"
            stock_qty = None
            flags.insert(0, "Could not match item to Item Master; human selection required")
        else:
            stock_unit = items_by_code[code]["stock_unit"]
            density = items_by_code[code].get("density")
            try:
                stock_qty = round(convert_to_stock_unit(qty, unit, stock_unit, density), 4) if (qty and unit) else None
            except ValueError:
                stock_qty = None
                flags.append(f"Cannot convert '{unit}' to stock unit '{stock_unit}'")
        if project is None:
            flags.append("Project not stated")
        if needed_dt is None:
            flags.append("Needed-by date not stated")
        parsed_items.append(
            ParsedRequestItem(
                item_code=code,
                item_name=name if code else text[:60],
                requested_qty=qty,
                original_unit=unit,
                stock_unit_qty=stock_qty,
                stock_unit=stock_unit,
                project=project,
                needed_by_date=needed_str,
                needed_by_basis=needed_basis,
                request_status="Active",
                human_check_flags=flags,
            )
        )

    return parsed_items


REQUIRED_SHEETS = {
    "Item Master",
    "Vendor Master",
    "Stock Ledger",
    "PO Register",
    "Vendor Quotes",
    "Lab Requests",
}


def validate_workbook(source: Path | Any) -> tuple[bool, str]:
    """Validate that an Excel workbook contains the required NuSynthTech sheets and columns."""
    try:
        xl = pd.ExcelFile(source, engine="openpyxl")
    except Exception as exc:
        return False, f"Could not read Excel file: {exc}"

    missing_sheets = sorted(REQUIRED_SHEETS - set(xl.sheet_names))
    if missing_sheets:
        return False, f"Missing required sheet(s): {', '.join(missing_sheets)}"

    try:
        items = pd.read_excel(xl, sheet_name="Item Master")
        items.columns = items.columns.astype(str).str.strip()
        required_cols = {"Item Code", "Item Name", "Stock Unit", "Reorder Level", "Reorder Qty", "Preferred Vendor"}
        missing_cols = sorted(required_cols - set(items.columns))
        if missing_cols:
            return False, f"Item Master is missing required column(s): {', '.join(missing_cols)}"
        if items.empty:
            return False, "Item Master sheet is empty."
    except Exception as exc:
        return False, f"Failed to validate Item Master sheet: {exc}"

    return True, "Valid NuSynthTech Data Pack"


def build_clean_baseline(data_file: Path = DATA_FILE) -> dict[str, pd.DataFrame]:
    """Load the Excel Data Pack and Level 1-3 outputs into clean baseline DataFrames."""
    if not data_file.exists():
        raise FileNotFoundError(f"Source workbook not found: {data_file}")

    items = pd.read_excel(data_file, sheet_name="Item Master")
    vendors = pd.read_excel(data_file, sheet_name="Vendor Master")
    ledger = pd.read_excel(data_file, sheet_name="Stock Ledger")
    po_reg = pd.read_excel(data_file, sheet_name="PO Register")

    for df in (items, vendors, ledger, po_reg):
        df.columns = df.columns.astype(str).str.strip()

    items["Item Code"] = items["Item Code"].astype(str).str.strip()
    vendors["Vendor Code"] = vendors["Vendor Code"].astype(str).str.strip()
    ledger["Item Code"] = ledger["Item Code"].replace(r"^\s*$", pd.NA, regex=True)
    ledger["Date"] = pd.to_datetime(ledger["Date"], errors="coerce")
    ledger["Expiry"] = pd.to_datetime(ledger["Expiry"], errors="coerce")
    po_reg["PO Date"] = pd.to_datetime(po_reg["PO Date"], errors="coerce")
    po_reg["Expected Date"] = pd.to_datetime(po_reg["Expected Date"], errors="coerce")

    logs: list[dict[str, Any]] = []

    def add_log(txn_id: Any, issue: str, action: str, details: str, assumption: str, question: str) -> None:
        logs.append({
            "txn_id": "" if pd.isna(txn_id) else str(txn_id),
            "issue": issue,
            "action_taken": action,
            "details": details,
            "assumption": assumption,
            "question": question,
        })

    # 1. Resolve missing Item Codes
    canonical_lookup = {normalize_text(r["Item Name"]): r["Item Code"] for _, r in items.iterrows()}
    for idx, row in ledger.iterrows():
        if pd.notna(row["Item Code"]):
            continue
        raw_name = row["Item Name (as entered)"]
        norm = normalize_text(raw_name)
        code = canonical_lookup.get(norm) or ALIASES.get(norm)
        if code:
            ledger.at[idx, "Item Code"] = code
            if norm in RISKY_ALIASES_NORM:
                _, why = RISKY_ALIASES_NORM[norm]
                add_log(row["Txn ID"], "Risky alias mapping", "Mapped provisionally", f"{raw_name} -> {code}", why,
                        f"Confirm whether '{raw_name}' is the same product as {code}.")
            else:
                add_log(row["Txn ID"], "Missing Item Code", "Mapped using item name/alias", f"{raw_name} -> {code}",
                        "Name/alias treated as equivalent to Item Master item.", "Confirm mapping if not an exact match.")
        else:
            add_log(row["Txn ID"], "Unresolved Item Code", "Excluded from 55-item stock calculation", str(raw_name),
                    "Unmatched material is not in Item Master.", f"Which Item Master code should be assigned to '{raw_name}'?")

    # 2. Remove exact duplicate GRN records
    grn_refs = ledger["Ref (GRN / PO)"].fillna("").astype(str).str.strip()
    dup_cands = ledger[ledger["Type"].astype(str).str.upper().eq("GRN") & grn_refs.ne("") & grn_refs.ne("Cash purchase")].copy()
    dup_key = ["Date", "Ref (GRN / PO)", "Item Code", "Item Name (as entered)", "Qty", "Unit", "Lot No"]
    dup_idx = dup_cands[dup_cands.duplicated(subset=dup_key, keep="first")].index
    for idx in dup_idx:
        r = ledger.loc[idx]
        add_log(r["Txn ID"], "Duplicate GRN", "Excluded duplicate transaction", str(r["Ref (GRN / PO)"]),
                "Repeated GRN row treated as a duplicate entry.", "Confirm if this row was a separate physical receipt.")
    ledger = ledger.drop(index=dup_idx).copy()

    # 3. Filter through AS_OF_DATE and valid items
    ledger = ledger[ledger["Date"].notna() & (ledger["Date"] <= AS_OF_DATE)].copy()
    valid_codes = set(items["Item Code"])
    valid_ledger = ledger[ledger["Item Code"].isin(valid_codes)].copy()
    item_info = items.set_index("Item Code").to_dict("index")

    # 4. GRN vs PO quantity discrepancy (e.g. T00365: 500 L vs 50 L on PO-26-019)
    po_lookup = po_reg.set_index("PO No").to_dict("index")
    for ref, grp in valid_ledger[valid_ledger["Type"].astype(str).str.upper().eq("GRN")].groupby("Ref (GRN / PO)", dropna=True):
        m = re.search(r"PO-\d{2}-\d{3}", str(ref))
        if not m:
            continue
        po_no = m.group(0)
        if po_no not in po_lookup:
            continue
        po_row = po_lookup[po_no]
        code = str(grp.iloc[0]["Item Code"])
        if code != str(po_row.get("Item Code", "")):
            continue
        density = item_info[code]["Density (g/mL)"]
        stock_unit = item_info[code]["Stock Unit"]
        grn_total = sum(convert_to_stock_unit(r["Qty"], r["Unit"], stock_unit, density) for _, r in grp.iterrows())
        received_raw = pd.to_numeric(po_row.get("Received Qty", po_row["Qty"]), errors="coerce")
        target_raw = float(received_raw if pd.notna(received_raw) else po_row["Qty"])
        received_qty = convert_to_stock_unit(target_raw, po_row["Unit"], stock_unit, density)
        tol = max(0.1, abs(received_qty) * 0.01)
        if abs(grn_total - received_qty) > tol and len(grp) == 1 and str(grp.iloc[0]["Unit"]).strip().lower() == str(po_row["Unit"]).strip().lower():
            idx = grp.index[0]
            old_qty = float(valid_ledger.at[idx, "Qty"])
            valid_ledger.at[idx, "Qty"] = target_raw
            add_log(
                grp.iloc[0]["Txn ID"], "GRN-vs-PO quantity mismatch",
                "Used PO Register Received Qty provisionally",
                f"{po_no}: GRN {old_qty:g} {po_row['Unit']} vs PO received {target_raw:g} {po_row['Unit']}",
                f"Assumed PO Register Received Qty ({target_raw:g} {po_row['Unit']}) is correct.",
                f"Confirm whether {po_no} was received as {old_qty:g} or {target_raw:g} {po_row['Unit']}.",
            )

    # 5. Compute stock_unit_qty for every valid ledger row
    signed_qtys: list[float] = []
    for _, row in valid_ledger.iterrows():
        code = row["Item Code"]
        info = item_info[code]
        t_type = str(row["Type"]).strip().upper()
        conv = convert_to_stock_unit(float(row["Qty"]), row["Unit"], info["Stock Unit"], info["Density (g/mL)"])
        if t_type in ("OPENING", "GRN", "RETURN", "ADJUST"):
            signed = conv
        elif t_type == "ISSUE":
            signed = -conv
        else:
            signed = 0.0
        signed_qtys.append(round(signed, 4))
    valid_ledger["Stock Unit Qty"] = signed_qtys
    valid_ledger["Project Normalized"] = valid_ledger["Project"].apply(normalize_project)

    # 6. Check negative stock & IPA chronology & expired lots for data quality log
    stock_by_code = valid_ledger.groupby("Item Code")["Stock Unit Qty"].sum().to_dict()
    for code, bal in stock_by_code.items():
        if bal < 0:
            add_log(
                "T00988" if code == "REA-018" else "",
                "Negative stock",
                "Retained in book stock with warning; requires count verification",
                f"{code} ({item_info[code]['Item Name']}): {bal:.2f} {item_info[code]['Stock Unit']}",
                "All ledger quantities retained pending human confirmation.",
                "Was T00988 issued as 26 kg or 2.6 kg?" if code == "REA-018" else f"Investigate negative stock for {code}.",
            )

    # IPA issue before GRN
    ipa_pre = valid_ledger[
        (valid_ledger["Item Code"] == "SOL-012")
        & (valid_ledger["Type"].astype(str).str.upper() == "ISSUE")
        & (valid_ledger["Remarks"].fillna("").str.contains("incoming stock", case=False))
    ]
    for _, r in ipa_pre.iterrows():
        add_log(r["Txn ID"], "Issue before incoming GRN", "Flagged for chronology review",
                f"IPA issue {r['Qty']} {r['Unit']} on {r['Date'].date()} before PO-26-005 GRN on 30-Jun.",
                "Ledger sequence retained as entered.",
                "Was 14 L IPA genuinely issued before GRN or is the date incorrect?")

    # Expired lot warnings
    lot_df = valid_ledger[valid_ledger["Lot No"].notna() & (valid_ledger["Lot No"].astype(str).str.strip() != "")].copy()
    if not lot_df.empty:
        lot_bal = lot_df.groupby(["Item Code", "Lot No", "Expiry"], dropna=False)["Stock Unit Qty"].sum().reset_index()
        exp_lots = lot_bal[lot_bal["Expiry"].notna() & (lot_bal["Expiry"] < AS_OF_DATE) & (lot_bal["Stock Unit Qty"] > 0)]
        for _, r in exp_lots.iterrows():
            add_log("", "Expired lot stock", "Excluded from Usable Stock; retained in Book Stock",
                    f"{r['Item Code']} lot {r['Lot No']}: {r['Stock Unit Qty']:g} {item_info[r['Item Code']]['Stock Unit']} expired {r['Expiry'].date()}",
                    "Expired material cannot be issued until QA re-test/disposition.",
                    f"Confirm physical remaining qty and disposal/re-test for {r['Item Code']} lot {r['Lot No']}.")

    # Load Task 2 Draft POs & Task 3 Structured Requests / Quote Comparison if present
    draft_pos = pd.read_excel(TASK2_FILE, sheet_name="Draft PO Lines") if TASK2_FILE.exists() else pd.DataFrame()
    structured_reqs = pd.read_excel(TASK3_FILE, sheet_name="Structured Requests") if TASK3_FILE.exists() else pd.DataFrame()
    quote_comp = pd.read_excel(TASK3_FILE, sheet_name="Quote Comparison") if TASK3_FILE.exists() else pd.DataFrame()

    return {
        "items": items,
        "vendors": vendors,
        "ledger": valid_ledger,
        "po_register": po_reg,
        "draft_pos": draft_pos,
        "structured_requests": structured_reqs,
        "quote_comparison": quote_comp,
        "data_quality_log": pd.DataFrame(logs),
    }
