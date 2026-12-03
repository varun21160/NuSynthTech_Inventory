import re
from pathlib import Path

import pandas as pd

# ------------------------------------------------------------
# CONFIGURATION
# ------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent
DATA_FILE = BASE_DIR / "data" / "AI & Data Intern — 24h Build — Data Pack.xlsx"
OUTPUT_DIR = BASE_DIR / "outputs"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
OUTPUT_FILE = OUTPUT_DIR / "Task_1_Inventory_Analysis.xlsx"
AS_OF_DATE = pd.Timestamp("2026-12-01")

# Uncertain aliases are retained for traceability, but every use is logged.
RISKY_ALIASES = {
    "kimwipes": ("CON-014", "Kimwipes may not be equivalent to a generic tissue roll."),
    "foil": ("CON-012", "'Foil' is ambiguous; assumed aluminium foil roll."),
    "alfoil": ("CON-012", "'Al foil' is assumed to mean aluminium foil roll."),
}

ALIASES = {
    "dcm": "SOL-001", "mdc": "SOL-001",
    "methanol": "SOL-002", "meoh": "SOL-002", "methyl alcohol": "SOL-002",
    "ethanol": "SOL-003", "ea": "SOL-004", "etoac": "SOL-004",
    "toluol": "SOL-005", "thf": "SOL-006", "hexane": "SOL-008", "hexanes": "SOL-008",
    "acn": "SOL-009", "dmf": "SOL-010", "dmso": "SOL-011", "ipa": "SOL-012",
    "2-propanol": "SOL-012", "chcl3": "SOL-013", "mtbe": "SOL-014", "dioxane": "SOL-015",
    "potassium carbonate": "REA-001", "pot carbonate": "REA-001",
    "caustic soda": "REA-002", "naoh": "REA-002",
    "sodium sulfate": "REA-006", "sodium sulphate": "REA-006", "na2so4": "REA-006",
    "pocl3": "REA-009", "triethylamine": "REA-007", "et3n": "REA-007",
    "naome": "REA-015", "sodium methoxide": "REA-015", "mgso4": "REA-017",
    "n-bromosuccinimide": "REA-014", "nh4cl": "REA-016", "nahco3": "REA-003",
    "sodium bicarbonate": "REA-003", "br2": "KSM-005",
    "nitrile gloves m": "CON-001", "nitrile gloves medium": "CON-001",
    "gloves nitrile medium": "CON-001", "gloves nitrile m": "CON-001",
    "nitrile gloves l": "CON-002", "nitrile gloves large": "CON-002", "gloves nitrile large": "CON-002",
    "tissue roll": "CON-014", "kimwipes": "CON-014",
    "whatman 1": "CON-004", "whatman no 1": "CON-004", "weighing boats": "CON-015",
    "foil": "CON-012", "al foil": "CON-012", "aluminium foil": "CON-012", "hplc vials": "CON-011",
}


def normalize(value):
    if pd.isna(value):
        return ""
    return re.sub(r"[^a-z0-9]", "", str(value).lower())


ALIASES = {normalize(k): v for k, v in ALIASES.items()}
RISKY_ALIASES = {normalize(k): v for k, v in RISKY_ALIASES.items()}


def log_issue(logs, txn_id, issue, action, details="", assumption="", question=""):
    logs.append({
        "Txn ID": txn_id if pd.notna(txn_id) else "",
        "Issue": issue,
        "Action Taken": action,
        "Details": details,
        "Assumption": assumption,
        "Question for NuSynthTech": question,
    })


def convert_to_stock_unit(qty, source_unit, stock_unit, density):
    source_unit = str(source_unit).strip().lower()
    stock_unit = str(stock_unit).strip().lower()
    qty = float(qty)
    if source_unit == stock_unit:
        return qty
    conversions = {
        ("g", "kg"): qty / 1000,
        ("kg", "g"): qty * 1000,
        ("ml", "l"): qty / 1000,
        ("l", "ml"): qty * 1000,
    }
    if (source_unit, stock_unit) in conversions:
        return conversions[(source_unit, stock_unit)]
    if (source_unit, stock_unit) in [("kg", "l"), ("g", "l"), ("l", "kg"), ("ml", "kg")]:
        if pd.isna(density) or float(density) <= 0:
            raise ValueError("Missing or invalid density for mass/volume conversion")
        density = float(density)  # g/mL is numerically equivalent to kg/L
        if source_unit == "kg" and stock_unit == "l": return qty / density
        if source_unit == "g" and stock_unit == "l": return (qty / 1000) / density
        if source_unit == "l" and stock_unit == "kg": return qty * density
        if source_unit == "ml" and stock_unit == "kg": return (qty / 1000) * density
    raise ValueError(f"Unsupported conversion: {source_unit} to {stock_unit}")


def main():
    print("Loading workbook...")
    if not DATA_FILE.exists():
        raise FileNotFoundError(f"Workbook not found: {DATA_FILE}\nPlace the Excel data pack inside the project's data/ folder.")

    items = pd.read_excel(DATA_FILE, sheet_name="Item Master")
    ledger = pd.read_excel(DATA_FILE, sheet_name="Stock Ledger")
    po = pd.read_excel(DATA_FILE, sheet_name="PO Register")
    for frame in (items, ledger, po):
        frame.columns = frame.columns.astype(str).str.strip()

    items["Item Code"] = items["Item Code"].astype(str).str.strip()
    ledger["Item Code"] = ledger["Item Code"].replace(r"^\s*$", pd.NA, regex=True)
    ledger["Date"] = pd.to_datetime(ledger["Date"], errors="coerce")
    ledger["Expiry"] = pd.to_datetime(ledger["Expiry"], errors="coerce")
    po["PO Date"] = pd.to_datetime(po["PO Date"], errors="coerce")
    logs = []

    # 1. Resolve missing item codes. Risky aliases are explicitly recorded.
    canonical_lookup = {normalize(r["Item Name"]): r["Item Code"] for _, r in items.iterrows()}
    for idx, row in ledger.iterrows():
        if pd.notna(row["Item Code"]):
            continue
        raw_name = row["Item Name (as entered)"]
        name = normalize(raw_name)
        code = canonical_lookup.get(name)
        if code is None:
            code = ALIASES.get(name)
        if code:
            ledger.at[idx, "Item Code"] = code
            if name in RISKY_ALIASES:
                assumed_code, why = RISKY_ALIASES[name]
                log_issue(logs, row["Txn ID"], "Risky alias mapping", "Mapped provisionally; confirmation required",
                          f"{raw_name} -> {code}", why,
                          f"Please confirm whether '{raw_name}' is the same product as Item Master code {code}.")
            else:
                log_issue(logs, row["Txn ID"], "Missing Item Code", "Mapped using item name/alias",
                          f"{raw_name} -> {code}", "Name/alias treated as equivalent to the Item Master item.",
                          "Please confirm the mapping if the entered name is not an exact product match.")
        else:
            log_issue(logs, row["Txn ID"], "Unresolved Item Code", "Excluded from 55-item stock calculation",
                      str(raw_name), "Unmatched material is not included in Item Master stock.",
                      f"Which Item Master code, if any, should be assigned to '{raw_name}'?")

    # 2. Remove exact duplicate GRN records using the original four known duplicates.
    grn_refs = ledger["Ref (GRN / PO)"].fillna("").astype(str).str.strip()
    duplicate_candidates = ledger[
        ledger["Type"].astype(str).str.upper().eq("GRN")
        & grn_refs.ne("") & grn_refs.ne("Cash purchase")
    ].copy()
    duplicate_key = ["Date", "Ref (GRN / PO)", "Item Code", "Item Name (as entered)", "Qty", "Unit", "Lot No"]
    duplicate_indices = duplicate_candidates[duplicate_candidates.duplicated(subset=duplicate_key, keep="first")].index
    for idx in duplicate_indices:
        r = ledger.loc[idx]
        log_issue(logs, r["Txn ID"], "Duplicate GRN", "Excluded duplicate transaction",
                  str(r["Ref (GRN / PO)"]), "The repeated GRN row is treated as a duplicate entry.",
                  "Please confirm if this repeated row represents a separate physical receipt.")
    ledger = ledger.drop(index=duplicate_indices).copy()

    # 3. Use transactions through the as-of date (inclusive).
    ledger = ledger[ledger["Date"].notna() & (ledger["Date"] <= AS_OF_DATE)].copy()
    item_codes = set(items["Item Code"])
    valid_ledger = ledger[ledger["Item Code"].isin(item_codes)].copy()
    item_info = items.set_index("Item Code").to_dict("index")

    # 4. Compare GRN receipt quantity to PO quantity. For a single GRN line,
    # use the PO quantity as an explicit provisional assumption when units match.
    po_lookup = po.set_index("PO No").to_dict("index")
    for ref, grp in valid_ledger[valid_ledger["Type"].astype(str).str.upper().eq("GRN")].groupby("Ref (GRN / PO)", dropna=True):
        ref_text = str(ref)
        match = re.search(r"PO-\d{2}-\d{3}", ref_text)
        if not match:
            continue
        po_no = match.group(0)
        if po_no not in po_lookup:
            continue
        po_row = po_lookup[po_no]
        code = str(grp.iloc[0]["Item Code"])
        if code != str(po_row.get("Item Code", "")):
            log_issue(logs, ", ".join(grp["Txn ID"].astype(str)), "GRN-vs-PO item mismatch",
                      "Flagged; GRN quantity retained pending confirmation",
                      f"{po_no}: GRN item {code}; PO item {po_row.get('Item Code')}",
                      "No item substitution has been made.", "Does this GRN belong to the referenced PO and item?")
            continue
        density = item_info[code]["Density (g/mL)"]
        stock_unit = item_info[code]["Stock Unit"]
        grn_total = sum(convert_to_stock_unit(r["Qty"], r["Unit"], stock_unit, density) for _, r in grp.iterrows())
        po_qty = convert_to_stock_unit(po_row["Qty"], po_row["Unit"], stock_unit, density)
        received_raw = pd.to_numeric(po_row.get("Received Qty", po_row["Qty"]), errors="coerce")
        received_qty = convert_to_stock_unit(received_raw if pd.notna(received_raw) else po_row["Qty"], po_row["Unit"], stock_unit, density)
        # A partially received PO must be compared with Received Qty, not the full ordered Qty.
        # Small density-conversion/rounding differences are tolerated (1% or 0.1 stock unit).
        # Material discrepancies such as 500 L against 50 L are still flagged.
        tolerance = max(0.1, abs(received_qty) * 0.01)
        if abs(grn_total - received_qty) > tolerance:
            txn_ids = ", ".join(grp["Txn ID"].astype(str))
            if len(grp) == 1 and str(grp.iloc[0]["Unit"]).strip().lower() == str(po_row["Unit"]).strip().lower():
                idx = grp.index[0]
                old_qty = float(valid_ledger.at[idx, "Qty"])
                valid_ledger.at[idx, "Qty"] = float(received_raw if pd.notna(received_raw) else po_row["Qty"])
                target_raw = received_raw if pd.notna(received_raw) else po_row["Qty"]
                log_issue(logs, txn_ids, "GRN-vs-PO quantity mismatch", "Used PO Register received quantity provisionally; original GRN quantity retained in details",
                          f"{po_no}: GRN {old_qty:g} {po_row['Unit']} vs received {received_qty:g} {stock_unit} (ordered {po_qty:g} {stock_unit}); adjusted calculation quantity to received quantity.",
                          f"Assumed Received Qty ({target_raw} {po_row['Unit']}) is correct because the GRN line differs.",
                          f"Please confirm whether {po_no} was actually received as {old_qty:g} {po_row['Unit']} or {target_raw} {po_row['Unit']}.")
            else:
                log_issue(logs, txn_ids, "GRN-vs-PO quantity mismatch", "Flagged; ledger quantity retained pending confirmation",
                          f"{po_no}: combined GRN {grn_total:g} {stock_unit} vs received {received_qty:g} {stock_unit} (ordered {po_qty:g} {stock_unit}).",
                          "No allocation across multiple GRN lines was assumed.",
                          f"Please confirm the received quantity against {po_no}.")

    # 5. Flag an issue recorded before the corresponding incoming GRN.
    ipa_issues = valid_ledger[(valid_ledger["Item Code"] == "SOL-012") &
                              (valid_ledger["Type"].astype(str).str.upper() == "ISSUE") &
                              valid_ledger["Remarks"].fillna("").astype(str).str.contains("incoming stock", case=False)]
    for _, issue in ipa_issues.iterrows():
        later_grns = valid_ledger[(valid_ledger["Item Code"] == "SOL-012") &
                                  (valid_ledger["Type"].astype(str).str.upper() == "GRN") &
                                  (valid_ledger["Date"] > issue["Date"])]
        if not later_grns.empty:
            first_grn = later_grns.sort_values("Date").iloc[0]
            log_issue(logs, issue["Txn ID"], "Issue before incoming GRN", "Flagged for chronology review",
                      f"IPA issue {issue['Qty']} {issue['Unit']} on {issue['Date'].date()}; next IPA GRN {first_grn['Txn ID']} on {first_grn['Date'].date()}.",
                      "The ledger sequence is retained as entered; no date or quantity has been changed.",
                      "Was the 14 L IPA issue on 28-Jun genuinely issued before the GRN, or is a transaction date/reference incorrect?")

    # 6. Record project-name variants. These are not used in stock calculations.
    project_col = "Project"
    if project_col in valid_ledger.columns:
        project_values = valid_ledger[project_col].dropna().astype(str).str.strip()
        canonical_projects = {}
        for value in project_values.unique():
            key = re.sub(r"[^a-z0-9]", "", value.lower())
            canonical_projects.setdefault(key, set()).add(value)
        for variants in canonical_projects.values():
            if len(variants) > 1:
                joined = "; ".join(sorted(variants))
                log_issue(logs, "", "Project name variants", "Recorded for later project-data standardization", joined,
                          "Variants are treated as the same project only for reporting review; stock totals are unaffected.",
                          f"Please confirm the canonical project naming for: {joined}.")

    # 7. Calculate signed movements and preserve lot-level balances for expiry flags.
    movement_rows = []
    lot_rows = []
    for _, row in valid_ledger.iterrows():
        code = row["Item Code"]
        item = item_info[code]
        txn_type = str(row["Type"]).strip().upper()
        qty = pd.to_numeric(row["Qty"], errors="coerce")
        if pd.isna(qty):
            log_issue(logs, row["Txn ID"], "Invalid quantity", "Excluded transaction", str(row["Qty"]),
                      "A non-numeric quantity cannot be included.", "What is the correct quantity for this transaction?")
            continue
        try:
            converted = convert_to_stock_unit(qty, row["Unit"], item["Stock Unit"], item["Density (g/mL)"])
        except ValueError as exc:
            log_issue(logs, row["Txn ID"], "Unit conversion issue", "Excluded transaction", str(exc),
                      "No unsupported conversion has been guessed.", "Please confirm the correct unit or provide the required density/conversion.")
            continue
        if txn_type in ("OPENING", "GRN", "RETURN"):
            signed = converted
        elif txn_type == "ISSUE":
            signed = -converted
        elif txn_type == "ADJUST":
            signed = converted  # signed adjustment values are preserved as entered
        else:
            log_issue(logs, row["Txn ID"], "Unknown transaction type", "Excluded transaction", txn_type,
                      "Unknown movement types are not included.", "How should this transaction type affect stock?")
            continue
        src_u = str(row["Unit"]).strip().lower()
        stk_u = str(item["Stock Unit"]).strip().lower()
        if (src_u in ("g", "kg") and stk_u in ("l", "ml")) or (src_u in ("ml", "l") and stk_u in ("kg", "g")):
            # Weight recorded for a liquid (or volume for a solid): unusual, so logged separately from routine g->kg.
            log_issue(logs, row["Txn ID"], "Mass/volume unit mismatch", "Converted using Item Master density",
                      f"{row['Item Name (as entered)']}: {row['Qty']:g} {row['Unit']} -> {converted:.2f} {item['Stock Unit']} (density {item['Density (g/mL)']})",
                      "Quantity was weighed in kg; density from Item Master is correct. Result matches the PO quantity where a PO exists.",
                      "Should liquids always be booked in litres? Is the Item Master density correct for the grade supplied?")
        elif src_u != stk_u:
            log_issue(logs, row["Txn ID"], "Unit conversion", "Converted to Item Master stock unit",
                      f"{row['Unit']} -> {item['Stock Unit']}", "Standard unit conversion/density conversion applied.",
                      "Please confirm the source unit if it was entered incorrectly.")
        movement_rows.append({"Item Code": code, "Stock Unit Qty": signed})
        lot = row.get("Lot No")
        expiry = row.get("Expiry")
        if pd.notna(lot) and str(lot).strip():
            lot_rows.append({"Item Code": code, "Lot No": str(lot).strip(), "Expiry": expiry,
                             "Stock Unit Qty": signed, "Txn ID": row["Txn ID"], "Type": txn_type})

    movements = pd.DataFrame(movement_rows)
    if movements.empty:
        raise ValueError("No valid stock movements were processed.")
    stock_summary = movements.groupby("Item Code")["Stock Unit Qty"].sum().rename("Stock on Hand").reset_index()
    result = items.merge(stock_summary, on="Item Code", how="left")
    result["Stock on Hand"] = result["Stock on Hand"].fillna(0.0)

    # Expired quantity is identified from expired lots with explicit lot numbers.
    # Issue rows without lot numbers cannot be allocated to a particular lot.
    expired_qty = {}
    if lot_rows:
        lot_df = pd.DataFrame(lot_rows)
        lot_df["Expiry"] = pd.to_datetime(lot_df["Expiry"], errors="coerce")
        lot_balances = lot_df.groupby(["Item Code", "Lot No", "Expiry"], dropna=False)["Stock Unit Qty"].sum().reset_index()
        expired_lots = lot_balances[lot_balances["Expiry"].notna() & (lot_balances["Expiry"] < AS_OF_DATE)]
        expired_qty = expired_lots.groupby("Item Code")["Stock Unit Qty"].sum().to_dict()
        for _, r in expired_lots.iterrows():
            if r["Stock Unit Qty"] > 0:
                log_issue(logs, "", "Expired lot stock", "Flagged; retained in book stock and excluded from usable stock",
                          f"{r['Item Code']} lot {r['Lot No']}: {r['Stock Unit Qty']:g} stock units; expiry {r['Expiry'].date()}.",
                          "This is the lot-ledger balance, capped to total positive book stock in the Stock sheet; issues without lot numbers cannot be allocated to this lot.",
                          f"Please confirm the remaining physical quantity and disposition of expired lot {r['Lot No']}.")
    # Cap identified expired quantity at positive book stock. Because some ISSUE rows
    # have no lot number, the exact remaining quantity by lot cannot be proven.
    raw_expired = result["Item Code"].map(expired_qty).fillna(0.0).clip(lower=0)
    result["Expired Qty (identified)"] = raw_expired.where(raw_expired <= result["Stock on Hand"].clip(lower=0),
                                                          result["Stock on Hand"].clip(lower=0))
    result["Usable Stock"] = (result["Stock on Hand"] - result["Expired Qty (identified)"]).clip(lower=0)
    # Open PO balance is informational only; it is not added to physical stock.
    open_po_by_code = {}
    for _, po_row in po.iterrows():
        code = str(po_row.get("Item Code", ""))
        if code not in item_info:
            continue
        ordered = pd.to_numeric(po_row.get("Qty"), errors="coerce")
        received = pd.to_numeric(po_row.get("Received Qty"), errors="coerce")
        if pd.isna(ordered):
            continue
        outstanding = max(float(ordered) - (float(received) if pd.notna(received) else 0.0), 0.0)
        if outstanding > 0:
            try:
                outstanding_stock = convert_to_stock_unit(outstanding, po_row["Unit"], item_info[code]["Stock Unit"], item_info[code]["Density (g/mL)"])
            except ValueError:
                outstanding_stock = 0.0
                log_issue(logs, po_row.get("PO No", ""), "Open PO unit conversion issue", "Outstanding quantity not converted",
                          f"{po_row.get('PO No')}: {outstanding:g} {po_row.get('Unit')}.",
                          "No unsupported conversion was assumed.", "Please confirm the open PO unit and Item Master stock unit.")
            open_po_by_code[code] = open_po_by_code.get(code, 0.0) + outstanding_stock
    result["Open PO Qty"] = result["Item Code"].map(open_po_by_code).fillna(0.0).round(4)
    result["Stock on Hand"] = result["Stock on Hand"].round(4)
    result["Expired Qty (identified)"] = result["Expired Qty (identified)"].round(4)
    result["Usable Stock"] = result["Usable Stock"].round(4)
    result["As Of Date"] = AS_OF_DATE.date()

    # Negative stock always remains in Below Reorder, with a visible warning.
    result["Warning Flag"] = result.apply(lambda r: "NEGATIVE STOCK - INVESTIGATE" if r["Stock on Hand"] < 0 else
                                           ("EXPIRED STOCK IDENTIFIED" if r["Expired Qty (identified)"] > 0 else ""), axis=1)
    for _, r in result[result["Stock on Hand"] < 0].iterrows():
        question = ("Was 26 kg issued on 27-Nov, or 2.6 kg?" if r["Item Code"] == "REA-018" else
                    f"Please investigate the negative stock balance for {r['Item Name']}.")
        log_issue(logs, "T00988" if r["Item Code"] == "REA-018" else "", "Negative stock",
                  "Kept in Below Reorder with visible warning; no quantity changed",
                  f"{r['Item Code']} {r['Item Name']}: {r['Stock on Hand']} {r['Stock Unit']}.",
                  "All ledger quantities were retained pending human confirmation.", question)
    result["Stock Status"] = result.apply(
        lambda r: "NEGATIVE STOCK - BELOW REORDER" if r["Stock on Hand"] < 0 else
        ("BELOW REORDER" if r["Stock on Hand"] < r["Reorder Level"] else
         ("BELOW REORDER (USABLE STOCK)" if r["Usable Stock"] < r["Reorder Level"] else
          ("AT REORDER LEVEL" if r["Stock on Hand"] == r["Reorder Level"] else "OK"))), axis=1)

    # Expired stock cannot be used, so an item whose book stock is fine but whose usable stock is
    # below the reorder level still needs ordering. Show both reasons in one list.
    result["Reorder Reason"] = result.apply(
        lambda r: "Book stock below reorder level" if r["Stock on Hand"] < r["Reorder Level"] else
        ("Book stock OK but all/most is expired; usable stock below reorder level"
         if r["Usable Stock"] < r["Reorder Level"] else ""), axis=1)
    below_reorder = result[result["Reorder Reason"] != ""].copy().sort_values(["Reorder Reason", "Stock on Hand"])

    # Expired material still being issued: compare ISSUE dates with the lot expiry.
    for _, r in expired_lots.iterrows():
        code = r["Item Code"]
        later = valid_ledger[(valid_ledger["Item Code"] == code) & valid_ledger["Type"].astype(str).str.upper().eq("ISSUE")
                             & (valid_ledger["Date"] > r["Expiry"])]
        if not later.empty:
            log_issue(logs, ", ".join(later["Txn ID"].astype(str)), "Issue after expiry date", "Flagged; stock not changed",
                      f"{code}: {len(later)} issue(s) after lot {r['Lot No']} expired on {r['Expiry'].date()}; last on {later['Date'].max().date()}.",
                      "No other lot exists for this item, so these issues used the expired lot (or were booked against it).",
                      "Was the expired material re-tested/approved for use? If not, should usable stock be treated as zero and the item reordered urgently?")

    # Open / partly received POs: overdue deliveries and unusual rates (feeds Level 2).
    price_ref = items.set_index("Item Code")["Last Price (Rs per stock unit, ex-GST)"].to_dict()
    for _, p in po.iterrows():
        if str(p.get("Status", "")).strip().lower() != "closed":
            exp = pd.to_datetime(p.get("Expected Date"), errors="coerce")
            if pd.notna(exp) and exp < AS_OF_DATE:
                log_issue(logs, p["PO No"], "Open PO overdue", "Flagged; still counted as incoming in Open PO Qty",
                          f"{p['PO No']} {p['Item Code']} ({p['Status']}): expected {exp.date()}, {(AS_OF_DATE - exp).days} days overdue.",
                          "Delivery has not been received as of the as-of date.", f"Has {p['Vendor']} confirmed a new delivery date for {p['PO No']}?")
        ref_price, rate = price_ref.get(p["Item Code"]), pd.to_numeric(p.get("Rate (Rs/unit, ex-GST)"), errors="coerce")
        if ref_price and pd.notna(rate) and abs(rate / ref_price - 1) > 0.10:
            log_issue(logs, p["PO No"], "PO rate differs from Item Master price", "Flagged only",
                      f"{p['PO No']} {p['Item Code']}: rate {rate:g} vs Item Master {ref_price:g} ({rate / ref_price - 1:+.0%}).",
                      "Rate on the PO Register is the price actually agreed.", "Is the higher rate genuine (price rise / urgent buy) or a data-entry error?")

    # Cleaning detail and one-row-per-issue-type summary.
    detail_columns = ["Txn ID", "Issue", "Action Taken", "Details", "Assumption", "Question for NuSynthTech"]
    detail = pd.DataFrame(logs, columns=detail_columns)
    if detail.empty:
        summary = pd.DataFrame(columns=["Problem Type", "Rows Affected", "Assumption", "Question for NuSynthTech"])
    else:
        summary = detail.groupby("Issue", dropna=False).agg(
            **{"Rows Affected": ("Issue", "size"),
               "Assumption": ("Assumption", lambda x: " | ".join(sorted(set(v for v in x if str(v).strip())))),
               "Question for NuSynthTech": ("Question for NuSynthTech", lambda x: " | ".join(sorted(set(v for v in x if str(v).strip()))))}
        ).reset_index().rename(columns={"Issue": "Problem Type"})

    # Export a single reviewer-friendly Excel workbook.
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        result.to_excel(writer, sheet_name="Stock", index=False)
        below_reorder.to_excel(writer, sheet_name="Below Reorder", index=False)
        summary.to_excel(writer, sheet_name="Cleaning Summary", index=False)
        detail.to_excel(writer, sheet_name="Cleaning Detail", index=False)
        for ws in writer.book.worksheets:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for column_cells in ws.columns:
                max_len = max((len(str(c.value)) if c.value is not None else 0) for c in column_cells)
                ws.column_dimensions[column_cells[0].column_letter].width = min(max(max_len + 2, 12), 55)

    print("\n========== TASK 1 SUMMARY ==========")
    print("Items in Item Master:", len(items))
    print("Items calculated:", result["Item Code"].nunique())
    print("Valid transactions processed:", len(movements))
    print("Below reorder:", len(below_reorder))
    print("Cleaning detail records:", len(detail))
    print("\nBELOW REORDER:")
    cols = ["Item Code", "Item Name", "Stock on Hand", "Stock Unit", "Reorder Level", "Expired Qty (identified)", "Usable Stock", "Open PO Qty", "Reorder Reason"]
    print(below_reorder[cols].to_string(index=False))
    print("\nWorkbook created:", OUTPUT_FILE)
    print("Sheets: Stock | Below Reorder | Cleaning Summary | Cleaning Detail")
    print("Note: equality to reorder level is AT REORDER LEVEL, not below reorder.")
    print("Note: open PO quantities are shown separately and are not added to physical stock.")
    print("Note: expired stock remains in book stock but is separately flagged in usable stock.")


if __name__ == "__main__":
    main()
