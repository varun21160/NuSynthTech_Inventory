"""NuSynthTech Lab Inventory & Purchase Automation — Level 4 Working Tool.

Run locally:
    streamlit run app.py
"""
from __future__ import annotations

import io
import tempfile
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st

from src.db import (
    add_lab_request_rows,
    cancel_or_close_request,
    draft_purchase_order,
    get_activity_log_df,
    get_data_quality_df,
    get_expired_lots_df,
    get_items_dict,
    get_ledger_df,
    get_live_stock_df,
    get_purchase_orders_df,
    get_quotes_df,
    get_requests_df,
    get_vendors_df,
    init_db,
    is_db_initialized,
    issue_material,
    receive_grn,
    record_return_or_adjustment,
    resolve_lab_request,
    update_po_status,
)
from src.inventory_engine import (
    AS_OF_DATE,
    DATA_FILE,
    GST_RATE,
    convert_to_stock_unit,
    parse_whatsapp_message,
    validate_workbook,
)

RUNTIME_WORKBOOK_PATH = Path(tempfile.gettempdir()) / "nusynthtech_runtime" / "uploaded_data_pack.xlsx"

st.set_page_config(
    page_title="NuSynthTech Stores & Purchase Desk",
    page_icon="🧪",
    layout="wide",
    initial_sidebar_state="expanded",
)

# First-run initialization: preserve existing DB; only seed when uninitialized
if not is_db_initialized():
    seed_source = DATA_FILE if DATA_FILE.exists() else (RUNTIME_WORKBOOK_PATH if RUNTIME_WORKBOOK_PATH.exists() else None)
    if seed_source is not None:
        try:
            init_db(data_file=seed_source, force_reset=False)
        except Exception as exc:
            st.error(f"Failed to initialize database from `{seed_source.name}`: {exc}")
            st.stop()
    else:
        st.title("🧪 NuSynthTech Stores & Purchase Desk")
        st.info(
            "**First-Run Setup:** The source Data Pack workbook is not stored in this public repository. "
            "Please upload the original **NuSynthTech Data Pack (.xlsx)** to initialize the local runtime database."
        )
        uploaded = st.file_uploader(
            "Upload NuSynthTech Data Pack (.xlsx)",
            type=["xlsx"],
            help="Must contain: Item Master, Vendor Master, Stock Ledger, PO Register, Vendor Quotes, Lab Requests.",
        )
        if uploaded is not None:
            ok, msg = validate_workbook(uploaded)
            if not ok:
                st.error(f"Invalid workbook: {msg}")
            else:
                try:
                    RUNTIME_WORKBOOK_PATH.parent.mkdir(parents=True, exist_ok=True)
                    RUNTIME_WORKBOOK_PATH.write_bytes(uploaded.getvalue())
                    init_db(data_file=RUNTIME_WORKBOOK_PATH, force_reset=False)
                    st.success("Workbook validated and database initialized! Loading app...")
                    st.rerun()
                except Exception as exc:
                    st.error(f"Initialization failed: {exc}")
        st.stop()

# Subtle clean styling for non-technical readability
st.markdown(
    """
    <style>
    .block-container { padding-top: 1.5rem; padding-bottom: 2rem; }
    .status-pill {
        display: inline-block; padding: 2px 10px; border-radius: 12px;
        font-size: 0.82rem; font-weight: 600;
    }
    .pill-green { background-color: #d1fae5; color: #065f46; }
    .pill-amber { background-color: #fef3c7; color: #92400e; }
    .pill-red { background-color: #fee2e2; color: #991b1b; }
    .pill-blue { background-color: #dbeafe; color: #1e40af; }
    </style>
    """,
    unsafe_allow_html=True,
)


def _export_live_workbook() -> bytes:
    """Generate a live Excel export of the current operational state."""
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        get_live_stock_df().to_excel(writer, sheet_name="Live Stock", index=False)
        get_requests_df().to_excel(writer, sheet_name="Lab Requests", index=False)
        get_purchase_orders_df().to_excel(writer, sheet_name="Purchase Orders", index=False)
        get_ledger_df(limit=2000).to_excel(writer, sheet_name="Stock Ledger", index=False)
        get_data_quality_df().to_excel(writer, sheet_name="Data Quality Log", index=False)
        get_activity_log_df(limit=500).to_excel(writer, sheet_name="Activity Log", index=False)
    buf.seek(0)
    return buf.getvalue()


def _best_quote_hint(item_code: str, quotes_df: pd.DataFrame) -> str | None:
    sub = quotes_df[quotes_df["item_code"] == item_code].sort_values("rate_ex_gst")
    if sub.empty:
        return None
    top = sub.iloc[0]
    return (
        f"Quote {top['quote_id']} ({top['vendor_name']}): Rs {top['rate_ex_gst']:,.2f}/{top['stock_unit']} ex-GST "
        f"[{top['pack_description']}; {top['freight_terms']}]"
    )


# ---------------------------------------------------------------------------
# SIDEBAR — Role Switcher, Guide, Demo Reset
# ---------------------------------------------------------------------------
with st.sidebar:
    st.title("🧪 NuSynthTech")
    st.caption("Lab Stores & Purchase Desk (Level 4)")

    role = st.radio(
        "Active User Role",
        ["Storekeeper (Manju)", "Purchase Manager (Approver)"],
        help="Switch roles to test both storekeeper operations and manager PO approvals.",
    )
    is_approver = role.startswith("Purchase Manager")
    actor_name = "Purchase Manager" if is_approver else "Stores - Manju"

    st.divider()
    st.markdown(
        """
        **How this tool works:**
        1. **Request comes in** (WhatsApp paste or simple form)
        2. **Stock is checked** automatically (excluding expired lots)
        3. **Material is issued** *or* a **PO is drafted**
        4. **Manager approves** the PO
        5. **Goods arrive (GRN)** and **stock updates** live
        """
    )
    st.divider()
    st.caption(f"Baseline planning date: **{AS_OF_DATE.strftime('%d-%b-%Y')}**")
    st.download_button(
        "⬇️ Export Live Excel Report",
        data=_export_live_workbook(),
        file_name=f"NuSynthTech_Live_Inventory_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        width="stretch",
    )
    with st.expander("🔄 Reset Demo Data"):
        st.warning("Restores all stock, requests, POs, and ledger rows back to the 1-Dec-2026 baseline.")
        confirm_reset = st.checkbox("I confirm overwriting the current runtime database", key="confirm_db_reset")
        if st.button("Reset to 1-Dec-2026 Baseline", type="secondary", width="stretch", disabled=not confirm_reset):
            reset_source = DATA_FILE if DATA_FILE.exists() else (RUNTIME_WORKBOOK_PATH if RUNTIME_WORKBOOK_PATH.exists() else None)
            if reset_source is None:
                st.error("No source workbook found. Upload the Data Pack first.")
            else:
                try:
                    init_db(data_file=reset_source, force_reset=True)
                    st.session_state.pop("parsed_preview", None)
                    st.success("Database reset to 1-Dec-2026 baseline.")
                    st.rerun()
                except Exception as exc:
                    st.error(f"Reset failed: {exc}")

# Load live data
stock_df = get_live_stock_df()
items_dict = get_items_dict()
vendors_df = get_vendors_df()
requests_df = get_requests_df()
pos_df = get_purchase_orders_df()
quotes_df = get_quotes_df()

# ---------------------------------------------------------------------------
# HEADER & LIVE KPI STRIP
# ---------------------------------------------------------------------------
st.markdown(
    f"### NuSynthTech Stores & Purchase Desk &nbsp; "
    f"<span class='status-pill pill-blue'>Role: {role}</span>",
    unsafe_allow_html=True,
)

actionable_reqs = requests_df[requests_df["request_status"].isin(["Ready to Issue", "Needs Human Check"])]
needs_check_cnt = int((requests_df["request_status"] == "Needs Human Check").sum())
below_reorder_df = stock_df[stock_df["stock_status"].str.contains("BELOW|NEGATIVE")]
pending_pos_df = pos_df[pos_df["status"].isin(["Draft", "Pending Approval", "On Hold - Check Needed"])]
open_pos_df = pos_df[pos_df["status"].isin(["Approved", "Open", "Partially received", "Partially Received"])]

k1, k2, k3, k4 = st.columns(4)
k1.metric(
    "Open Lab Requests",
    len(actionable_reqs),
    delta=f"{needs_check_cnt} need check" if needs_check_cnt else "All clear",
    delta_color="off",
)
k2.metric(
    "Items Below Reorder",
    len(below_reorder_df),
    delta=f"{int((stock_df['expired_qty'] > 0).sum())} with expired lots",
    delta_color="inverse",
)
k3.metric(
    "POs Awaiting Approval",
    len(pending_pos_df),
    delta=f"Rs {pending_pos_df['line_value_ex_gst'].sum():,.0f} ex-GST",
    delta_color="off",
)
k4.metric(
    "Approved / Open POs (GRN Due)",
    len(open_pos_df),
    delta=f"{len(open_pos_df[open_pos_df['status'] == 'Approved'])} newly approved",
    delta_color="off",
)

# Show quick post-issue reorder prompt if triggered in previous action
if st.session_state.get("post_issue_alert"):
    alert = st.session_state["post_issue_alert"]
    st.warning(
        f"**Post-Issue Reorder Alert:** `{alert['item_code']}` ({alert['item_name']}) usable stock is now "
        f"**{alert['usable']:g} {alert['unit']}** (below reorder level of {alert['reorder_level']:g} {alert['unit']}). "
        f"Open PO qty: {alert['open_po']:g} {alert['unit']}."
    )
    c_a, c_b = st.columns([1, 3])
    if c_a.button("Draft Reorder PO Now", key="btn_post_issue_po", type="primary"):
        item_meta = items_dict[alert["item_code"]]
        res = draft_purchase_order(
            vendor_code=item_meta["preferred_vendor"],
            item_code=alert["item_code"],
            qty=float(item_meta["reorder_qty"]),
            rate_ex_gst=float(item_meta["last_price"]),
            rate_basis="Item Master last price (ex-GST)",
            rationale=f"Triggered after issue {alert['txn_id']}: usable stock {alert['usable']:g} < reorder level {alert['reorder_level']:g}.",
            drafted_by=actor_name,
        )
        st.session_state.pop("post_issue_alert", None)
        st.success(f"Drafted **{res['po_no']}** ({res['status']}) — expected {res['expected_date']}.")
        st.rerun()
    if c_b.button("Dismiss Alert", key="btn_dismiss_post_issue"):
        st.session_state.pop("post_issue_alert", None)
        st.rerun()

tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "📥 Requests & Issue Desk",
    "📦 Live Stock & Reorder Alerts",
    "🛒 Purchase Orders & Approvals",
    "💰 Quote Comparison",
    "🔍 Audit Trail & Data Quality",
])

# ===========================================================================
# TAB 1: INCOMING REQUESTS & ISSUE DESK
# ===========================================================================
with tab1:
    with st.expander("➕ Log a New Lab Request (WhatsApp Message or Simple Form)", expanded=False):
        intake_mode = st.radio(
            "Input Method",
            ["💬 Paste WhatsApp Message (AI / Rule Parser)", "📝 Simple Request Form"],
            horizontal=True,
        )

        if intake_mode.startswith("💬"):
            st.caption("Paste a messy WhatsApp message from a scientist. The parser splits items, converts g/mL to stock units, resolves dates, and flags anything unclear.")
            s1, s2, s3 = st.columns(3)
            if s1.button("Sample: Multi-item + g->kg"):
                st.session_state["wa_msg"] = "Need 3L Acetone and 500g K2CO3 for RD-102 tomorrow"
                st.session_state["wa_sender"] = "Anitha"
            if s2.button("Sample: Out-of-stock / Expired THF"):
                st.session_state["wa_msg"] = "Need 10 L THF for RD-103 by 5 Dec"
                st.session_state["wa_sender"] = "Rohit"
            if s3.button("Sample: Ambiguous / Missing Info"):
                st.session_state["wa_msg"] = "Pls send 2 packs TLC plates and 5 kg Celite"
                st.session_state["wa_sender"] = "Kavya"

            c1, c2 = st.columns([1, 3])
            wa_sender = c1.text_input("Requester Name", value=st.session_state.get("wa_sender", "Anitha"))
            wa_date = c1.date_input("Message Date", value=AS_OF_DATE.date())
            wa_msg = c2.text_area(
                "WhatsApp Message",
                value=st.session_state.get("wa_msg", ""),
                height=90,
                placeholder="e.g., Need 2L DCM and 500g K2CO3 for RD-101 tomorrow morning pls",
            )
            if st.button("🔍 Parse & Preview Request", type="primary"):
                if not wa_msg.strip():
                    st.error("Please enter a WhatsApp message first.")
                else:
                    parsed = parse_whatsapp_message(wa_msg, pd.Timestamp(wa_date), items_dict)
                    st.session_state["parsed_preview"] = {
                        "requester": wa_sender,
                        "msg_date": wa_date.strftime("%Y-%m-%d"),
                        "message": wa_msg,
                        "items": [vars(p) for p in parsed],
                    }

            if st.session_state.get("parsed_preview"):
                prev = st.session_state["parsed_preview"]
                st.markdown("**Parsed Preview:**")
                prev_df = pd.DataFrame(prev["items"])
                st.dataframe(
                    prev_df[[
                        "item_code", "item_name", "requested_qty", "original_unit",
                        "stock_unit_qty", "stock_unit", "project", "needed_by_date",
                        "request_status", "human_check_flags",
                    ]],
                    width="stretch",
                    hide_index=True,
                )
                if st.button("💾 Save Parsed Request(s) to Queue", type="primary"):
                    add_lab_request_rows(
                        prev["requester"], prev["msg_date"], prev["message"], prev["items"]
                    )
                    st.session_state.pop("parsed_preview", None)
                    st.success("Request saved to the Storekeeper Queue!")
                    st.rerun()
        else:
            item_options = {
                f"{code} — {meta['item_name']} ({meta['stock_unit']})": code
                for code, meta in items_dict.items()
            }
            fc1, fc2, fc3 = st.columns(3)
            sel_label = fc1.selectbox("Select Item", list(item_options.keys()))
            sel_code = item_options[sel_label]
            sel_meta = items_dict[sel_code]
            f_qty = fc2.number_input("Quantity", min_value=0.01, value=1.0, step=0.5)
            allowed_units = [sel_meta["stock_unit"]]
            if sel_meta["stock_unit"] == "L":
                allowed_units = ["L", "mL", "kg", "g"] if sel_meta["density"] else ["L", "mL"]
            elif sel_meta["stock_unit"] == "kg":
                allowed_units = ["kg", "g"]
            f_unit = fc3.selectbox("Unit", allowed_units)

            fc4, fc5, fc6 = st.columns(3)
            f_req = fc4.text_input("Requester", value="Anitha")
            f_proj = fc5.selectbox("Project", ["RD-101", "RD-102", "RD-103", "RD-104"])
            f_need = fc6.date_input("Needed-by Date", value=AS_OF_DATE.date())

            try:
                conv_qty = round(convert_to_stock_unit(f_qty, f_unit, sel_meta["stock_unit"], sel_meta["density"]), 4)
                st.caption(f"Converted to stock unit: **{conv_qty:g} {sel_meta['stock_unit']}**")
            except ValueError as exc:
                conv_qty = None
                st.error(str(exc))

            if st.button("💾 Submit Request", type="primary") and conv_qty is not None:
                add_lab_request_rows(
                    f_req,
                    AS_OF_DATE.strftime("%Y-%m-%d"),
                    f"Form request: {f_qty:g} {f_unit} {sel_meta['item_name']} for {f_proj}",
                    [{
                        "item_code": sel_code,
                        "item_name": sel_meta["item_name"],
                        "requested_qty": f_qty,
                        "original_unit": f_unit,
                        "stock_unit_qty": conv_qty,
                        "stock_unit": sel_meta["stock_unit"],
                        "project": f_proj,
                        "needed_by_date": f_need.strftime("%Y-%m-%d"),
                        "needed_by_basis": "Entered via Storekeeper Form",
                        "request_status": "Active",
                        "human_check_flags": [],
                    }],
                )
                st.success(f"Request logged for {sel_meta['item_name']} ({conv_qty:g} {sel_meta['stock_unit']}).")
                st.rerun()

    st.divider()
    # Request Queue & Processing
    q_filter = st.radio(
        "Filter Request Queue",
        ["Actionable (Ready + Needs Check)", "Ready to Issue", "Needs Human Check", "Issued / PO Drafted / Closed", "All"],
        horizontal=True,
    )
    if q_filter == "Actionable (Ready + Needs Check)":
        view_reqs = requests_df[requests_df["request_status"].isin(["Ready to Issue", "Needs Human Check"])]
    elif q_filter == "Ready to Issue":
        view_reqs = requests_df[requests_df["request_status"] == "Ready to Issue"]
    elif q_filter == "Needs Human Check":
        view_reqs = requests_df[requests_df["request_status"] == "Needs Human Check"]
    elif q_filter == "Issued / PO Drafted / Closed":
        view_reqs = requests_df[~requests_df["request_status"].isin(["Ready to Issue", "Needs Human Check"])]
    else:
        view_reqs = requests_df

    left_col, right_col = st.columns([1.35, 1.0], gap="large")
    with left_col:
        st.subheader("Lab Request Queue")
        if view_reqs.empty:
            st.info("No requests match this filter.")
        else:
            disp_cols = [
                "id", "source_req_no", "requester", "item_code", "item_name",
                "stock_unit_qty", "stock_unit", "project", "needed_by_date", "request_status",
            ]
            st.dataframe(
                view_reqs[disp_cols].rename(columns={
                    "id": "ID", "source_req_no": "Msg#", "requester": "From",
                    "item_code": "Code", "item_name": "Item", "stock_unit_qty": "Qty",
                    "stock_unit": "Unit", "project": "Project", "needed_by_date": "Needed By",
                    "request_status": "Status",
                }),
                width="stretch",
                hide_index=True,
                height=420,
            )

    with right_col:
        st.subheader("Check Stock & Take Action")
        if view_reqs.empty:
            st.caption("Select another filter to process a request.")
        else:
            req_choices = {
                f"ID {r['id']} (Msg #{r['source_req_no']}) — {r['requester']}: {r['item_name']} [{r['request_status']}]": int(r["id"])
                for _, r in view_reqs.iterrows()
            }
            sel_req_label = st.selectbox("Select Request to Process", list(req_choices.keys()))
            req_id = req_choices[sel_req_label]
            req = requests_df[requests_df["id"] == req_id].iloc[0]

            st.markdown(f"**Original WhatsApp Message:** _{req['original_message']}_")
            st.caption(
                f"Requester: **{req['requester']}** | Msg Date: **{req['message_date']}** | "
                f"Project: **{req['project'] or 'Not stated'}** | Needed By: **{req['needed_by_date'] or 'Not stated'}**"
            )

            flags_text = str(req["human_check_flags"] or "").strip()
            if flags_text:
                st.warning(f"**Human Check Required:** {flags_text}")

            # Allow inline resolution / editing if actionable
            if req["request_status"] in ("Needs Human Check", "Ready to Issue"):
                with st.expander("✏️ Edit / Confirm Unclear Details", expanded=(req["request_status"] == "Needs Human Check")):
                    code_list = list(items_dict.keys())
                    default_idx = code_list.index(req["item_code"]) if req["item_code"] in code_list else 0
                    fix_code = st.selectbox(
                        "Confirmed Item",
                        code_list,
                        index=default_idx,
                        format_func=lambda c: f"{c} — {items_dict[c]['item_name']} ({items_dict[c]['stock_unit']})",
                        key=f"fix_code_{req_id}",
                    )
                    fix_unit = items_dict[fix_code]["stock_unit"]
                    default_qty = float(req["stock_unit_qty"]) if pd.notna(req["stock_unit_qty"]) and float(req["stock_unit_qty"]) > 0 else 1.0
                    fix_qty = st.number_input(
                        f"Confirmed Quantity ({fix_unit})",
                        min_value=0.01,
                        value=default_qty,
                        step=0.5,
                        key=f"fix_qty_{req_id}",
                    )
                    proj_opts = ["RD-101", "RD-102", "RD-103", "RD-104"]
                    proj_idx = proj_opts.index(req["project"]) if req["project"] in proj_opts else 0
                    fix_proj = st.selectbox("Confirmed Project", proj_opts, index=proj_idx, key=f"fix_proj_{req_id}")
                    default_need = pd.to_datetime(req["needed_by_date"]).date() if pd.notna(req["needed_by_date"]) else AS_OF_DATE.date()
                    fix_need = st.date_input("Confirmed Needed-by Date", value=default_need, key=f"fix_need_{req_id}")
                    fix_note = st.text_input("Confirmation Note", value="Verified with scientist", key=f"fix_note_{req_id}")

                    b_col1, b_col2 = st.columns(2)
                    if b_col1.button("✅ Confirm & Mark Ready", key=f"btn_resolve_{req_id}", type="primary", width="stretch"):
                        resolve_lab_request(req_id, fix_code, fix_qty, fix_proj, fix_need.strftime("%Y-%m-%d"), actor_name, fix_note)
                        st.success("Request details confirmed — ready for stock check & issue!")
                        st.rerun()
                    if b_col2.button("🚫 Cancel / Mark Duplicate", key=f"btn_cancel_{req_id}", width="stretch"):
                        cancel_or_close_request(req_id, "Cancelled / Closed", actor_name, "Closed or duplicate confirmed by storekeeper")
                        st.info("Request closed.")
                        st.rerun()

            # Live Stock Check for mapped items
            code = req["item_code"]
            if pd.notna(code) and code in items_dict and req["request_status"] in ("Ready to Issue", "Needs Human Check"):
                srow = stock_df[stock_df["item_code"] == code].iloc[0]
                req_qty = float(req["stock_unit_qty"]) if pd.notna(req["stock_unit_qty"]) else None
                usable = float(srow["usable_stock"])
                book = float(srow["book_stock"])
                expired = float(srow["expired_qty"])
                open_po = float(srow["open_po_qty"])
                unit = srow["stock_unit"]

                st.markdown("**Live Stock Check:**")
                m1, m2, m3, m4 = st.columns(4)
                m1.metric("Book Stock", f"{book:g} {unit}")
                m2.metric("Expired (Blocked)", f"{expired:g} {unit}")
                m3.metric("Usable Stock", f"{usable:g} {unit}")
                m4.metric("Open PO", f"{open_po:g} {unit}")

                if req_qty is None:
                    st.info("Confirm quantity above to check availability and issue or draft a PO.")
                elif usable >= req_qty:
                    st.success(f"🟢 **In Stock:** {usable:g} {unit} usable >= {req_qty:g} {unit} requested.")
                    if req["request_status"] == "Needs Human Check":
                        st.caption("Confirm unclear fields above first (or issue directly once verified).")
                    if st.button(f"📤 Issue {req_qty:g} {unit} from Stores", key=f"btn_issue_{req_id}", type="primary", width="stretch"):
                        try:
                            res = issue_material(
                                item_code=code,
                                qty_in_stock_unit=req_qty,
                                project=req["project"] or "Unassigned",
                                requester=req["requester"],
                                entered_by=actor_name,
                                request_id=req_id,
                                remarks=f"Issued for Request ID {req_id}",
                            )
                            st.success(
                                f"Issued **{req_qty:g} {unit}** ({res['txn_id']}). "
                                f"New Usable Stock: **{res['new_usable_stock']:g} {unit}**."
                            )
                            if res["below_reorder"]:
                                st.session_state["post_issue_alert"] = {
                                    "item_code": code,
                                    "item_name": srow["item_name"],
                                    "usable": res["new_usable_stock"],
                                    "reorder_level": res["reorder_level"],
                                    "unit": unit,
                                    "open_po": res["open_po_qty"],
                                    "txn_id": res["txn_id"],
                                }
                            st.rerun()
                        except ValueError as exc:
                            st.error(str(exc))
                else:
                    shortfall = round(req_qty - usable, 4)
                    if book > 0 and expired > 0 and usable == 0:
                        st.error(
                            f"🔴 **Expired Stock Only:** {book:g} {unit} on shelf is expired. "
                            f"Cannot issue to lab; draft a PO for fresh stock."
                        )
                    elif book < 0:
                        st.error(
                            f"🔴 **Negative Book Stock ({book:g} {unit}):** Verify ledger count before issuing or ordering."
                        )
                    else:
                        st.warning(
                            f"🟡 **Shortfall of {shortfall:g} {unit}:** Usable {usable:g} {unit} < Requested {req_qty:g} {unit}."
                        )

                    if usable > 0:
                        if st.button(f"📤 Issue Available {usable:g} {unit} First", key=f"btn_part_issue_{req_id}", width="stretch"):
                            res = issue_material(
                                item_code=code,
                                qty_in_stock_unit=usable,
                                project=req["project"] or "Unassigned",
                                requester=req["requester"],
                                entered_by=actor_name,
                                request_id=req_id,
                                remarks=f"Partial issue for Request ID {req_id} (shortfall {shortfall:g} {unit})",
                            )
                            st.success(f"Issued {usable:g} {unit} ({res['txn_id']}). Now draft a PO below for replenishment.")
                            st.rerun()

                    # Quick Draft PO right inside the request card
                    st.markdown("**Draft Purchase Order for Replenishment:**")
                    item_meta = items_dict[code]
                    q_hint = _best_quote_hint(code, quotes_df)
                    if q_hint:
                        st.caption(f"💡 Best Level-3 Quote: {q_hint}")
                    pref_v = item_meta["preferred_vendor"]
                    v_codes = list(vendors_df["vendor_code"])
                    v_idx = v_codes.index(pref_v) if pref_v in v_codes else 0
                    po_vendor = st.selectbox(
                        "Vendor",
                        v_codes,
                        index=v_idx,
                        format_func=lambda vc: f"{vc} — {vendors_df.set_index('vendor_code').loc[vc, 'vendor_name']}",
                        key=f"po_v_{req_id}",
                    )
                    suggested_qty = max(float(item_meta["reorder_qty"]), shortfall)
                    po_qty = st.number_input(f"Order Qty ({unit})", min_value=0.1, value=suggested_qty, step=1.0, key=f"po_q_{req_id}")
                    po_rate = st.number_input("Rate (Rs/unit, ex-GST)", min_value=1.0, value=float(item_meta["last_price"]), step=10.0, key=f"po_r_{req_id}")
                    if st.button("🛒 Draft Purchase Order", key=f"btn_draft_po_{req_id}", type="primary", width="stretch"):
                        res = draft_purchase_order(
                            vendor_code=po_vendor,
                            item_code=code,
                            qty=po_qty,
                            rate_ex_gst=po_rate,
                            rate_basis="Item Master / Storekeeper entry (ex-GST)",
                            rationale=f"Triggered by Request ID {req_id} ({req['requester']}): usable {usable:g} < requested {req_qty:g} {unit}.",
                            drafted_by=actor_name,
                            linked_request_id=req_id,
                        )
                        st.success(f"Drafted **{res['po_no']}** ({res['status']}) — send to Purchase Manager for approval.")
                        st.rerun()
            elif req["request_status"] in ("Ready to Issue", "Needs Human Check"):
                st.info("Item is not yet mapped to an Item Master code (e.g., Celite or CDCl3). Map or close above.")
            else:
                st.info(f"This request is currently **{req['request_status']}**.")
                if pd.notna(req["issue_txn_id"]):
                    st.caption(f"Issued via Transaction `{req['issue_txn_id']}` ({req['issued_qty']} {req['stock_unit']}).")
                if pd.notna(req["linked_po_no"]):
                    st.caption(f"Linked Purchase Order: `{req['linked_po_no']}`.")


# ===========================================================================
# TAB 2: LIVE STOCK & REORDER ALERTS
# ===========================================================================
with tab2:
    st.subheader("🚨 Below-Reorder & Critical Stock Alerts")
    if below_reorder_df.empty:
        st.success("All 55 items have usable stock at or above their reorder level!")
    else:
        alert_view = below_reorder_df[[
            "item_code", "item_name", "stock_unit", "book_stock", "expired_qty",
            "usable_stock", "reorder_level", "reorder_qty", "open_po_qty", "draft_po_qty",
            "preferred_vendor", "stock_status",
        ]].copy()
        st.dataframe(alert_view, width="stretch", hide_index=True)

        ac1, ac2 = st.columns([1.2, 1.0])
        with ac1:
            alert_codes = list(below_reorder_df["item_code"])
            pick_code = st.selectbox(
                "Quick-Draft PO for Below-Reorder Item",
                alert_codes,
                format_func=lambda c: f"{c} — {items_dict[c]['item_name']} (Usable: {stock_df.set_index('item_code').loc[c, 'usable_stock']:g}, Open PO: {stock_df.set_index('item_code').loc[c, 'open_po_qty']:g}, Draft PO: {stock_df.set_index('item_code').loc[c, 'draft_po_qty']:g})",
            )
            pick_row = stock_df[stock_df["item_code"] == pick_code].iloc[0]
            if float(pick_row["open_po_qty"]) > 0:
                st.info(f"ℹ️ `{pick_code}` already has **{pick_row['open_po_qty']:g} {pick_row['stock_unit']}** on an Open PO. Expedite delivery in the PO tab instead of double-ordering.")
            elif float(pick_row["draft_po_qty"]) > 0:
                st.info(f"ℹ️ `{pick_code}` already has **{pick_row['draft_po_qty']:g} {pick_row['stock_unit']}** in Draft/Pending Approval POs.")
            if st.button(f"🛒 Draft Standard Reorder PO ({pick_row['reorder_qty']:g} {pick_row['stock_unit']})", key="btn_alert_po"):
                res = draft_purchase_order(
                    vendor_code=pick_row["preferred_vendor"],
                    item_code=pick_code,
                    qty=float(pick_row["reorder_qty"]),
                    rate_ex_gst=float(pick_row["last_price"]),
                    rate_basis="Item Master last price (ex-GST)",
                    rationale=f"Reorder alert: usable {pick_row['usable_stock']:g} < reorder level {pick_row['reorder_level']:g}.",
                    drafted_by=actor_name,
                )
                st.success(f"Drafted **{res['po_no']}** ({res['status']}).")
                st.rerun()

        with ac2:
            with st.expander("🧹 Expired Lots & Physical Count Fixes (Return / Adjust)"):
                exp_lots = get_expired_lots_df()
                if not exp_lots.empty:
                    st.caption("Active Expired Lots in Store:")
                    st.dataframe(exp_lots[["item_code", "lot_no", "expiry", "remaining_qty", "status"]], width="stretch", hide_index=True)
                    lot_choices = {
                        f"{r['item_code']} — Lot {r['lot_no']} ({r['remaining_qty']:g} {items_dict[r['item_code']]['stock_unit']})": r
                        for _, r in exp_lots.iterrows()
                    }
                    sel_lot_lbl = st.selectbox("Select Expired Lot to Write Off / Dispose", list(lot_choices.keys()))
                    sel_lot = lot_choices[sel_lot_lbl]
                    if st.button("🗑️ Write Off Expired Lot from Book Stock"):
                        tid = record_return_or_adjustment(
                            "ADJUST",
                            sel_lot["item_code"],
                            -float(sel_lot["remaining_qty"]),
                            actor_name,
                            lot_no=sel_lot["lot_no"],
                            remarks=f"QA-approved disposal of expired lot {sel_lot['lot_no']}",
                        )
                        st.success(f"Expired lot written off ({tid}). Book stock and expired balance updated.")
                        st.rerun()

                st.divider()
                st.caption("Record Lab Return or Stock Adjustment (e.g. REA-018 physical count):")
                adj_type = st.selectbox("Transaction Type", ["RETURN", "ADJUST"])
                adj_code = st.selectbox(
                    "Item",
                    list(items_dict.keys()),
                    index=list(items_dict.keys()).index("REA-018") if "REA-018" in items_dict else 0,
                    format_func=lambda c: f"{c} — {items_dict[c]['item_name']} ({items_dict[c]['stock_unit']})",
                    key="adj_item_code",
                )
                adj_qty = st.number_input(
                    "Quantity Delta (positive for return / add; negative for shortage)",
                    value=23.4 if adj_type == "ADJUST" and adj_code == "REA-018" else 1.0,
                    step=0.5,
                )
                adj_reason = st.text_input("Reason / Reference", value="T00988 confirmed 2.6 kg instead of 26 kg" if adj_code == "REA-018" else "Unused material returned")
                if st.button("💾 Record Stock Movement"):
                    tid = record_return_or_adjustment(adj_type, adj_code, adj_qty, actor_name, remarks=adj_reason)
                    st.success(f"Recorded {adj_type} **{tid}** for {adj_code} ({adj_qty:+g}).")
                    st.rerun()

    st.divider()
    st.subheader("📋 Complete 55-Item Live Inventory")
    fc1, fc2, fc3 = st.columns([2, 1, 1])
    search_q = fc1.text_input("Search by Item Code or Name", placeholder="e.g., Acetone, SOL-001, Gloves")
    cat_filter = fc2.selectbox("Category", ["All"] + sorted(stock_df["category"].dropna().unique().tolist()))
    st_filter = fc3.selectbox("Stock Status", ["All"] + sorted(stock_df["stock_status"].unique().tolist()))

    filtered_stock = stock_df.copy()
    if search_q.strip():
        q = search_q.strip().lower()
        filtered_stock = filtered_stock[
            filtered_stock["item_code"].str.lower().str.contains(q)
            | filtered_stock["item_name"].str.lower().str.contains(q)
        ]
    if cat_filter != "All":
        filtered_stock = filtered_stock[filtered_stock["category"] == cat_filter]
    if st_filter != "All":
        filtered_stock = filtered_stock[filtered_stock["stock_status"] == st_filter]

    st.dataframe(
        filtered_stock[[
            "item_code", "item_name", "category", "stock_unit", "book_stock",
            "expired_qty", "usable_stock", "reorder_level", "open_po_qty",
            "preferred_vendor", "storage_class", "stock_status",
        ]],
        width="stretch",
        hide_index=True,
        height=460,
    )


# ===========================================================================
# TAB 3: PURCHASE ORDERS, APPROVALS & GRN RECEIVING
# ===========================================================================
with tab3:
    st.subheader("1️⃣ Draft & Pending Approval Purchase Orders")
    if not is_approver:
        st.info("You are viewing as **Storekeeper (Manju)**. Switch to **Purchase Manager (Approver)** in the left sidebar to approve or reject POs.")

    if pending_pos_df.empty:
        st.success("No POs waiting for approval.")
    else:
        # Vendor MOQ grouping summary
        v_grp = (
            pending_pos_df.groupby(["vendor_code", "vendor_name"], as_index=False)
            .agg(
                draft_lines=("po_no", "count"),
                items=("item_code", lambda s: ", ".join(s)),
                total_value_ex_gst=("line_value_ex_gst", "sum"),
            )
            .merge(vendors_df[["vendor_code", "min_order_value", "lead_time_days", "payment_terms"]], on="vendor_code", how="left")
        )
        v_grp["moq_check"] = v_grp.apply(
            lambda r: "Meets MOQ" if r["total_value_ex_gst"] >= float(r["min_order_value"] or 0) else f"Below MOQ by Rs {float(r['min_order_value']) - r['total_value_ex_gst']:,.0f}",
            axis=1,
        )
        st.caption("Grouped by Vendor (checking Vendor Minimum Order Values):")
        st.dataframe(v_grp, width="stretch", hide_index=True)

        st.markdown("**Review & Approve Individual Draft POs:**")
        for _, p in pending_pos_df.iterrows():
            with st.container(border=True):
                c1, c2, c3 = st.columns([2.2, 1.3, 1.2])
                c1.markdown(f"**{p['po_no']}** — `{p['item_code']}` **{p['item_name']}**")
                c1.caption(f"Vendor: **{p['vendor_name']}** ({p['vendor_code']}) | Expected: **{p['expected_date']}** | Status: **{p['status']}**")
                c1.caption(f"Rationale: {p['rationale']}")
                qh = _best_quote_hint(p["item_code"], quotes_df)
                if qh:
                    c1.caption(f"💡 {qh}")

                c2.metric("Order Qty", f"{p['qty']:g} {p['unit']}")
                c2.caption(f"Rate: Rs {p['rate_ex_gst']:,.2f}/{p['unit']} | **Total: Rs {p['line_value_ex_gst']:,.2f}** ex-GST")
                if p["notes"]:
                    c2.caption(f"Note: {p['notes']}")

                if is_approver:
                    if c3.button("✅ Approve PO", key=f"app_{p['po_no']}", type="primary", width="stretch"):
                        update_po_status(p["po_no"], "Approved", actor_name, "Approved by Purchase Manager")
                        st.success(f"{p['po_no']} approved and ready for vendor dispatch / GRN.")
                        st.rerun()
                    b1, b2 = c3.columns(2)
                    if b1.button("⏸️ Hold", key=f"hold_{p['po_no']}", width="stretch"):
                        update_po_status(p["po_no"], "On Hold - Check Needed", actor_name, "Placed on hold by Purchase Manager")
                        st.rerun()
                    if b2.button("❌ Reject", key=f"rej_{p['po_no']}", width="stretch"):
                        update_po_status(p["po_no"], "Rejected", actor_name, "Rejected by Purchase Manager")
                        st.rerun()
                else:
                    c3.caption("🔒 Approval requires Purchase Manager role.")

    with st.expander("➕ Create a Custom Draft Purchase Order"):
        cc1, cc2, cc3, cc4 = st.columns(4)
        new_po_code = cc1.selectbox(
            "Item",
            list(items_dict.keys()),
            format_func=lambda c: f"{c} — {items_dict[c]['item_name']}",
            key="custom_po_item",
        )
        meta = items_dict[new_po_code]
        v_list = list(vendors_df["vendor_code"])
        v_def = v_list.index(meta["preferred_vendor"]) if meta["preferred_vendor"] in v_list else 0
        new_po_vendor = cc2.selectbox(
            "Vendor",
            v_list,
            index=v_def,
            format_func=lambda vc: f"{vc} — {vendors_df.set_index('vendor_code').loc[vc, 'vendor_name']}",
            key="custom_po_vendor",
        )
        new_po_qty = cc3.number_input(f"Qty ({meta['stock_unit']})", min_value=0.5, value=float(meta["reorder_qty"]), step=1.0, key="custom_po_qty")
        new_po_rate = cc4.number_input("Rate (Rs/unit ex-GST)", min_value=1.0, value=float(meta["last_price"]), step=5.0, key="custom_po_rate")
        new_po_reason = st.text_input("Order Justification", value="Manual replenishment draft", key="custom_po_reason")
        if st.button("📝 Save Draft PO", type="primary"):
            res = draft_purchase_order(
                vendor_code=new_po_vendor,
                item_code=new_po_code,
                qty=new_po_qty,
                rate_ex_gst=new_po_rate,
                rate_basis="Manual entry (ex-GST)",
                rationale=new_po_reason,
                drafted_by=actor_name,
            )
            st.success(f"Created **{res['po_no']}** ({res['status']}).")
            st.rerun()

    st.divider()
    st.subheader("2️⃣ Approved & Open POs — Receive Goods (GRN) & Update Stock")
    if open_pos_df.empty:
        st.info("No open or approved POs awaiting delivery.")
    else:
        st.dataframe(
            open_pos_df[[
                "po_no", "po_date", "vendor_name", "item_code", "item_name",
                "qty", "received_qty", "unit", "expected_date", "status", "approved_by",
            ]],
            width="stretch",
            hide_index=True,
        )
        with st.container(border=True):
            st.markdown("**Record Goods Received Note (GRN):**")
            grn_choices = {
                f"{r['po_no']} — {r['item_code']} {r['item_name']} (Remaining: {max(float(r['qty']) - float(r['received_qty']), 0):g} {r['unit']})": r["po_no"]
                for _, r in open_pos_df.iterrows()
            }
            gc1, gc2, gc3, gc4 = st.columns(4)
            sel_grn_lbl = gc1.selectbox("Select Approved / Open PO", list(grn_choices.keys()))
            sel_po_no = grn_choices[sel_grn_lbl]
            sel_po_row = open_pos_df[open_pos_df["po_no"] == sel_po_no].iloc[0]
            rem_qty = max(float(sel_po_row["qty"]) - float(sel_po_row["received_qty"]), 0.1)

            rec_qty = gc2.number_input(f"Qty Received ({sel_po_row['unit']})", min_value=0.01, value=rem_qty, step=1.0)
            lot_no = gc3.text_input("Lot No", value=f"L{221 + len(pos_df) % 100}")
            item_shelf = items_dict[sel_po_row["item_code"]]["shelf_life_months"] or 24
            default_exp = (pd.Timestamp.now() + pd.DateOffset(months=int(item_shelf))).date()
            exp_date = gc4.date_input("Expiry Date", value=default_exp)

            if st.button("📦 Receive GRN & Update Stock", type="primary"):
                res = receive_grn(
                    po_no=sel_po_no,
                    received_now_qty=rec_qty,
                    lot_no=lot_no,
                    expiry_date=exp_date.strftime("%Y-%m-%d"),
                    entered_by=actor_name,
                )
                st.success(
                    f"Recorded **{res['grn_no']}** ({res['txn_id']})! Added **+{res['added_stock_units']:g}** stock units. "
                    f"PO `{sel_po_no}` is now **{res['new_po_status']}**."
                )
                st.rerun()

    with st.expander("📁 Closed / Rejected PO Register History"):
        hist_pos = pos_df[pos_df["status"].isin(["Closed", "Rejected"])]
        st.dataframe(
            hist_pos[["po_no", "po_date", "vendor_name", "item_code", "item_name", "qty", "received_qty", "unit", "rate_ex_gst", "status", "grn_ref"]],
            width="stretch",
            hide_index=True,
        )


# ===========================================================================
# TAB 4: LEVEL 3 VENDOR QUOTE COMPARISON & LANDED COST CALCULATOR
# ===========================================================================
with tab4:
    st.subheader("Normalized Vendor Quote Comparison (Level 3)")
    st.caption("All 4 quotes (email, WhatsApp, website screenshot, PDF) normalized to Rs per Item Master stock unit, ex-GST and incl-GST (18%).")
    st.dataframe(
        quotes_df[[
            "quote_id", "vendor_name", "item_code", "item_name", "stock_unit",
            "raw_price", "raw_unit", "tax_basis", "rate_ex_gst", "rate_incl_gst",
            "moq_rule", "lead_delivery", "freight_terms", "payment_terms", "price_rank",
        ]],
        width="stretch",
        hide_index=True,
    )

    st.divider()
    st.subheader("🧮 Landed Cost & MOQ Check Calculator")
    quoted_items = sorted(quotes_df["item_code"].dropna().unique().tolist())
    if not quoted_items:
        st.info("No normalized vendor quotes are loaded in this environment yet.")
    else:
        lc1, lc2 = st.columns(2)
        calc_code = lc1.selectbox(
            "Item to Compare",
            quoted_items,
            format_func=lambda c: f"{c} — {items_dict[c]['item_name']} ({items_dict[c]['stock_unit']})",
        )
        calc_qty = lc2.number_input(
            f"Planned Order Quantity ({items_dict[calc_code]['stock_unit']})",
            min_value=1.0,
            value=float(items_dict[calc_code]["reorder_qty"]),
            step=5.0,
        )
        sub_q = quotes_df[quotes_df["item_code"] == calc_code].copy()
        rows_calc = []
        for _, q in sub_q.iterrows():
            eff_qty = max(calc_qty, float(q["moq_stock_units"])) if pd.notna(q["moq_stock_units"]) and q["quote_id"] == "Q2" else calc_qty
            prod_ex = round(eff_qty * float(q["rate_ex_gst"]), 2)
            prod_incl = round(prod_ex * (1 + GST_RATE), 2)
            freight = 0.0
            freight_note = q["freight_terms"]
            if q["quote_id"] == "Q1":
                freight = 0.0 if prod_ex > 25000 else 600.0
            elif q["quote_id"] == "Q2":
                freight = 2500.0
            elif q["quote_id"] == "Q3":
                freight = 0.0 if prod_incl > 2000 else 250.0
            else:
                freight_note = "Ex-works Hyderabad; freight at actuals (excluded)"
            rows_calc.append({
                "Quote": q["quote_id"],
                "Vendor": q["vendor_name"],
                "Effective Qty": eff_qty,
                "MOQ Note": "Adjusted to 200 L drum MOQ" if eff_qty > calc_qty else q["moq_rule"],
                "Product (ex-GST)": prod_ex,
                "Product (incl-GST 18%)": prod_incl,
                "Estimated Freight (Rs)": freight,
                "Estimated Total Landed (Rs)": round(prod_incl + freight, 2),
                "Freight / Terms": freight_note,
            })
        st.dataframe(pd.DataFrame(rows_calc).sort_values("Estimated Total Landed (Rs)"), width="stretch", hide_index=True)


# ===========================================================================
# TAB 5: AUDIT TRAIL, LIVE LEDGER & DATA QUALITY
# ===========================================================================
with tab5:
    c_left, c_right = st.columns(2)
    with c_left:
        st.subheader("🕒 Live App Activity Log")
        st.dataframe(get_activity_log_df(limit=100), width="stretch", hide_index=True, height=320)
    with c_right:
        st.subheader("🧹 Level 1 Data Quality & Anomaly Log")
        dq_df = get_data_quality_df()
        dq_summary = dq_df.groupby("issue", as_index=False).agg(
            rows_affected=("id", "count"),
            assumption=("assumption", "first"),
            question=("question", "first"),
        )
        st.dataframe(dq_summary, width="stretch", hide_index=True, height=320)

    st.divider()
    st.subheader("📒 Live Stock Ledger (Newest Transactions First)")
    lf1, lf2 = st.columns(2)
    l_code = lf1.selectbox("Filter by Item", ["All"] + list(items_dict.keys()))
    l_type = lf2.selectbox("Filter by Type", ["All", "ISSUE", "GRN", "RETURN", "ADJUST", "OPENING"])
    ledger_view = get_ledger_df(limit=500)
    if l_code != "All":
        ledger_view = ledger_view[ledger_view["item_code"] == l_code]
    if l_type != "All":
        ledger_view = ledger_view[ledger_view["txn_type"] == l_type]
    st.dataframe(
        ledger_view[[
            "txn_id", "txn_date", "txn_type", "item_code", "qty", "unit",
            "stock_unit_qty", "lot_no", "expiry", "project", "ref", "entered_by", "remarks",
        ]],
        width="stretch",
        hide_index=True,
        height=380,
    )
