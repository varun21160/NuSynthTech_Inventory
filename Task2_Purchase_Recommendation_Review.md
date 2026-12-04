# Task 2 — Purchase Recommendation Review

## 1. Task Objective & Recommendation Methodology

- **Objective**: Determine which items require replenishment as of **1-Dec-2026**, draft purchase orders grouped by `Preferred Vendor` with quantities, rates, and expected delivery dates, account for open purchase orders, and document quantity/timing rationale.
- **Output Workbook**: `outputs/Task_2_Draft_Purchase_Orders.xlsx` (`Draft PO Lines`, `Vendor Summary`, `Open PO Follow-up`, `Order Decisions`, `Assumptions`).
- **Methodology**:
  1. **Shortage & Reorder Identification**: An item triggers replenishment when `Usable Stock < Reorder Level` (strictly `<`; items equal to `Reorder Level` are placed on watch). Expired stock is excluded from `Usable Stock`.
  2. **Open PO Deduction**: Outstanding quantities (`Qty - Received Qty`) from `PO Register` are checked before drafting new POs. Where an open PO covers the shortfall, **no duplicate PO** is drafted; instead, the open PO is flagged for expediting.
  3. **Order Quantity**: Uses `Item Master` `Reorder Qty` as the standard replenishment lot. Quantities are **not** artificially inflated solely to meet vendor Minimum Order Value (MOV/MOQ).
  4. **Lead Time & Delivery Date**: `Expected Delivery Date* = 2026-12-01 + Stated Lead Time (days)` (provisional calendar-day estimate).
  5. **Rates**: Uses `Item Master` `Last Price (Rs per stock unit, ex-GST)` as a budgetary estimate (normalized vendor quote comparison is handled in Task 3).
  6. **MOQ / MOV & Discrepancy Holds**: Drafts below a vendor's `Min Order Value (Rs)` or affected by unresolved stock discrepancies (`REA-018`) are placed on `HOLD` for human confirmation.

---

## 2. Purchase Recommendation Review Table

*(Populated strictly from `outputs/Task_2_Draft_Purchase_Orders.xlsx` — `Order Decisions`, `Draft PO Lines`, and `Open PO Follow-up`.)*

| Item code | Item description | Current stock (Book / Usable) | Reorder requirement (Level / Qty) | Existing open PO | Recommended quantity | Vendor | Review status | Reasoning |
|---|---|---|---|---|---|---|---|---|
| **SOL-006** | Tetrahydrofuran | `25.00 L` book / `0.0 L` usable (`25.0 L` expired) | Level `10 L` / Qty `20 L` | `0 L` | `20 L` (`DPO-2026-001`) | `V07` Labmart India | `Draft - ready for approval` | All `25 L` identified as expired (`L106`); usable stock is `0`. Standard reorder qty `20 L` (`Rs 6,400` ex-GST, meets `V07` MOV `Rs 0`, expected `2026-12-03`). |
| **SOL-007** | Acetone | `16.50 L` book / `16.5 L` usable | Level `20 L` / Qty `50 L` | `50 L` (`PO-26-067`, 14 days overdue) | `0 L` (No new PO) | `V01` Sai Chem Traders | `No new PO; expedite PO-26-067` | Below reorder (`16.5 < 20`), but `50 L` remains outstanding on `PO-26-067` (expected `2026-11-17`). Expedite existing PO; do not duplicate. |
| **REA-008** | Sodium borohydride | `2.15 kg` book / `0.0 kg` usable (`2.15 kg` expired) | Level `1 kg` / Qty `2 kg` | `0 kg` | `2 kg` (`DPO-2026-002`) | `V10` Prime Reagents LLP | `Draft - ready for approval` | All `2.15 kg` identified as expired (`L123`); usable stock is `0`. Standard reorder qty `2 kg` (`Rs 8,400` ex-GST; combined with `REA-020` meets `V10` MOV `Rs 8,000`, expected `2026-12-07`). |
| **REA-009** | Phosphorus oxychloride | `2.60 L` book / `2.6 L` usable | Level `3 L` / Qty `5 L` | `0 L` | `5 L` (`DPO-2026-003`) | `V03` Rasayan Industrial Chemicals | `HOLD - vendor MOQ confirmation` | Usable stock `2.6 L < 3 L`. Standard reorder qty `5 L` (`Rs 1,900` ex-GST) is **below `V03` MOV `Rs 15,000`** by `Rs 13,100.00` (expected `2026-12-08`). Seek waiver or consolidate. |
| **REA-013** | Palladium on carbon 10% | `65.00 g` book / `0.0 g` usable (`65.0 g` expired) | Level `50 g` / Qty `100 g` | `0 g` | `100 g` (`DPO-2026-004`) | `V08` Vedant Specialty Chem | `Draft - ready for approval` | All `65 g` identified as expired (`L128`); usable stock is `0`. Standard reorder qty `100 g` (`Rs 85,000` ex-GST, meets `V08` MOV `Rs 20,000`, expected `2026-12-13`). |
| **REA-018** | Silica gel 60-120 mesh | `-3.00 kg` book / `0.0 kg` usable | Level `10 kg` / Qty `25 kg` | `0 kg` | `25 kg` (`DPO-2026-007`) | `V07` Labmart India | `HOLD - stock discrepancy confirmation` | Negative stock caused by `T00988` (`26 kg` issue). If `T00988` was `2.6 kg`, estimated stock is `20.4 kg` and no order is needed. Do not release until confirmed. |
| **REA-020** | Hydrazine hydrate 80% | `4.80 L` book / `0.0 L` usable (`4.8 L` expired) | Level `2 L` / Qty `5 L` | `0 L` | `5 L` (`DPO-2026-005`) | `V10` Prime Reagents LLP | `Draft - ready for approval` | All `4.8 L` identified as expired (`L135`); usable stock is `0`. Standard reorder qty `5 L` (`Rs 3,450` ex-GST; combined with `REA-008` on `V10` = `Rs 11,850 >= Rs 8,000` MOV, expected `2026-12-07`). |
| **CON-006** | Disposable Pasteur pipettes, pack of 500 | `1.00 pack` book / `1.0 pack` usable | Level `2 pack` / Qty `5 pack` | `0 pack` | `5 pack` (`DPO-2026-006`) | `V02` Deccan Lab Supplies | `HOLD - vendor MOQ confirmation` | Usable stock `1 pack < 2 pack`. Standard reorder qty `5 pack` (`Rs 4,500` ex-GST) is **below `V02` MOV `Rs 5,000`** by `Rs 500.00` (expected `2026-12-05`). Seek waiver or combine with next `V02` order. |
| **CON-001** | Nitrile gloves (M), box of 100 | `10.00 box` book / `10.0 box` usable | Level `10 box` / Qty `20 box` | `10 box` (`PO-26-068`, 8 days overdue) | `0 box` (No new PO) | `V09` Southern Safety Products | `No new PO; follow up PO-26-068` | At reorder level (`10 == 10`), and `10 boxes` remain outstanding on partially received `PO-26-068` (expected `2026-11-23`). |
| **CON-003** | TLC plates silica F254, pack of 20 | `4.00 pack` book / `4.0 pack` usable | Level `4 pack` / Qty `10 pack` | `0 pack` | `0 pack` (Watch) | `V07` Labmart India | `Watch; no order now` | Exactly at reorder level (`4 == 4`); strict `<` rule means no automatic order. |
| **CON-007** | Round bottom flask 250 mL | `6.00 nos` book / `6.0 nos` usable | Level `6 nos` / Qty `12 nos` | `0 nos` | `0 nos` (Watch) | `V04` Krishna Scientific Co. | `Watch; no order now` | Exactly at reorder level (`6 == 6`); strict `<` rule means no automatic order. |

*(Note: `PO-26-066` for `SOL-002` Methanol, `50 L` from Sai Chem Traders, expected `2026-11-29`, is also `2 days overdue` and tracked in `Open PO Follow-up`.)*

---

## 3. Draft Recommendations vs. Approved Purchase Orders

- All 7 generated lines (`DPO-2026-001` through `DPO-2026-007`) are **draft recommendations only**, **not** approved or dispatched purchase orders.
- **Ready for Purchase Manager Approval (4 lines)**: `DPO-2026-001` (`SOL-006`), `DPO-2026-002` (`REA-008`), `DPO-2026-004` (`REA-013`), `DPO-2026-005` (`REA-020`).
- **On Hold Pending Human Confirmation (3 lines)**:
  - `DPO-2026-003` (`REA-009` / `V03`) and `DPO-2026-006` (`CON-006` / `V02`): below vendor Minimum Order Value.
  - `DPO-2026-007` (`REA-018` / `V07`): pending physical count / `T00988` confirmation.

## 4. Assumptions, Limitations & Unanswered Business Questions

- **Budgetary Rates**: Task 2 uses `Item Master` `Last Price` (ex-GST); final vendor selection and freight/GST normalization are handled in Task 3.
- **Lead Time Basis**: `Stated Lead Time (days)` is added in calendar days from `2026-12-01`; actual vendor delivery may be in working days.
- **Unanswered Questions**:
  1. Will `V03` (Rasayan) and `V02` (Deccan) waive their MOV for `REA-009` and `CON-006`, or should those lines be bundled with other items?
  2. When will overdue `PO-26-066`, `PO-26-067`, and `PO-26-068` be delivered?
  3. Should expired lots (`L106`, `L123`, `L128`, `L135`) be replaced immediately (`DPO-2026-001/002/004/005`) or re-tested by QA first?
