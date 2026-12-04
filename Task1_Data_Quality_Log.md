# Task 1 — Inventory Data Quality Log & Review

## 1. Task Objective & Analysis Methodology

- **Objective**: Compute the stock on hand as of **1-Dec-2026** for all 55 items in the `Item Master` in their canonical stock units, identify items below their `Reorder Level`, and document every data-quality issue, cleaning action, assumption, and open business question.
- **Implementation**: Implemented in `src/inventory_engine.py` (`build_clean_baseline`) and exported to `outputs/Task_1_Inventory_Analysis.xlsx` (`Stock`, `Below Reorder`, `Cleaning Summary`, `Cleaning Detail`).
- **Methodology**:
  1. Filter `Stock Ledger` transactions through `2026-12-01` (inclusive).
  2. Resolve missing `Item Code` values using normalized `Item Name` and explicit alias mappings (`ALIASES` / `RISKY_ALIASES`).
  3. Remove exact duplicate `GRN` rows while logging each excluded row.
  4. Reconcile `GRN` quantities against `PO Register` `Received Qty` where units match.
  5. Convert all quantities to each item's `Stock Unit` (`g -> kg`, `mL -> L`, and `kg <-> L` using `Item Master` `Density (g/mL)`).
  6. Compute **Book Stock** (`Stock on Hand = OPENING + GRN + RETURN - ISSUE + ADJUST`), **Expired Qty (identified)** from expired lot balances (`Expiry < 2026-12-01`), and **Usable Stock** (`max(Book Stock - Expired Qty, 0)`).
  7. Flag items strictly below `Reorder Level` (`Stock on Hand < Reorder Level` or `Usable Stock < Reorder Level`); items exactly equal to `Reorder Level` (`CON-001`, `CON-003`, `CON-007`) are marked `AT REORDER LEVEL` rather than below reorder.

---

## 2. Detailed Data-Quality Review Table

| Issue ID | Data source | Item / Record | Observed issue | Action taken | Remaining risk | Human confirmation required |
|---|---|---|---|---|---|---|
| **DQ-01** | `Stock Ledger` | 162 rows with blank `Item Code` | `Item Code` omitted; only `Item Name (as entered)` or shorthand (e.g., `DCM`, `MeOH`, `K2CO3`, `Et3N`) was entered. | Mapped via normalized `Item Name` and `ALIASES` lookup; logged every mapped row. | An alias could refer to a different grade or pack size than the `Item Master` SKU. | Yes — confirm alias-to-SKU mappings where shorthand was used. |
| **DQ-02** | `Stock Ledger` | 3 rows (`Kimwipes` -> `CON-014`; `Foil` / `Al foil` -> `CON-012`) | Ambiguous/risky alias mapping (`Kimwipes` may not be equivalent to generic `Tissue roll`; `Foil` / `Al foil` assumed to be `Aluminium foil roll`). | Mapped provisionally so stock movements are not lost; flagged separately as `Risky alias mapping`. | `CON-014` or `CON-012` stock may be overstated/understated if these were separate non-master items. | Yes — confirm whether `Kimwipes` = `CON-014` and `Foil`/`Al foil` = `CON-012`. |
| **DQ-03** | `Stock Ledger` | 7 rows (`Celite`, `Celite 545`, `CDCl3`, `CDCl3 (deuterated chloroform)`, `Molecular sieves 4A`, `Mol sieves 4A`) | Items entered in `Stock Ledger` (cash purchases / issues) do not exist in the 55-item `Item Master`. | Logged as `Unresolved Item Code` and excluded from the 55-item stock calculation; no synthetic SKU invented. | Unlisted lab consumables/reagents are untracked in the 55-item inventory. | Yes — confirm whether to add `Celite 545`, `CDCl3`, and `Molecular sieves 4A` to `Item Master`. |
| **DQ-04** | `Stock Ledger` | 4 duplicate `GRN` rows (`T00176` `SOL-013` 10 L, `T00177` `CON-003` 10 pack, `T00619` `KSM-004` 25 kg, `T00637` `KSM-001` 25 kg) | Exact duplicate `GRN` entries matching `Date`, `Ref (GRN / PO)`, `Item Code`, `Qty`, `Unit`, and `Lot No` (entered by `Anitha` alongside `Stores - Manju`). | Excluded the 4 duplicate rows from stock calculations and logged each in `Cleaning Detail`. | If any duplicate row was genuinely a second physical delivery on the same PO/lot, stock would be understated. | Yes — confirm these 4 rows were duplicate data entries and not separate physical receipts. |
| **DQ-05** | `Stock Ledger` vs `PO Register` | `T00365` (`PO-26-019`, `SOL-001` Dichloromethane) | `GRN` recorded `500 L` while `PO Register` (`PO-26-019`) shows `Qty = 50 L`, `Received Qty = 50 L`, `Status = Closed`. | Provisionally used `PO Register` `Received Qty` (`50 L`) in stock calculation; retained original `500 L` in audit details. | If `500 L` was physically delivered, `SOL-001` stock (`29.5 L`) is understated by `450 L`. | Yes — confirm whether `PO-26-019` was received as `50 L` or `500 L`. |
| **DQ-06** | `Stock Ledger` | `T00988` (`REA-018` Silica gel 60-120 mesh, 27-Nov-2026) | Single `ISSUE` of `26 kg` drove `REA-018` `Stock on Hand` to **`-3.00 kg`** (negative book stock). | Retained `-3.00 kg` in `Book Stock` with `NEGATIVE STOCK - INVESTIGATE` warning; set `Usable Stock = 0.0`. | Likely decimal typo (`26 kg` vs `2.6 kg`); if `2.6 kg`, actual stock would be `20.4 kg` (above `10 kg` reorder level). | Yes — confirm whether `T00988` was `26 kg` or `2.6 kg` and verify physical count. |
| **DQ-07** | `Stock Ledger` | 4 expired lots (`SOL-006` `L106` 25.0 L exp `2026-10-15`; `REA-008` `L123` 2.15 kg exp `2026-09-30`; `REA-013` `L128` 65.0 g exp `2026-11-05`; `REA-020` `L135` 4.80 L exp `2026-11-20`) | Material past expiry date as of `2026-12-01`. Additionally, 4 `ISSUE` rows occurred after lot expiry dates. | Retained in `Book Stock` for auditability, excluded from `Usable Stock` (`0.0` usable), and flagged all 4 items as `BELOW REORDER (USABLE STOCK)`. | Because historical `ISSUE` rows omit `Lot No`, lot balances are capped to positive `Book Stock`. | Yes — confirm physical remaining qty, QA re-test/approval, or disposal of lots `L106`, `L123`, `L128`, `L135`. |
| **DQ-08** | `Stock Ledger` | `T00196` (`SOL-012` Isopropyl alcohol, 28-Jun-2026) | `ISSUE` of `14 L` recorded on `2026-06-28` with remark `"Issued against incoming stock"` before `PO-26-005` `GRN` (`T00200`, `50 L`) arrived on `2026-06-30`. | Retained ledger sequence as entered; flagged for chronology review. | Net stock on `2026-12-01` (`22.0 L`) is unaffected, but historical daily balances on `28–29 Jun` were distorted. | Yes — confirm whether `14 L` was physically issued before `GRN` or if a date is wrong. |
| **DQ-09** | `Stock Ledger` | 3 `GRN` rows (`T00184` `SOL-008` `33 kg`, `T00366` `SOL-005` `43.4 kg`, `T00638` `SOL-001` `66.5 kg`) + 99 `g`/`mL` rows | Liquids weighed in `kg` instead of `L`, plus routine `g -> kg` and `mL -> L` conversions (99 rows). | Converted using `Item Master` `Density (g/mL)` (`SOL-008` `0.659`, `SOL-005` `0.867`, `SOL-001` `1.33`) and metric factors. | Density varies slightly with temperature/grade; small rounding differences possible. | Yes — confirm liquids should be booked in `L` and verify `Item Master` densities. |
| **DQ-10** | `Stock Ledger` | 4 project groups (`RD-101`..`RD-104`, `R&D-101`, `RD101`, `rd-101`, `101`, etc.) | Inconsistent project code formatting across `Stock Ledger` rows. | Logged variants in `Cleaning Summary`; stock totals unaffected. | Project-level cost/usage reporting will fragment unless normalized. | Yes — confirm canonical `RD-101`..`RD-104` naming convention. |
| **DQ-11** | `PO Register` | Open/overdue POs (`PO-26-066`, `PO-26-067`, `PO-26-068`) & PO rate variances (`>10%`) | 3 POs overdue as of `2026-12-01` (`PO-26-067` 14 days, `PO-26-068` 8 days, `PO-26-066` 2 days); some PO rates differ `>10%` from `Item Master` `Last Price`. | Flagged overdue POs and rate variances; `Open PO Qty` tracked separately and not added to physical stock. | Overdue POs may be cancelled or further delayed. | Yes — confirm revised delivery dates with Sai Chem Traders and Southern Safety Products. |

---

## 3. Summary: Confirmed Fixes, Unresolved Issues & Business Questions

- **Confirmed Deterministic Fixes**:
  - Metric unit conversions (`g -> kg`, `mL -> L`) across 99 rows.
  - Density-based conversions for `T00184` (`SOL-008`), `T00366` (`SOL-005`), and `T00638` (`SOL-001`) matching their `PO Register` quantities (`50 L`).
  - Separation of `Open PO Qty` from physical `Stock on Hand` and `Usable Stock`.
- **Unresolved Issues (Pending Business Confirmation)**:
  - `T00988` (`REA-018` Silica gel): `26 kg` vs `2.6 kg` (`-3.00 kg` negative stock).
  - `T00365` (`SOL-001` DCM, `PO-26-019`): `500 L` vs `50 L`.
  - Disposition of 4 expired lots (`L106`, `L123`, `L128`, `L135`) and 4 post-expiry issues.
  - 4 duplicate `GRN` rows (`T00176`, `T00177`, `T00619`, `T00637`).
  - Unlisted items (`Celite 545`, `CDCl3`, `Molecular sieves 4A`) and 3 risky aliases (`Kimwipes`, `Foil`, `Al foil`).
- **Key Questions for NuSynthTech Stores / QA Team**:
  1. Was `T00988` (`REA-018`) physically issued as `26 kg` or `2.6 kg`?
  2. Was `PO-26-019` (`T00365`, `SOL-001`) received as `50 L` or `500 L`?
  3. Should expired lots `L106`, `L123`, `L128`, and `L135` be disposed/written off or re-tested by QA?
  4. Should `Celite 545`, `CDCl3`, and `Molecular sieves 4A` be added to `Item Master`?
