# NH Feaso — Phase 3 Specification & Future Backlog

## 1. Phase 3: Cost GST Engine (Tier 1) & JSON Schema `v1.1` (`v24.xlsx` + Sidebar `v0.8`)

The user has locked in **Tier 1** scope (input normalisation & invoice visibility on `Costs`, keeping `Calc` and `Funding` cleanly Ex-GST without a BAS working-capital lag waterfall).

### A. Per-Category Entry Basis (`Ex GST` vs. `Inc GST`)
* **User Experience:** In the `Costs` sidebar panel (**Cost Line Manager**), add a segmented toggle **`Prices Entered: Ex GST | Inc GST`** for the currently selected cost section (applies to Sections 2, 4, 5, 6, 7, 8, 9; Section 1 Land Purchase is always Inc GST with Acquisition GST handled on `Setup`).
* **Workbook Storage:** Store each category's mode (`"Ex GST"` or `"Inc GST"`) in a clean locked badge cell on each `Costs` section header row (and define names `In_GSTBasis_ACQ`, `In_GSTBasis_PROF`, `In_GSTBasis_CIVIL`, `In_GSTBasis_STAT`, `In_GSTBasis_MKT`, `In_GSTBasis_HOLD`, `In_GSTBasis_BOND`), defaulting all to `"Ex GST"` so existing deals calculate identically out of the box.
* **Header Display:** Make column `G` header dynamic or show a crisp badge next to each section title (`[ Entered: Ex GST ]` / `[ Entered: Inc GST ]`).

### B. Per-Line `GST` Applicable Flag (Estate Master Style)
* **Column Placement (Zero Column-Shift Strategy):**
  * **CRITICAL:** Do NOT insert a column in the middle of `Costs!A:V` — hundreds of formulas across `Calc`, `Budget Lines`, `Cost Report`, `Summary`, and `app.js` reference exact `Costs` column letters (`E` Qty Basis, `F` Qty, `G` Amount, `H` Total, `I` Start, `J` Span, `K` S-Curve, `L` Escalate, `Q` Funding Stage, `S` Stage #, `U` Show/Hide, `V` Notes).
  * Instead, examine unused or rightmost visible columns (or check `Costs` cols `W..AE` / place a narrow visible **`GST`** column cleanly beside `Notes` or reuse a safe dedicated column—audit all `Costs!` column references across all 25 sheets first before deciding whether to place it adjacent to `Amount` via a safe formula rewrite or at an unreferenced column).
* **Control Type:**
  * Excel 365 now supports native interactive checkboxes in Office.js (`ExcelApi 1.18`: `range.control = { type: Excel.CellControlType.checkbox }` backed by Boolean `TRUE`/`FALSE`).
  * **Fallback / Compatibility Option:** Either use native `TRUE`/`FALSE` with `CellControlType.checkbox` (applying the checkbox control on first load/sync via Office.js while degrading gracefully to `TRUE`/`FALSE` on older Excel versions) OR use `L_YN` (`Y`/`N`) matching the existing `S-Curve (Y/N)` and `Escalate (Y/N)` columns. Confirm preference with the user if unsure, or support both `TRUE`/`"Y"` cleanly inside Excel formulas: `OR(GSTCell=TRUE, GSTCell="Y")`.
* **Sensible Defaults per Category:**
  * **`Y` / `TRUE` (GST Applicable):** Professional Fees, Civil & Landscaping, Marketing & Selling, Acquisition Legal/DD rows (`39:56`).
  * **`N` / `FALSE` (GST-Free / Exempt):** Transfer Duty (`37:38`), Statutory Fees / Council Infrastructure Contributions (`685:984`), Land Tax & Council Rates (`1027:1030`), Bonds (`1065:1364`).

### C. Tier 1 Formula Math (Col `H` — `Total ($ exc GST)`)
For every editable cost row (preserving existing `Per Lot` logic):
```excel
=IF(S{R}<0, 0,
  IF(E{R}="Per Lot", IF(S{R}>0, INDEX(Rev_StgLots,S{R}), Rev_TotLots), IF(F{R}="", 1, F{R}))
  * N(G{R})
  / IF(AND(In_GSTBasis_CAT="Inc GST", OR(GST{R}=TRUE, GST{R}="Y")), 1+In_GSTRate, 1)
)
```
* When `Ex GST`: `Total ($ exc GST) = Qty × Rate`. (Optional helper/display column or summary can show `+10% GST` / Gross Invoice where `GST = TRUE`.)
* When `Inc GST` and `GST = TRUE`: divides by `1 + In_GSTRate` (`1.1`) so `Calc` and `Funding` receive clean Ex-GST costs.
* When `Inc GST` and `GST = FALSE` (e.g., Statutory Fees): does NOT strip 1/11th!

### D. JSON Schema `v1.1` (Backwards-Compatible with `v1.0`)
* Bump `meta.schema_version` to `"1.1"`.
* Add `costs.gst_basis`: `{ acq: "Ex GST", prof: "Ex GST", civil: "Ex GST", stat: "Ex GST", mkt: "Ex GST", hold: "Ex GST", bond: "Ex GST" }`.
* Add optional `gst: true | false` (or `"Y" | "N"`) to each cost row object in `acq_rows`, `prof_rows`, `civil_rows`, `stat_rows`, `mkt_rows`, `hold_rows`, `bond_rows`.
* Importing a `v1.0` JSON file (missing `gst_basis` or row `gst` flags) must cleanly default all categories to `"Ex GST"` and apply the default per-category GST flags above so `v1.0` deals reconcile to the exact cent.

---

## 2. Wave 4B Backlog (Multi-Parcel Land Acquisition & Land GST Basis)

Locked-in design decisions for Wave 4B:
1. **Land Purchase Entry Basis (`Ex GST` | `Inc GST`):** Add `1. Land Purchase` (`In_GSTBasis_LAND`) to `⚙ Settings → Cost Entry GST Basis`, allowing users to enter land purchase price(s) either Inc GST or Ex GST.
2. **Simple vs. Complex Land Acquisition Mode (Sidebar Toggle):**
   * **Simple (default):** Single land purchase block (compatible with `v1.0`/`v1.1` deals).
   * **Complex:** Multi-parcel land schedule (`1–10` individual land transactions), each with its own GST Treatment (`Full GST`, `Margin Scheme`, `GST-Free`, `No GST`), price, and payment tranches.
3. **Transfer Duty:** Calculate per parcel (separate contracts) with an optional **"Aggregate as single dutiable transaction? (Y/N)"** toggle.
4. **RLV Solver:** Scale all active land parcels proportionally to solve a single project-level RLV.
5. **Stage Parent Parcel Mapping:** Add a `Parent Parcel` column on `Revenue` stages when Complex Land Acquisition is active so each stage inherits its parent parcel's GST treatment.

---

## 3. Future Backlog (Post-Wave 4B)

Prioritize only when requested by the user:
1. **Live Mode Budget Snapshots (`Cost Report` / `Actuals` sidebar panel):** Port `LockOriginalBudget`, `CopyForecastToPrev`, and `RollMonth` from legacy VBA into Office.js for live project tracking.
2. **Mid-List Stage Insert / Remove (`Setup` sidebar panel):** Port `AddStage` / `RemoveStage` (shifting stage costs, revenue, critical path overrides, and lots when inserting a stage in the middle rather than at the end).
3. **`Cashflow` View Switcher (`Cashflow` sidebar panel):** Port Categories vs. Detail view & Stage filter dropdown (`ApplyCashflowView`) so `Cashflow` can be sliced by stage without VBA.
4. **Microsoft AppSource / Office Store Packaging:** Replace sideload `manifest.xml` with production HTTPS hosting + AppSource validation if distributing commercially.
