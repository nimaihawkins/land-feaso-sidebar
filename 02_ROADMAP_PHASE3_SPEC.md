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

## 3. Completed Since Wave 4B & Remaining Rollout

### Completed
* **`v30` + Sidebar `v0.14`:** Zero-`#VALUE!` blank-stage guards (`Setup!M`, `Costs!H`, `Stage Summary!E`, `Calc` timing) and **5,000-row `Lots` tab** (`10:5009`).
* **Sidebar `v0.15`:** Context-Aware Stage Manager (**Move Up / Move Down / Insert Below / Remove Stage**) with fixed slot numbers and cross-sheet sync.
* **`v31` + Sidebar `v0.16.1` + JSON `v1.4`:** Cost **Spread (`M/Q/A/S` + `DS` on Holding user rows)**, default **`A` (Land Tax) / `Q` (Council Rates)** diminishing with settlements, `Revenue` **Settlement Freq (`M/Q/A`)** in Col `P`, and `xFEASO` A3 branding.
* **`v32` + Sidebar `v0.17` + JSON `v1.5`:** `Bahnschrift` workbook headings & refreshed Settings dialog (Excel green + removed Branding & Logos tab + ergonomic buttons), status bar moved under Key Metrics, `Loans` `Nil (unsecured)` `#VALUE!` fix + inactive Limit Test CF/DV, **Costs Context-Aware Row Manager** + hidden legacy selector rows, and **State-filtered AU LGA Council Rates lookup** (`Setup!C19`, `Lists!AW3:AZ90`).
* **`v33` + Sidebar `v0.18` + JSON `v1.6`:** Unified **`Escalate (N/S/R)`** across `Costs`, `Standard Fees`, and `Revenue` (legacy `Y` preserved), **Over-240m red warning CF**, **Horizon in Years (`1–20`, auto-expand)**, **State → LGA auto-reset watcher**, **Copy AI Import Prompt**, **Scenario Snapshots**, **Live Mode panels** (`Cost Report`, `Actuals`, `Cashflow`), prominent green **`SETTINGS`** button, and full **`xFEASO`** deploy/manifest rebrand.

### Remaining Backlog
1. **Scenario & Reporting Polish (Sidebar `v0.19`):** One-click Excel Scenario Export sheet and custom `xfeaso.com` CNAME cutover if consolidating hosting.
2. **Microsoft AppSource / Office Store Packaging:** Replace sideload `manifest.xml` with production HTTPS hosting + AppSource validation if distributing commercially.
