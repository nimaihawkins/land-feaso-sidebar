# NH Feaso — AI Agent Onboarding & Handoff Brief

Paste this document (and attach `01_ARCHITECTURE_AND_COORDINATES_v23.md`, `02_ROADMAP_PHASE3_SPEC.md`, `DEAL_JSON_SPEC.md`, `site/index.html`, `site/styles.css`, `site/app.js`, and `template/AU_Land_Feaso_Template_v23.xlsx`) when starting work with a new AI agent or coding IDE.

---

## 1. Mission & Product Philosophy

You are taking over engineering of **NH Feaso**, a professional Australian residential land subdivision financial feasibility model built as a **100% macro-free, AI-native "glass box"**:

* **Excel (`AU_Land_Feaso_Template_v23.xlsx`) is the transparent calculation engine:** Zero VBA, zero `.xlsm` macros, auditable by banks, valuers, and JV partners even when the sidebar is closed.
* **Office.js Sidebar (`site/`) is the clean UI & automation layer:** Hosted statically on GitHub Pages (zero backend, zero database, zero telemetry) and sideloaded into Desktop Excel via `HKCU` registry (zero admin rights required).
* **Deal JSON (`deal.json`) is the portable data contract:** Users export deals to JSON, drop the JSON + consultant cost updates (e.g. civil OPCs, QS reports) into an LLM to update lines, and drag-and-drop the updated JSON back into Excel with a live Pre-Import Diff review.
* **Design Ethos:** Pragmatic, utility-first, minimalist monochrome branding (**NH** monochrome square mark, charcoal `#1F1F1F` bounding boxes, warm-grey `#F0F0ED` canvas, soft cream `#FEF6D8` / cobalt `#0033CC` manual inputs, mint `#DDF3E4` / forest green `#14532D` linked formulas).

---

## 2. Current Production State (As of December 2026)

| Component | Current Version | Status |
| :--- | :--- | :--- |
| **Excel Template** | `AU_Land_Feaso_Template_v23.xlsx` | **Complete & Validated (0 OOXML errors).** 25 tabs, 100% macro-free, decoupled Global/Stage cost blocks, native `Per Lot` cost formulas, native `_xlfn.ISFORMULA()` linked-vs-hardcoded conditional formatting, Prototype A `Setup` redesign, Contingency & Commissions moved onto `Costs`, 6-category × 20-year Complex Escalation engine wired in `Calc` (`rows 1865–1870`), visual bounding boxes across all input tabs. |
| **Office.js Sidebar** | **NH Feaso `v0.7`** (`site/index.html`, `styles.css`, `app.js`) | **Complete & Validated (3,443 lines JS, 0 errors).** Context-sensitive UI auto-switching on bottom tab clicks (`worksheets.onActivated`), 5 headline KPIs (`NRV`, `Costs`, `Net Profit`, `Dev Margin`, `Equity IRR`), 10 live Model Health checks, instant `Horizon` / `Project Mode` / `Escalation (Simple|Complex)` toggles, typeable steppers, JS Secant RLV solver, Critical Path timing links, permanent `Tie Revenue to Lot Table` live toggle, Row-8 `Lots` dropdown filtering + smart incremental Lot syncing (with deletion warning), and Save-As JSON Export + Pre-Import Diff + Import. |
| **JSON Schema** | **`v1.0` + Phase 2 extensions** (`DEAL_JSON_SPEC.md`) | Fully backwards-compatible with existing v1.0 deals (e.g., `Kagaru_Wyatt_Rd_Deal.json`). Adds optional `setup.escalation_mode`, `setup.escalation_matrix`, `costs.contingency.manual_override`, and `revenue.tie_to_lots`. |
| **Deployment** | GitHub Pages + Windows Desktop Sideload | Static files in GitHub Pages repo root; sideloaded via `deploy/setup-sideload.ps1` using GUID `8f4e2a10-7c3b-4d9e-9a12-202612040001`. |

---

## 3. Non-Negotiable Engineering Guardrails (Learned the Hard Way)

Read these 12 rules before modifying **any** `.xlsx`, `.js`, `.xml`, or `.ps1` file:

1. **NEVER edit or save the `.xlsx` with `openpyxl`:** `openpyxl` strips charts, drawing XML, shared-formula attributes, and conditional-formatting extensions, corrupting this 25-sheet financial model. **Always patch the `.xlsx` ZIP surgically using Python `zipfile` + `lxml.etree`** (modifying only targeted XML parts and copying all other parts byte-for-byte). Use `openpyxl` strictly in `read_only=True` mode as a final smoke test.
2. **Enforce strict OOXML `CT_Worksheet` child element order:** Whenever adding/editing `<autoFilter>`, `<mergeCells>`, `<conditionalFormatting>`, `<dataValidations>`, `<sheetProtection>`, or `<pageMargins>`, sort worksheet root children to match the ECMA-376 XSD sequence (see `validate_nhfeaso.py`). Out-of-order tags cause Excel's *"We found a problem with some content"* repair prompt.
3. **NEVER set `objects="1"` on `<sheetProtection>`:** In Excel Desktop, `objects="1"` disables the **Home → Add-ins** ribbon button. Always allow objects (`allowEditObjects: true` in Office.js, and omit `objects="1"` in XML).
4. **ALWAYS prefix Excel 2013+ functions with `_xlfn.` inside OOXML formulas & Conditional Formatting:** E.g., `_xlfn.ISFORMULA(I71)`. Unprefixed `ISFORMULA(` silently evaluates to `FALSE` when written via XML.
5. **Keep `styles.xml` `count` attributes exact:** Every time you append to `<fonts>`, `<fills>`, `<borders>`, `<cellXfs>`, or `<dxfs>`, update the parent's `count="..."` attribute to match `len(el)`.
6. **NEVER call `ctx.workbook.onCalculated`:** That property does not exist in Office.js and throws a silent error that blocks other event registrations in the same batch. Always use `ctx.workbook.worksheets.onCalculated` and register `ctx.workbook.worksheets.onActivated` in its **own isolated `Excel.run()` block**.
7. **NEVER use `Excel.CalculationType.full` in interactive sidebar controls:** The workbook has ~635,000 formulas (`Calc` alone has 426k). `CalculationType.full` causes 20–30 second stalls. Instead, use `suspendScreenUpdatingUntilNextSync()` + `suspendApiCalculationUntilNextSync()`, modify only delta rows/columns, and let Excel's Automatic mode run **one** single incremental recalc on `ctx.sync()` (do NOT call `app.calculate()` a second time right after `ctx.sync()` unless `calculationMode === manual`).
8. **NEVER call `suspendApiCalculationUntilNextSync()` in pure visibility/filter actions (`Lots` filter, `syncSingleSheet`):** Leaving calculation suspended without a dirty write triggers Microsoft 365 **Stale Value Formatting** (strikethrough lines across formula cells). Use `safeSuspendScreenOnly(app)` for visibility-only actions.
9. **NEVER double-protect a worksheet in Office.js:** Calling `ws.protection.protect(...)` on an already-protected sheet throws `"This operation is not permitted for the current object"`. Always load `protection.protected` first and skip already-locked sheets.
10. **ALWAYS restore `Excel.CalculationMode.automatic` in `importDealJSON` (including inside `catch`):** Leaving Excel in `Manual` mode after an error causes confusing stale strikethroughs across the whole workbook.
11. **Keep `manifest.xml`, `setup-sideload.ps1`, and `uninstall-sideload.ps1` 100% pure ASCII (`ord(ch) <= 127`):** Windows PowerShell 5.1 misparses UTF-8 em-dashes and smart quotes without a BOM.
12. **ALWAYS bump `?v=0.X` query strings on `styles.css` and `app.js` in `index.html`:** Excel Desktop WebView2 caches static add-in assets aggressively.
13. **ALWAYS implement bidirectional formula-reference migration & real-JSON round-trip testing when shifting columns/rows:** Whenever a template version inserts/moves columns or rows (e.g., `v39` inserting `Revenue!H` Rebates), add bidirectional regex migration (e.g., `shiftRevFormula`) to `importDealJSON()` for BOTH bare cell refs and cross-sheet refs (`Revenue!...`, `Costs!...`) inside user-entered formulas (`=J{R}+12`, `=E{R}/Prog_Rate`, etc.). Always validate with `tools\qa_roundtrip.ps1` using **real formula-rich deal JSONs** (such as `North_Shore v4.json` and `Project_in_Kagaru_Deal.json`) — never only hardcoded numbers — asserting `0` formula errors and exact `diff=0` on both headline KPIs AND per-stage `Settle start` / `Revenue escalated`.

---

## 4. Mandatory Validation Gate Before Every Delivery

Before delivering any new `.xlsx` or sidebar update to the user, run the **two-stage automated QA gate**:

1. **OOXML, Visual Linter & Web Integrity Check (PowerShell 5.1, pure ASCII):**
   ```powershell
   powershell -ExecutionPolicy Bypass -File tools\audit_ooxml_visual.ps1 -XlsxPath template\AU_Land_Feaso_Template_vXX.xlsx -SiteDir . -OutReportPath qa_renders\ooxml_audit.md
   ```
   Zero errors across XML/`.rels` well-formedness, `sharedStrings` counts, `styles.xml` counts & index bounds, strict `CT_Worksheet` element order, no `objects="1"`, `_xlfn.` checks, Data Validation sanity, JS delimiter lexer balance, DOM ID parity, pure-ASCII checks on `deploy/*` & `tools/*.ps1`, and `version.json` parity.

2. **Real Windows Excel COM Recalc, Stress Test & Visual Screenshot Audit:**
   ```powershell
   powershell -ExecutionPolicy Bypass -File tools\qa_excel_com.ps1 -XlsxPath template\AU_Land_Feaso_Template_vXX.xlsx -OutDir qa_renders -SampleJsonPath samples\Project_in_Kagaru_Deal.json
   ```
   Confirms **0 Excel runtime formula errors** across all sheets (blank, populated 12-stage + Nil-security deal, and zero-lot / Complex Escalation / Detailed CP edge cases), exports crisp PNGs of all visible/live sheets, and checks stage-rename propagation. Visually inspect all changed sheets' PNGs (via `workbook-visual-reviewer` subagent) before handing off to the user.

3. **Golden-Deal Round-Trip Parity & Feature Gate (`v39+`):**
   ```powershell
   powershell -ExecutionPolicy Bypass -File tools\qa_roundtrip.ps1 -BaselineXlsx template\AU_Land_Feaso_Template_v38.xlsx -CandidateXlsx template\AU_Land_Feaso_Template_vXX.xlsx -DealJsonPath samples\Project_in_Kagaru_Deal.json
   ```
   Confirms KPI parity within `$1` / `0.01%` vs the baseline template when Rebates = 0, and verifies Buyer Rebates, ICP Credits, and `JV Waterfall` reconciliation (`RECONCILED`, `$0` diff) in both `Equity Waterfall` and `Landowner PDA` modes.

---

## 5. Immediate Next Assignment: Phase 3 (`v24.xlsx` + Sidebar `v0.8` + Schema `v1.1`)

Read `02_ROADMAP_PHASE3_SPEC.md` for the full specification. In short:
1. **Tier 1 Cost GST Basis (`Ex GST` / `Inc GST` per category):** User can enter each cost category either Ex GST or Inc GST, toggled cleanly via the Cost Line Manager sidebar and displayed on each `Costs` section header.
2. **Per-line `GST` flag (`Add GST` / `GST Applicable`):** Estate Master–style per-line GST toggle on `Costs` (defaults: `TRUE`/`Y` for Professional, Civil, Marketing; `FALSE`/`N` for Statutory Fees, Land Tax, Council Rates, Transfer Duty, Bonds). Normalises Inc-GST entries to Ex-GST (`Amount / (1 + In_GSTRate)`) only when GST applies, keeping `Calc` and `Funding` cleanly Ex-GST (Tier 1 — no BAS working-capital lag required).
3. **JSON Schema `v1.1`:** Add `costs.gst_basis` and per-line `gst` flags to `readWorkbookDeal` / `importDealJSON` / `DEAL_JSON_SPEC.md`, preserving 100% backwards compatibility with `v1.0` JSON files.
4. **Always deliver two outputs on updates:**
   * A lightweight **`NHFeaso_v0X_SidebarOnly.zip`** (`index.html`, `styles.css`, `app.js` — quick drag-and-drop to GitHub Pages root).
   * The updated **`AU_Land_Feaso_Template_vXX.xlsx`** (or full kit ZIP if template/manifest changed).
