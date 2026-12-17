# NH Feaso — Workbook & Sidebar Technical Architecture (`v23` / `v0.7`)

## 1. Workbook Inventory (`AU_Land_Feaso_Template_v23.xlsx` — 25 Sheets)

| # | Sheet Name | Visibility | Part Path | Role |
| :-: | :--- | :--- | :--- | :--- |
| 1 | `User Guide` | Visible | `xl/worksheets/sheet1.xml` | Static documentation |
| 2 | `Summary` | Visible | `xl/worksheets/sheet2.xml` | Executive P&L, KPIs, Funding summary |
| 3 | `Setup` | Visible | `xl/worksheets/sheet3.xml` | Prototype A 5-card dashboard + Escalation Matrix + Stages + Hidden checks (`R75:R86`) |
| 4 | `Costs` | Visible | `xl/worksheets/sheet4.xml` | 9 cost sections (decoupled Global/Stage rows), Contingency (`R62:65`), Commissions (`R991:992`) |
| 5 | `Revenue` | Visible | `xl/worksheets/sheet5.xml` | 50 residential stages (`R7:56`) + 50 superlots (`R62:111`) + Tie-to-Lots (`C4`) |
| 6 | `Lots` | Visible | `xl/worksheets/sheet6.xml` | 1,500-row lot register (`R10:1509`) + Row-8 filter dropdowns (`B8`, `C8`, `J8`) |
| 7 | `Standard Fees` | Visible | `xl/worksheets/sheet7.xml` | Reference cost library |
| 8 | `Critical Path` | Visible | `xl/worksheets/sheet8.xml` | Sales-rate driven program (`G5:G14` assumptions, `F19:G68` overrides, `H19:T68` outputs) |
| 9 | `Loans` | Visible | `xl/worksheets/sheet9.xml` | Up to 20 debt facilities (`R14:33` limits, `R39:58` pricing, `K9:IP9` cash rate, `D177:E416` overrides) |
| 10 | `Actuals` | Hidden (Live only) | `xl/worksheets/sheet10.xml` | 5,000-row accounting ledger (`C8:I5007`), native AutoFilter on `B7:P5007` |
| 11 | `Cost Report` | Hidden (Live only) | `xl/worksheets/sheet11.xml` | Live-mode budget vs actuals vs forecast (`D5` = `In_ActM`) |
| 12 | `GL Codes` | Visible | `xl/worksheets/sheet12.xml` | Chart of accounts (`E10:E209` = `L_GL`) |
| 13 | `Cashflow` | Visible | `xl/worksheets/sheet13.xml` | Monthly cashflow presentation (`K..IP` = 240m) |
| 14 | `Chart` | Visible | `xl/worksheets/sheet14.xml` | Visual cashflow/debt charts |
| 15 | `Gantt` | Visible | `xl/worksheets/sheet15.xml` | Timeline bar chart (`H..IM` = 240m, `IN7:IN265` = hide flags) |
| 16 | `Stage Summary` | Visible | `xl/worksheets/sheet16.xml` | Stage-level P&L (`R6:17` = stages 1..12) |
| 17 | `Sensitivity` | Visible | `xl/worksheets/sheet17.xml` | 2-way sensitivity tables |
| 18 | `Original Budget` | Hidden | `xl/worksheets/sheet18.xml` | Live-mode baseline budget snapshot target |
| 19 | `Funding` | Hidden | `xl/worksheets/sheet19.xml` | Debt/equity waterfall engine (`E9` rev, `E14` dev cost, `E18` profit, `E19` margin, `E20` RLV gap, `E21` IRR) |
| 20 | `Calc` | Hidden | `xl/worksheets/sheet20.xml` | 240-month cashflow calculation engine (`A1:IP1870`, ~426k formulas; rows `1865..1870` = 6 category escalation factors) |
| 21 | `RLV` | Hidden | `xl/worksheets/sheet21.xml` | Secant RLV solver state (`E6` slope, `E13` margin, `E14` RLV, `E15` status, `E17` timestamp, `E18:E22` snapshots) |
| 22 | `Budget Lines` | Hidden | `xl/worksheets/sheet22.xml` | Consolidated cost lines for Cost Report |
| 23 | `OB Cashflow` | Hidden | `xl/worksheets/sheet23.xml` | Original budget monthly cashflow |
| 24 | `PM Budget` | Hidden | `xl/worksheets/sheet24.xml` | Previous-month forecast snapshot |
| 25 | `Lists` | Hidden | `xl/worksheets/sheet25.xml` | Lookup tables (State duty scales, Land Tax scales, `Z4` = `In_GSTRate` `10%`, `AG5:AG1504` = `L_SubList`, `AC4:AC53` = `StgName`) |

---

## 2. Exact Coordinate Map (`v23` Layout)

### A. `Summary` (5 Sidebar Key Metrics)
| Sidebar KPI | Cell | Formula / Definition |
| :--- | :---: | :--- |
| **NRV** | `Summary!H24` | Total Revenue net of selling commissions & GST paid |
| **Costs** | `Summary!H38` | Total Costs (exc. selling costs) |
| **Net Profit** | `Summary!H41` | `=Funding!E18` |
| **Dev Margin** | `Summary!H42` | `=Funding!E19` |
| **Equity IRR** | `Summary!H44` | `=Funding!E21` |
| *Total Lots (meta pill)* | `Summary!E19` | Total residential lots |

### B. `Setup` (Prototype A — 5 Bounded Cards)
* **Top Banner (`R1`):** `B1:K1` Title, `L1:M1` Health pill (`=IF(ChecksOK="OK","✓ 10/10 OK","⚠ REVIEW")`).
* **Card 1 — `1. PROJECT & SITE` (`B4:D18`):**
  * `C5` Project name (`In_Name`), `C6` Reference (`In_Ref`), `C7` State (`In_State`), `C8` Address (`In_Loc`), `C9` Type (`In_Type`), `C10` Option (`In_Opt`), `C11` Status (`In_Status`), `C12` Prepared by (`In_Prep`), `C13` Start date (`In_Start`), `C14` Gross site Ha (`In_Site`), `C15` NDA Ha (`In_NDA`), `C16` Target margin (`In_Target`).
  * **Sidebar-controlled locked displays:** `C17` Horizon `120|240` (`In_Horizon`), `C18` Project Mode `FEASIBILITY|LIVE` (`In_Mode`).
* **Card 2 — `2. GST (ACQUISITION)` (`B20:D25`):**
  * `C21` GST treatment (`In_GSTTreat`), `C22` Acq GST rate (calc), `C23` Margin scheme valuation override (`In_MSOver`), `C24` Land GST reclaim lag months (`In_GSTLag`), `B25:D25` dynamic explanation note.
* **Card 3 — `3. HOLDING COSTS` (`B27:D42`):**
  * *LAND TAX (`R28:33`):* `C29` Price ex GST (`=In_Price`), `C30` Land tax value override, `C31` Adopted value (`In_LTValue`), `C32` WA-only Perth metro MRIT `Y/N` (`In_MRIT`, visually hidden via CF unless `In_State="WA"`), `C33` Annual Land Tax (`In_LTAnnual`).
  * *COUNCIL RATES (`R35:40`):* `C36` Price ex GST (`=In_Price`), `C37` Rates value override, `C38` Adopted value (`In_CRValue`), `C39` Rate in the dollar (`In_CRRate`), `C40` Annual Council Rates (`In_CRAnnual`).
* **Card 4 — `4. ESCALATION` (`F4:M15` Simple; expands to `Q15` in Complex 120m / `AA15` in Complex 240m):**
  * `L4:M4` Escalation Mode badge `"Simple"|"Complex"` (`In_EscMode`, locked sidebar display).
  * Simple inputs: `J5` Cost esc % (`In_CostEsc`), `L5` Cost esc start month (`In_CostEscM`), `J6` Rev esc % (`In_RevEsc`), `L6` Rev esc start month (`In_RevEscM`).
  * Complex Matrix (`H9:AA14`, 6 categories × Years 1–20):
    * `H9:AA9` = `Esc_Mat_Resi` (Residential Revenue)
    * `H10:AA10` = `Esc_Mat_Sup` (Superlot Revenue)
    * `H11:AA11` = `Esc_Mat_Prof` (Professional Fees)
    * `H12:AA12` = `Esc_Mat_Civil` (Civil & Landscaping)
    * `H13:AA13` = `Esc_Mat_Stat` (Statutory Fees)
    * `H14:AA14` = `Esc_Mat_Other` (Marketing, Holding, Acq & Bonds)
* **Card 5 — `5. STAGE SCHEDULE` (`F19:M71`, rows `43:71` hidden when `In_NStages <= 21`):**
  * `H20` Active stage count `1–50` (`In_NStages`, locked sidebar display), `L20` Total Lots (`=SUM(L22:L71)`), `M20` Total NDA (`=SUM(M22:M71)`).
  * `H22:H71` Stage names (`Setup_Names`), `L22:L71` Stage lots (`Setup_Lots`), `M22:M71` Stage NDA (`Stg_NDA`).
* **Hidden Engine Rows (`R72:86`, always hidden):**
  * `B75` Mode status string (referenced by `Cost Report!D8`).
  * `F76:F85` 10 Model Check labels (`Checks_Labels`), `L76:L85` 10 Boolean checks, `L86` Overall `"OK"|"REVIEW"` (`ChecksOK`).

### C. `Costs` (Decoupled Architecture & Exact Row Ranges)
All 4 multi-stage sections (`Prof`, `Civil`, `Stat`, `Bonds`) use **decoupled fixed offsets** (`v19+`):
* **Slots `0..49` (first 50 rows):** Global rows (`Col S = IF(k <= GlobalSel, 0, -1)`).
* **Slots `50..299` (next 250 rows):** Stage rows (`Col S = IF(j <= In_NStages * StageSel, INT((j-1)/StageSel)+1, -1)`).
* Adding/removing Global rows **never shifts Stage rows**.
* **Col `U`** (`U2:U1376`) computes `"Show"` / `"Hide"` for every row; **Col `O:P`** (`Col_Live`) hides/shows in `Feasibility` vs `Live` mode; **Col `Q`** = Funding Stage (or Notes on Acq/Cont); **Col `V`** = Notes on sections 4–9.

| # | Section | Selector Cell(s) | Data Rows | Max Cap | Notes Col | Special Rows / Controls |
| :-: | :--- | :--- | :--- | :-: | :-: | :--- |
| 1 | Land Purchase | `C8` (1–20) | `10:29` (+ `30` Balance) | 20 | — | `C4` Purchase Price inc GST (`In_PriceInc`), `R4` ex GST (`In_Price`) |
| 2 | Land Acquisition | `C35` (2–20) | `37:56` (`39:56` editable) | 20 | `Q` | `R37` Duty calc (`I37` mth), `R38` Duty manual override (`G38`) |
| 3 | Contingency | — | `64` (active), `65` (override) | 1 | `Q` | **`C62`** Method (`In_ContMethSel`), **`F62`** Rate % (`In_ContRate`), **`W62`** Method index 1–5 (`In_ContMeth`), **`G65`** Manual $ override (`In_ContManual`, always unlocked) |
| 4 | Professional Fees | `C68` (G: 0–50), `C69` (R) | `71:370` (G:`71:120`, S:`121:370`) | 300 | `V` | Native `Per Lot` in Col `H` |
| 5 | Civil & Landscaping | `C375` (G), `C376` (R) | `378:677` (G:`378:427`, S:`428:677`) | 300 | `V` | Native `Per Lot` in Col `H` |
| 6 | Statutory Fees | `C682` (G), `C683` (R) | `685:984` (G:`685:734`, S:`735:984`) | 300 | `V` | Native `Per Lot` in Col `H` |
| 7 | Marketing & Selling | `C989` (2–30) | `991:1020` (`993:1020` editable) | 30 | `V` | **`R991`** Resi Comm (`E991` Paid at, `F991` Rate %); **`R992`** Superlot Comm (`E992`, `F992`) |
| 8 | Land Holding | `C1025` (4–30) | `1027:1056` (`1031:1056` editable) | 30 | `V` | `R1027/1028` Land Tax calc/override (`G1028`); `R1029/1030` Rates calc/override (`G1030`) |
| 9 | Bonds | `C1062` (G), `C1063` (R) | `1065:1364` (G:`1065:1114`, S:`1115:1364`) | 300 | `V` | Paid at start, refunded at start + span |

### D. `Revenue`, `Lots`, `Loans`, and `Calc` Escalation Wiring
* **`Revenue`:**
  * `C4` = Tie-to-Lots badge (`"MANUAL"` or `"TIED TO LOTS"`, `In_RevTieLots`); `D4` (hidden) mirrors `=C4`.
  * `E7:E56` = `=IF(Setup!L22="","",Setup!L22)` (always linked to `Setup` lots).
  * When `Tie to Lots` is **ON**: `Setup!L22:L71` = `COUNTIF(Lot_Stage, H22)` and `Revenue!F7:G56` = `ROUND(AVERAGEIFS(...), 0)` (locked, highlighted mint green via `_xlfn.ISFORMULA()`).
  * `F60` = `In_NSuper` (0–50, locked sidebar display), superlot rows `62:111`.
* **`Lots`:**
  * Row 8 filters (`B8` Stage, `C8` Sub Stage, `J8` Status) watched by `wsLo.onChanged` in `app.js`.
  * Editing `C10:C1509` rebuilds unique sorted Sub Stages into `Lists!AG5:AG1504` (`L_SubList`).
  * Editing `Setup!L22:L71` (when Tie to Lots is OFF) triggers `syncLotsWithSetup()` to add blank stage-tagged rows in exact stage order or warn before deleting populated rows.
* **`Calc` Escalation Engine (`rows 1865–1870`, cols `K..IP` = Months 1–240):**
  * `R1865` Resi Rev (`Calc R10:59`), `R1866` Superlot Rev (`Calc R60:109`), `R1867` Prof (`Calc R132:431`), `R1868` Civil (`Calc R432:731`), `R1869` Stat (`Calc R732:1031`), `R1870` Mkt/Hold/Bond/Acq (`Calc R1032:1091`, `R1315:1614`, `R1620:1637`).
  * Formula (Month 1 `K`): `=IF(In_EscMode="Complex",1,K$5)` (or `K$6` for rev).
  * Formula (Months 2..240 `L..IP`): `=IF(In_EscMode="Complex", K1865*(1+INDEX(Esc_Mat_Resi,1,MIN(20,INT((L$3-2)/12)+1)))^(1/12), L$6)`.

---

## 3. Sidebar Architecture (`site/app.js` v0.7)

* **Version Auto-Detection (`refreshDashboard`, `readWorkbookDeal`, `importDealJSON`):**
  * `isV19Decoupled`: `Costs!S121` contains `$C$69` and not `$C$68`.
  * `isV20LinkedLots`: `Revenue!E7` starts with `=` and contains `SETUP!L22`.
  * `isV22OverrideCont`: `Costs!G64` contains `G65`.
  * `isV23ProtoA`: `Setup!L4` is `"Simple"` or `"Complex"`.
  * `isV23ContOnCosts`: `Costs!W62` contains `MATCH(C62`.
* **Context Panels (`setActiveContext`):** `ctx-setup`, `ctx-costs`, `ctx-cp`, `ctx-revenue`, `ctx-loans`, `ctx-lots`, `ctx-actuals`, `ctx-default`.
* **Hosting & Sideloading:**
  * Manifest GUID: `8f4e2a10-7c3b-4d9e-9a12-202612040001`.
  * Hosted statically on GitHub Pages root (`index.html`, `styles.css`, `app.js`, legal HTML, `icon-*.png`).
  * Sideloaded per-user into `HKCU:\Software\Microsoft\Office\16.0\WEF\Developer` via `deploy/setup-sideload.ps1`.
