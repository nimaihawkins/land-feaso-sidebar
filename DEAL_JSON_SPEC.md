# NH Feaso — Deal JSON Schema Specification (v1.0)

This specification defines the exact contract for reading, editing, and generating `.json` deal files for the **NH Feaso** Australian land subdivision model (`AU_Land_Feaso_Template_v19.xlsx` and `v18.xlsm`).

> **For AI Assistants (Gemini / Claude / ChatGPT):** Follow every rule in this file strictly when updating a `deal.json` from a QS Opinion of Probable Cost (OPC), council infrastructure schedule, lot register, or lender term sheet. Never drop untouched sections, never invent dropdown values, and always keep `costs.selectors` synchronized with array indices.

---

## 1. Top-Level Structure

```json
{
  "meta": { "schema_version": "1.0", "exported_at": "YYYY-MM-DDTHH:MM:SS", "source_workbook": "..." },
  "setup": { ... },
  "costs": { ... },
  "revenue": { ... },
  "critical_path": { ... },
  "loans": { ... },
  "lots": [ ... ],
  "actuals": [ ... ]
}
```

* **Encoding:** UTF-8 without BOM.
* **Dates:** ISO-8601 `YYYY-MM-DD` strings (`setup.start_date`, `actuals[i][1]`).
* **Percentages & rates:** Decimal fractions (`0.2` = 20%, `0.03` = 3.0%, `0.0485` = 4.85%).
* **Currency amounts:** Raw numeric dollars (no `$` or commas). Cost amounts are **ex-GST** except `costs.land_price_inc_gst`.
* **Formulas inside inputs:** Strings starting with `=` are written as live Excel formulas. Use `{R}` as the placeholder for the row's own Excel row number (expanded automatically on import for both v18 and v19).

---

## 2. Critical Rule: Indexing & `costs.selectors`

The four multi-stage cost arrays (`prof_rows`, `civil_rows`, `stat_rows`, `bond_rows`) use **1-based flat `idx` numbering** controlled by `costs.selectors`:

| Section Key | Global Count Key (`G`) | Per-Stage Count Key (`R`) | Max Capacity |
| :--- | :--- | :--- | :--- |
| `prof_rows` | `selectors.prof_g` | `selectors.prof_r` | `G <= 50`, `NStages * R <= 250` |
| `civil_rows` | `selectors.civil_g` | `selectors.civil_r` | `G <= 50`, `NStages * R <= 250` |
| `stat_rows` | `selectors.stat_g` | `selectors.stat_r` | `G <= 50`, `NStages * R <= 250` |
| `bond_rows` | `selectors.bond_g` | `selectors.bond_r` | `G <= 50`, `NStages * R <= 250` |

### Exact `idx` Mapping Formula
* **Global items:** `idx` from `1` to `G`.
* **Stage `s` items (`s = 1..num_stages`), slot `k` (`k = 1..R`):**
  ```
  idx = G + (s - 1) * R + k
  ```
* **Important:** If you add a new Global item (increasing `G` by 1) OR add a new per-stage item (increasing `R` by 1), you **MUST** recalculate `idx` for every subsequent Stage item using the formula above. Leaving old `idx` values when `G` or `R` changes will misalign stages!
* Blank spacer rows inside a stage may be omitted (or kept as `{"idx": ..., "scurve": "N", "esc": "Y"}`).
* Note: The v0.2 sidebar automatically maps `idx 1..G` into v19's fixed Global block (`rows 1..50`) and `idx G+1..G+N*R` into v19's fixed Stage block (`rows 51..300`), while keeping the JSON 100% backwards-compatible with v18.

### Single-Block Cost Sections
* `land_tranches`: `idx` `1..selectors.land` (max 20). Balance of purchase price is always `costs.land_balance`.
* `acq_rows`: `idx` `1..(selectors.acq - 2)` (max 18; first 2 rows are Transfer Duty calc + override in `costs.acq_duty`).
* `mkt_rows`: `idx` `1..(selectors.mkt - 2)` (max 28; first 2 rows are auto Sales Commissions).
* `hold_rows`: `idx` `1..(selectors.hold - 4)` (max 26; first 4 rows are auto Land Tax & Council Rates + overrides in `costs.hold_overrides`).

---

## 3. Standard Cost Line Object & Formula Patterns

```json
{
  "idx": 6,
  "gl": "50601 – Civil Works",
  "desc": "Internal Civil Works (Earthworks, Roads, Drainage, Sewer, Water)",
  "qty_basis": "Per Lot",
  "qty": "=IF($S{R}>0,INDEX(Rev_StgLots,$S{R}),Rev_TotLots)",
  "amt": 88397.02,
  "start_m": "=N(INDEX(Prog_CivStart,$S{R}))",
  "span": "=N(INDEX(Prog_CivSpan,$S{R}))",
  "scurve": "Y",
  "esc": "Y",
  "fund_stg": "Stages 1-3",
  "notes": "Spiire OPC Section 1.1 (ex GST)"
}
```

### Canonical Formula Snippets (Use Verbatim Where Applicable)
* **Per-Lot Quantity (`qty_basis = "Per Lot"`):** `=IF($S{R}>0,INDEX(Rev_StgLots,$S{R}),Rev_TotLots)`
* **Fixed Quantity (`qty_basis = "Fixed"`):** `1` (number)
* **Stage Professional Fees timing:** `start_m`: `=N(INDEX(Prog_ProfStart,$S{R}))`, `span`: `=N(INDEX(Prog_ProfSpan,$S{R}))`
* **Stage Civil Works timing:** `start_m`: `=N(INDEX(Prog_CivStart,$S{R}))`, `span`: `=N(INDEX(Prog_CivSpan,$S{R}))`
* **Stage Statutory Fees timing:** `start_m`: `=N(INDEX(Prog_StatM,$S{R}))`, `span`: `1`
* **Stage Bonds timing:** `start_m`: `=N(INDEX(Prog_Settle,$S{R}))`, `span`: `12`
* **Revenue Stage timing:** `presale_m`: `=N(INDEX(Prog_PreSale,$B{R}))`, `settle_m`: `=N(INDEX(Prog_Settle,$B{R}))`

---

## 4. Exact Valid Dropdown Values

Never deviate from these exact strings (Excel data validation checks exact text, including en-dashes `–` in GL codes):

* **`setup.state`**: `"QLD"`, `"NSW"`, `"VIC"`, `"SA"`, `"WA"`, `"TAS"`, `"ACT"`, `"NT"`
* **`setup.horizon_months`**: Integer `12`–`240` (default `120`; `10`–`20` years)
* **`setup.project_mode`**: `"FEASIBILITY"` or `"LIVE"`
* **`setup.gst_treatment`**: `"Margin Scheme"`, `"Taxable Supply (Full GST)"`, `"GST-Free (Going Concern / Farmland)"`, `"Not Registered / No GST"`
* **`setup.cont_method`**:
  * `"% of project costs (excl. land)"`
  * `"% of remaining project costs (excl. land)"`
  * `"% of civil & landscaping"`
  * `"% of remaining civil & landscaping"`
  * `"Manual"`
* **`setup.resi_comm_at` / `setup.super_comm_at`**: `"Pre-sale"` or `"Settlement"`
* **`costs.land_tranches[].type`**: `"Deposit"`, `"Progress Pmt"`, `"Settlement"`
* **`costs.*_rows[].qty_basis`**: `"Fixed"` or `"Per Lot"`
* **`scurve` / `esc` / `wa_mrit` / `debt_preferred` / `cap_int_fees` / `esc_land` / `use_override`**: `"Y"` or `"N"`
* **`loans.facilities[].type`**: `"Land loan"`, `"Construction Loan"`, `"Corporate Facility"`, `"Other"`
* **`loans.facilities[].limit_test`**: `"Lower of LCR and LVR"`, `"LCR only"`, `"LVR only"`, `"Fixed amount"`
* **`loans.facilities[].land_val_method`**: `"Revenue"`, `"Area"`, `"Valuation"`, `"None"`
* **`loans.facilities[].rate_basis`**: `"Floating"` or `"Fixed"`
* **`lots[][6]` (Lot Status)**: `"Unsold"`, `"Sold"`, `"Settled"`

### Common GL Codes (`gl` field — note en-dash ` – `)
* **Land & Acq:** `"14100 – Deposits on purchase"`, `"15120 – Inventory - Land at Cost"`, `"15130 – Inventory - Land Acqusition Costs"`
* **`GL Codes` note:** `"41004 – Medium Density"` (`v38+` fixed typo from `"Densitiy"`; importer accepts legacy spellings).
* **Professional:** `"50008 – Engineer - Civil"`, `"50009 – Engineer - Electrical"`, `"50016 – Environmental Consultant"`, `"50019 – Geotechnical / Soil Report"`, `"50020 – Land Surveyor - Sub-division"`, `"50022 – Landscaping"`, `"50023 – Legals - Project Assistance"`, `"50026 – Town Planner"`
* **Civil:** `"50601 – Civil Works"`, `"50602 – Demolition/Clean Up"`, `"50604 – Environmental Remediation"`, `"50605 – Landscaping"`, `"50606 – Retaining Walls"`
* **Statutory:** `"50502 – Development Infrastructure Levy"`, `"50514 – Community Infrastructure Levy"`, `"50516 – Service Connection: Telecomms"`, `"50522 – Planning Permit Application Fee"`
* **Marketing & Bonds:** `"63001 – Advertising/ Marketing"`, `"64003 – Legal Selling Costs"`, `"14700 – Bonds"`

---

## 5. Compact Arrays (`lots` & `actuals`)

* **`lots`:** Array of 8-element rows (max 5,000 rows on `v30`, 1,500 on `<= v29`):
  `[stage_name, sub_stage, lot_no, area_sqm, list_price_inc_gst, contract_price_or_null, status, notes_or_null]`
* **`actuals`:** Array of 7-element rows (max 5,000 rows, mapped to `Actuals!C8:I5007`):
  `[gl_code, "YYYY-MM-DD", stage_name, description, supplier, amount_ex_gst, reference]`

---

## 6. Copy-Paste AI Prompt Template (OPC Update)

> Attach **`DEAL_JSON_SPEC.md`**, your current **`*_Deal.json`**, and your **QS OPC PDF** to any AI chat and paste:
>
> *"Read `DEAL_JSON_SPEC.md` strictly. Update the `costs` section (Professional, Civil, and Statutory lines) in the attached Deal JSON to reflect the attached QS OPC PDF (all rates ex-GST). Keep `setup`, `revenue`, `critical_path`, `loans`, `lots`, and `actuals` completely untouched. Preserve existing `{R}` formulas and `Per Lot` quantities, recalculate `idx` cleanly if any `selectors` change, cite the OPC section/clause in each updated line's `notes`, and return: (1) a concise variance table comparing old vs. new totals by category, and (2) the complete valid updated `.json` file ready to drop into the NH Feaso sidebar."*


---

## Phase 2 Additions (v23 / Sidebar v0.7 — Backwards Compatible with v1.0)

All existing v1.0 JSON deal files import cleanly into `v23`. Exporting from `v23` adds these optional fields:

* `setup.escalation_mode`: `"Simple"` (default) or `"Complex"`.
* `setup.escalation_matrix`: Object containing six 20-element annual escalation rate arrays (Years 1–20, decimal format e.g. `0.03` = `3.0% p.a.`):
  * `resi_rev` — Residential Revenue (`Setup!H9:AA9`)
  * `superlot_rev` — Superlot Revenue (`Setup!H10:AA10`)
  * `prof` — Professional Fees (`Setup!H11:AA11`)
  * `civil` — Civil & Landscaping (`Setup!H12:AA12`)
  * `stat` — Statutory Fees (`Setup!H13:AA13`)
  * `other` — Marketing, Land Holding, Acquisition & Bonds (`Setup!H14:AA14`)
* `costs.contingency.manual_override`: Optional fixed dollar override (`Costs!G65`, exc GST).
* `revenue.tie_to_lots`: Boolean (`true` = live-linked `COUNTIF`/`AVERAGEIFS` formulas from `Lots`; `false` = manual averages).

---

## Phase 3 Additions (`v24` / Sidebar `v0.8` / Schema `v1.1` — Backwards Compatible with `v1.0`)

All existing `v1.0` JSON deal files import cleanly into `v24`. Exporting from `v24` sets `meta.schema_version` to `"1.1"` and adds:

* **`costs.gst_basis`**: Per-category entry basis (`"Ex GST"` or `"Inc GST"`, defaulting to `"Ex GST"` when omitted):
  ```json
  "gst_basis": {
    "acq": "Ex GST",
    "prof": "Ex GST",
    "civil": "Ex GST",
    "stat": "Ex GST",
    "mkt": "Ex GST",
    "hold": "Ex GST",
    "bond": "Ex GST"
  }
  ```
* **Per-line `gst` flag** (`"Y"` or `"N"`, also accepts Boolean `true` / `false` on import) on each row object in `acq_rows`, `prof_rows`, `civil_rows`, `stat_rows`, `mkt_rows`, `hold_rows`, and `bond_rows` (stored in `Costs` Col `M`). When omitted on `v1.0` import, defaults are `"Y"` for `acq`/`prof`/`civil`/`mkt`/`hold` and `"N"` for `stat`/`bond`.
* **Stage # Column in `v24`:** Inserting Col `M` (`GST (Y/N)`) on `Costs` shifts the hidden Stage # column from `S` to `T` (`$T{R}` on `v24`). Sidebar `v0.8` automatically translates `$S{R}` ↔ `$T{R}` when importing `v1.0` files into `v24` (or `v1.1` files into `<= v23`).

---

## Wave 4B Additions (`v26` / Sidebar `v0.10` / Schema `v1.2` — Backwards Compatible with `v1.0` / `v1.1`)

All existing `v1.0` and `v1.1` JSON deal files import cleanly into `v26`. Exporting from `v26` sets `meta.schema_version` to `"1.2"` and adds:

* **`costs.gst_basis.land`**: `"Inc GST"` (default) or `"Ex GST"` (`Costs!$G$3`).
* **`costs.land_mode`**: `"Simple"` (default) or `"Complex"` (`Costs!$J$3`).
* **`costs.land_parcels`** (exported on `v26` for multi-parcel Complex mode):
  ```json
  "land_parcels": {
    "num_parcels": 2,
    "aggregate_duty": "N",
    "parcels": [
      {
        "idx": 1,
        "name": "Parcel 1",
        "gst_treatment": "Taxable Supply (Full GST)",
        "price": 3300000,
        "ms_override": null,
        "dep_pct": 0.1,
        "dep_m": 1,
        "settle_m": 3,
        "notes": ""
      }
    ]
  }
  ```
* **`revenue.stages[].parent_parcel`** & **`revenue.superlots[].parent_parcel`**: Parent parcel name (`"Parcel 1"` default) stored in `Revenue` Col `U` on `v26` (Col `T` on `v27`) for per-stage sales GST calculation in Complex mode.

---

## Wave 4B Consolidated Additions (`v27` / Sidebar `v0.11` / Schema `v1.3` — Backwards Compatible with `v1.0`–`v1.2`)

All existing `v1.0`, `v1.1`, and `v1.2` JSON deal files import cleanly into `v27`. Exporting from `v27` sets `meta.schema_version` to `"1.3"` and consolidates multi-parcel Complex mode directly inside `Costs` (up to `8` parcels, `1–5` tranches + Settlement per parcel, `2–8` acquisition rows per parcel):

* **`costs.land_parcels.tranches_per_parcel`** (`1–5`, `Costs!$C$34`) & **`costs.land_parcels.acq_rows_per_parcel`** (`2–8`, `Costs!$C$149`).
* **`costs.land_parcels.parcels[]`**: Each parcel object now carries its own `gst_basis` (`"Inc GST"` | `"Ex GST"`), `tranches[]` (`idx, gl, desc, type, pct, amt, month` — `type` is `"Deposit"` or `"Progress Pmt"`), `settlement_month`, `duty_month`, `duty_override`, `duty_notes`, and `acq_rows[]`.
* **`revenue.stages[].parent_parcel`** & **`revenue.superlots[].parent_parcel`**: Stored in `Revenue` Col `T` (left of `Notes` in Col `U`).

---

## Cashflow Spread & Frequency Additions (`v31` / Sidebar `v0.16.1` / Schema `v1.4` — Backwards Compatible with `v1.0`–`v1.3`)

All existing `v1.0`–`v1.3` JSON deal files import cleanly into `v31`. Exporting from `v31` sets `meta.schema_version` to `"1.4"` and adds:

* **`costs.*_rows[].scurve` (Col `K` — `Spread`):** Now accepts `"M"` (Monthly even), `"Q"` (Quarterly), `"A"` (Annual), `"S"` (S-Curve monthly), plus `"DS"` (Diminish with Settlements — user Holding rows `1220:1245` only). Legacy `"N"` = `"M"` and `"Y"` = `"S"` remain fully supported.
* **`costs.hold_freqs`**: Frequencies for auto Land Tax & Council Rates (`Costs!K1216:K1219`, all diminishing with settlements):
  ```json
  "hold_freqs": {
    "lt_calc": "A",
    "lt_ovr": "A",
    "cr_calc": "Q",
    "cr_ovr": "Q"
  }
  ```
* **`revenue.stages[].settle_freq`** & **`revenue.superlots[].settle_freq`**: `"M"` (default), `"Q"` (Quarterly), or `"A"` (Annual), stored in visible `Revenue` Col `P` (between `Month 1 settle (%)` and `Escalate`; cols `Q..Y` shifted right by 1, `Parent Parcel` is now Col `U`).

---

## LGA Council Rates & UX Additions (`v32` / Sidebar `v0.17` / Schema `v1.5` — Backwards Compatible with `v1.0`–`v1.4`)

All existing `v1.0`–`v1.4` JSON deal files import cleanly into `v32`. Exporting from `v32` sets `meta.schema_version` to `"1.5"` and adds:

* **`setup.lga`** (`Setup!C19`): Local Government Area name filtered by `setup.state` from `Lists!AW4:AZ90` (87 curated Australian growth-corridor LGAs + `<STATE> – State Default`). When `setup.cr_rate` is omitted on import, `Setup!C40` retains its live mint-green `LGA_Rate` benchmark lookup formula; overtyping stores a cream manual rate.
* `Setup` rows `20..42` shifted down by 1 row to `21..43` (GST `C22/C24/C25`, Land Tax `C31/C33`, Council Rates `C38/C40`). Backwards compatibility with `v18`–`v31` templates is handled automatically via `getSetupLayout()`.
* `Loans`: Fixed `Nil (unsecured)` `#VALUE!`, added grey-out conditional formatting on inactive `S14:S33` / `N14:N33` / `Q14:Q33`, and custom Data Validation on `S14:S33` (`$F14="Fixed amount"`).
* `Costs`: Legacy row-count selector rows (`9, 34, 126, 149, 257, 258, 564, 565, 871, 872, 1178, 1214, 1251, 1252`) hidden permanently; managed via the sidebar Costs Row Manager & Cost Line Manager.

---

## Unified Escalate (`N/S/R`), Year Horizon & Over-240m Guards (`v33` / Sidebar `v0.18` / Schema `v1.6` — Backwards Compatible with `v1.0`–`v1.5`)

All existing `v1.0`–`v1.5` JSON deal files import cleanly into `v33`. Exporting from `v33` sets `meta.schema_version` to `"1.6"`:

* **`costs.*_rows[].esc` (`Costs` Col `L`) & `revenue.*.esc` (`Revenue` Col `Q`):** Unified dropdown `"N"` (No escalation), `"S"` (Escalate to Start month / Pre-sale start then lock), or `"R"` (Escalate Running through every month of the cashflow span). Legacy `"Y"` remains supported automatically (`Costs Y → R`, `Revenue Y → S`).
* **`setup.horizon_months`:** Supports `12–240` months in 1-year steps (`1–20` years, default `120` = 10 yrs), with optional auto-expand when `ProjEnd` exceeds the displayed horizon.
* **Over-240m Red Warning:** `Costs` Col `N` and `Revenue` Col `N` turn soft red whenever any active cashflow exceeds Month `240`.

---

## Critical Path Overhaul (`v34` / Sidebar `v0.19` / Schema `v1.7` — Backwards Compatible with `v1.0`–`v1.6`)

All existing `v1.0`–`v1.6` JSON deal files import cleanly into `v34` (legacy `critical_path.overrides` automatically migrate into `Detailed` mode `stage_matrix`). Exporting from `v34` sets `meta.schema_version` to `"1.7"` and extends `critical_path`:

* **`critical_path.assumptions`**: Adds `mode` (`"Basic"` | `"Detailed"`), `sales_rate_mode` (`"Global"` | `"By Year"` | `"By Stage"`), `qps_link` (`"Y"` | `"N"`), `qps_lead_mode` (`"Auto"` | `"Manual"`), and `qps_lead_m` (`integer >= 0`).
* **`critical_path.sales_by_year`**: Optional 20-element array of avg monthly sales rates (`Yr 1..Yr 20`; `null` = linked to Global `sales_rate`). Stored in `Critical Path!F23:Y23`.
* **`critical_path.stage_matrix`**: Array of per-stage overrides (`{ idx, sales_rate?, presale_pct?, da_m?, buf_m?, const_m?, cs_m?, prof_pct?, stat_m_prior?, qps_lead_m? }`). Unspecified fields retain live mint-green links to Global assumptions. Stored in `Critical Path!F27:BC35`.
* **`critical_path.qps_aligned_lead`**: Optional array of exact Equity Nexus lead-in offsets (`{ idx, lead_m }`) produced by the sidebar's `Align Exact QPS Nexus` solver (`Critical Path!M105:M154`).

---

## 10-Yr Escalation, DF/DM Mode & Cashflow Views (`v35` / Sidebar `v0.20` / Schema `v1.8` — Backwards Compatible with `v1.0`–`v1.7`)

All existing `v1.0`–`v1.7` JSON deal files import cleanly into `v35` (20-year `escalation_matrix` arrays are safely trimmed to Years `1–10`; Years `11–20` automatically carry forward Year `10`'s rate). Exporting from `v35` sets `meta.schema_version` to `"1.8"`:

* **`setup.escalation_matrix`**: Each category array now stores `10` annual rates (`Setup!H9:Q14`). `Calc` rows `1865–1870` use `MIN(10, INT((M$3-2)/12)+1)` so Years `11–20` carry forward Year `10`.
* **Canonical JSON Schema:** [schema/xfeaso_deal_v1.8.json](schema/xfeaso_deal_v1.8.json) (Draft-2020-12 single source of truth).
* **`Cashflow` View Selector (`Cashflow!E5`, `CF_View`):** `"Category"` | `"GL"` | `"Line"`. In `v36`–`v38` / Sidebar `v0.21`–`v0.23`, BOTH the grouped **`Line` View** (`Rows 150–451`, Stage → Category → Line Items + Stage Net Subtotal, zero permanent formulas) and the grouped **Stage-by-Stage Breakdown** (`Rows 455–706`, Revenue / Dev Costs / Net CF per stage when `Cashflow!C5 = "All stages"`) sit cleanly **above `FUNDING`** (`Row 777+`), formatted with blank-zero currency (`$#,##0;($#,##0);""`).
* **Project Mode Bar:** Moved out of `Setup` (row `18` hidden, `Setup!C18` / `In_Mode` preserved) into the sidebar between `MODEL HEALTH` and `KEY METRICS` using subtle DF purple (`FEASIBILITY`) and DM pink (`LIVE`).

---

## Buyer Rebates, ICP Credits & JV Waterfall (`v39` / Sidebar `v0.25` / Schema `v1.9` — Backwards Compatible with `v1.0`–`v1.8`)

All existing `v1.0`–`v1.8` JSON deal files import cleanly into `v39` (omitted `rebate` values default to `0`/blank and omitted `jv` retains template defaults). Exporting from `v39` sets `meta.schema_version` to `"1.9"`:

* **Canonical JSON Schema:** [schema/xfeaso_deal_v1.9.json](schema/xfeaso_deal_v1.9.json) (Draft-2020-12 single source of truth).
* **Revenue Column Shift (`Col H` Rebates inserted; old `H..Y -> I..Z`):**
  * **`revenue.stages[].rebate`** (`Revenue!H7:H56`): Per-lot buyer rebate (`$/lot` inc GST). Deducted from Avg Price inside `$/m2` (`Col I`), Stage Revenue (`Col J`), and `Calc!E10:E59` (`MAX(0, Price - Rebate)`).
  * **`revenue.superlots[].rebate`** (`Revenue!H62:H111`): Superlot rebate (`$ ex GST`), deducted before GST in `Revenue!J62:J111` and `Calc!E60:E109`.
  * Shifted `v39` column map: `K` Pre-sale start, `M` Settle start, `N` Settle span, `P` Month 1 %, `Q` Freq (`M/Q/A`), `R` Escalate (`N/S/R`), `T` GL Code, `U` Hide flag, `V` Parent Parcel, `W` Notes, `Y` GST Rate.
* **ICP Credits / Reimbursements (`Costs`):** Negative amounts (e.g., `-$15,000/lot`) are supported natively across `Costs` rows (especially `6. Statutory Fees`, `Costs!G874:G1173`, with `gst: "N"`).
* **`jv` (Optional — `JV Waterfall` tab, `sheet26.xml`):**
  ```json
  "jv": {
    "mode": "Equity Waterfall",
    "party_a_name": "Capital Partner (LP)",
    "party_b_name": "Developer (GP)",
    "party_a_split": 0.8,
    "dm_fee_basis": "None",
    "dm_fee_rate": 0,
    "tier1_hurdle": 0.12,
    "tier2_hurdle": 0.2,
    "tier2_party_a_pct": 0.7,
    "tier3_party_a_pct": 0.5,
    "pda_land_credit": null,
    "pda_priority_floor": null,
    "pda_residual_a_pct": 0.5
  }
  ```
  `pda_land_credit` / `pda_priority_floor` default to live formulas (`=Funding!E4`, `=D15`) when omitted or `null`.

---

## Rolling Precincts & UI Overhaul (`v40` / Sidebar `v0.27` / Schema `v1.10` — Backwards Compatible with `v1.0`–`v1.9`)

All existing `v1.0`–`v1.9` JSON deal files import cleanly into `v40` (`stage_type` defaults to `"Single"`). Exporting from `v40` sets `meta.schema_version` to `"1.10"`:

* **Canonical JSON Schema:** [schema/xfeaso_deal_v1.10.json](schema/xfeaso_deal_v1.10.json).
* **`critical_path.stage_matrix[].stage_type`** (`Critical Path!F36:BC36`, `Prog_StgType`): `"Single"` (default) or `"Precinct"`.
  * In `Detailed` mode, setting a stage to **`"Precinct"`** makes:
    * `Prog_CivSpan` (`Col O`): `MAX(sub-stage build CT, ROUNDUP(Lots/Rate, 0))` — spans the full multi-year precinct delivery window.
    * `Prog_Settle` (`Col M`): `CivilStart + sub-stage build CT - 1 + CS` — Year-1 settlements begin as soon as the **first sub-stage** completes, so tweaking `Construction timeframe` directly pulls settlements earlier and lifts Equity IRR.
    * `EstFinalSettle` (`N105:N154`): `SettleStart + CivSpan - 1` (used by `G18` Last Settlement Month).
    * `Critical Driver` (`Col U`): displays purple **`"Rolling Precinct"`** badge (`P:` count in `S9`).
* **Top Action Bar & Settings `5. Import / Export`:** `SETTINGS` (green), `IMPORT` (black), and `EXPORT` (black) sit directly under the header line; Settings gains **`5. Import / Export`** and moves `Data & Sync` to **`6. Data & Sync`** with `Reload Sidebar` + Support link. Legacy `Jump To Tab` footer drawer is removed in favour of header Search (`Ctrl+K`) which now scrolls directly to any `Costs` section header.
