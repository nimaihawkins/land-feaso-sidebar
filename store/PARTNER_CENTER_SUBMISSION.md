# xFEASO — Microsoft Partner Center / AppSource Submission Pack

Prepared for: **Microsoft 365 and Copilot → Marketplace offers → + New offer → Office Add-in**
Manifest file: `deploy/manifest_store.xml` (`Version="1.0.0.0"`)
Logo (300×300 PNG): `store/xfeaso-logo-300x300.png`
Screenshots (1366×768 PNG): `store/screenshot_01_summary.png` through `store/screenshot_05_critical_path.png`

---

## 1. Before You Click "Submit"

1. Confirm Partner Center **Verification status** shows **Verified / Authorized**.
2. Add Cloudflare DNS CNAME: `app` → `nimaihawkins.github.io` (**DNS only / grey cloud**).
3. In GitHub repo (`nimaihawkins/land-feaso-sidebar`) → **Settings → Pages → Custom domain**, enter **`app.xfeaso.com`**, save, and wait for **Enforce HTTPS** to turn green.
4. Deploy `website/` to `xfeaso.com` so these live URLs return HTTP 200:
   - `https://xfeaso.com/`
   - `https://xfeaso.com/privacy`
   - `https://xfeaso.com/terms`
   - `https://xfeaso.com/support`
   - `https://xfeaso.com/downloads/AU_Land_Feaso_Template_v42.xlsx`
   - `https://xfeaso.com/downloads/Project_in_Kagaru_Deal.json`
5. *(Optional CLI validation)* Run:
   ```powershell
   npx office-addin-manifest validate deploy\manifest_store.xml
   ```

---

## 2. Store Listing Copy (Copy & Paste)

- **Offer name:** `xFEASO`
- **Publisher display name:** `xFEASO`
- **Summary (max 100 chars):**
  `Transparent Australian land subdivision feasibility sidebar with live KPIs & sales-rate Critical Path.`
- **Description:**
  > **xFEASO** is a transparent, macro-free Australian residential land subdivision feasibility engine built directly inside Microsoft Excel.
  >
  > Unlike black-box desktop software or browser-only tools, every number in an xFEASO workbook is a live, auditable Excel formula that banks, valuers, and JV partners can inspect with zero add-in required. The docked **xFEASO** sidebar adds fast automation, AI-ready data exchange, and context-sensitive controls tailored to each worksheet.
  >
  > **Key Capabilities**
  > - **One Sales Rate, Whole Programme (Critical Path):** Drive pre-sales, QPS-gated civil starts, statutory fees, and settlements from a single global sales rate — or switch to Detailed mode by year or stage, including Rolling Precincts and live bottleneck diagnostics.
  > - **Live KPIs & 12 Model Health Checks:** Always-visible NRV, Total Costs, Net Profit, Development Margin, and Equity IRR with Scenario Snapshots and delta badges.
  > - **Residual Land Value (RLV) Solver:** Fast secant solver recalculating duty, GST, and interest until margin hits your target.
  > - **Feasibility & Live Delivery in One File:** Toggle between Feasibility (DF) and Live (DM) modes with a smart CSV Actuals importer (Xero/MYOB/Jobpac/Generic) and Cost Report.
  > - **5,000-Lot Schedule & Live Sync:** Row-8 dropdown filtering and incremental syncing linked directly to Revenue.
  > - **20 Loan Facilities & JV Waterfall:** LCR/LVR/Fixed limits, QPS equity nexus, and toggleable Equity Waterfall / Landowner PDA reconciliation.
  > - **AI-Ready Deal JSON (Schema v1.10):** Export deal inputs as a portable JSON file, update them with any AI assistant using consultant OPC/QS reports, and re-import with a full Pre-Import Diff preview.
  > - **100% Client-Side & Private:** Zero telemetry, zero external storage, zero macros. Your financial model never leaves Excel.

- **Categories:** `Productivity`, `Financial Management`
- **Supported products:** `Excel` (Microsoft 365, Windows Desktop)
- **Privacy policy URL:** `https://xfeaso.com/privacy`
- **Terms of Use / EULA URL:** `https://xfeaso.com/terms`
- **Support URL:** `https://xfeaso.com/support`
- **Learn More URL:** `https://xfeaso.com/support`

---

## 3. Notes for Certification (Paste Verbatim into Partner Center)

```
TEST INSTRUCTIONS FOR MICROSOFT CERTIFICATION REVIEWER

1. No login or subscription is required. xFEASO runs 100% client-side with zero external servers or telemetry.

2. Blank workbook test (default Excel startup):
   - Launch Excel and open a brand-new blank workbook.
   - Open xFEASO from Home -> Feasibility -> xFEASO.
   - Confirm the clean Welcome screen renders with zero errors, offering:
     * Download Blank Template (v42): https://xfeaso.com/downloads/AU_Land_Feaso_Template_v42.xlsx
     * Download Sample Deal JSON: https://xfeaso.com/downloads/Project_in_Kagaru_Deal.json
     * "Re-check Open Workbook" button and Support link.

3. Live feasibility workbook test:
   - Download and open AU_Land_Feaso_Template_v42.xlsx from:
     https://xfeaso.com/downloads/AU_Land_Feaso_Template_v42.xlsx
   - Open the xFEASO sidebar (Home -> Feasibility -> xFEASO).
   - Confirm the sidebar detects the template automatically (displays "v42", Model Health, Project Mode, Key Metrics).
   - Click IMPORT -> Import Existing Deal JSON, and select Project_in_Kagaru_Deal.json:
     https://xfeaso.com/downloads/Project_in_Kagaru_Deal.json
   - Review the Pre-Import Diff and click "Load Into Workbook".
   - Confirm live KPIs populate (1,277 lots, NRV, Costs, Net Profit, Dev Margin, Equity IRR).
   - Switch between Setup, Costs, Revenue, Critical Path, Loans, and Summary tabs to verify context-sensitive sidebar panels auto-update cleanly.
   - Click SETTINGS to verify the Settings dialog opens cleanly.
   - Click EXPORT to verify local Save-As Deal JSON export works cleanly.

4. Data privacy & permissions:
   - ReadWriteDocument is used strictly to read/write cells in the currently open xFEASO Excel workbook. No workbook data is ever transmitted over the network.
```

---

## 4. Store Screenshots Included (`store/`)

1. `store/screenshot_01_summary.png` — Executive Board-Ready Summary (`1366×768`)
2. `store/screenshot_02_setup.png` — Project Setup, Escalation & Stage Schedule (`1366×768`)
3. `store/screenshot_03_costs.png` — Project Costs with Live Roll-Up Mini-Strip (`1366×768`)
4. `store/screenshot_04_cashflow.png` — Consolidated Monthly Cashflow (`1366×768`)
5. `store/screenshot_05_sensitivity.png` — 3-Colour Risk Sensitivity Heatmaps (`1366×768`)
