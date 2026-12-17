#!/usr/bin/env python3
"""
NH Feaso — Headless Windows Excel COM QA & Visual Render Harness.

Opens a copy of an NH Feaso workbook in an isolated headless Excel COM instance,
benchmarks recalculation, scans all sheets for formula errors, reads Model Health
& Headline KPIs, and exports Setup, Costs, Revenue, Lots, and Summary to PNGs.

Usage:
    python test_excel_harness.py [xlsx_path] [--out-dir qa_renders] [--dpi 200]
"""
import argparse
import gc
import os
import shutil
import sys
import tempfile
import time

import pymupdf
from PIL import Image, ImageDraw
import pythoncom
import win32com.client


EXCEL_ERR_CODES = {
    -2146826288: "#NULL!",
    -2146826281: "#DIV/0!",
    -2146826273: "#VALUE!",
    -2146826265: "#REF!",
    -2146826259: "#NAME?",
    -2146826252: "#NUM!",
    -2146826246: "#N/A",
    -2146826245: "#GETTING_DATA",
    -2146826243: "#SPILL!",
    -2146826238: "#CALC!",
}
EXCEL_ERR_STRS = set(EXCEL_ERR_CODES.values())

QA_SHEETS = ["Setup", "Costs", "Revenue", "Lots", "Summary"]
FULL_QA_EXTRA_SHEETS = ["Critical Path", "Loans", "Stage Summary", "Cashflow"]


def col_letter(col_idx: int) -> str:
    """Convert 1-based column index to Excel column letters."""
    out = []
    n = col_idx
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out.append(chr(65 + rem))
    return "".join(reversed(out))


def wait_calc(excel, timeout_s: float = 120.0) -> None:
    """Wait until Excel CalculationState reaches xlDone (0)."""
    deadline = time.perf_counter() + timeout_s
    while True:
        state = excel.CalculationState
        if state == 0:
            return
        if time.perf_counter() > deadline:
            raise TimeoutError(f"Excel calculation did not finish within {timeout_s}s (state={state})")
        time.sleep(0.05)


def normalize_2d(vals):
    """Normalize COM Range.Value into a 2D list of rows."""
    if vals is None:
        return []
    if not isinstance(vals, tuple):
        return [[vals]]
    if len(vals) == 0:
        return []
    if not isinstance(vals[0], tuple):
        return [list(vals)]
    return [list(row) for row in vals]


def check_cell_error(v):
    """Return error string if COM cell value represents an Excel error, else None."""
    if type(v) is int and v in EXCEL_ERR_CODES:
        return EXCEL_ERR_CODES[v]
    if isinstance(v, str) and v in EXCEL_ERR_STRS:
        return v
    return None


def fmt_currency(v) -> str:
    if v is None or v == "" or isinstance(v, str):
        return str(v) if v not in (None, "") else "—"
    try:
        n = float(v)
    except (TypeError, ValueError):
        return str(v)
    sign = "-" if n < 0 else ""
    abs_n = abs(n)
    if abs_n >= 1e6:
        return f"{sign}${abs_n / 1e6:,.2f}M"
    if abs_n >= 1e3:
        return f"{sign}${abs_n:,.0f}"
    return f"{sign}${abs_n:,.2f}"


def fmt_percent(v) -> str:
    if v is None or v == "" or isinstance(v, str):
        return str(v) if v not in (None, "") else "—"
    try:
        return f"{float(v) * 100:.1f}%"
    except (TypeError, ValueError):
        return str(v)


def scan_sheet_errors(ws):
    """Scan a worksheet's UsedRange for Excel errors. Returns (cells_scanned, errors_list)."""
    ur = ws.UsedRange
    r0 = int(ur.Row)
    c0 = int(ur.Column)
    rows = normalize_2d(ur.Value)
    scanned = 0
    errs = []
    for ri, row in enumerate(rows):
        for ci, val in enumerate(row):
            scanned += 1
            err_txt = check_cell_error(val)
            if err_txt is not None:
                r = r0 + ri
                c = c0 + ci
                addr = f"{col_letter(c)}{r}"
                formula = ""
                if len(errs) < 20:
                    try:
                        formula = str(ws.Cells(r, c).Formula or "")
                    except Exception:
                        formula = "<unreadable>"
                errs.append((addr, err_txt, formula))
    return scanned, errs


def find_lots_qa_last_row(ws_lots) -> int:
    """Return QA PrintArea last row for Lots: max 45 if blank, else min(last_populated_row, 80)."""
    vals = normalize_2d(ws_lots.Range("B10:K1509").Value)
    last_pop = 0
    for idx, row in enumerate(vals):
        if any(cell not in (None, "") for cell in row):
            last_pop = 10 + idx
    if last_pop == 0:
        return 45
    return max(20, min(last_pop, 80))


def configure_page_setup(excel, ws, sheet_name: str) -> None:
    """Apply clean QA PageSetup for PDF export."""
    if ws.ProtectContents:
        ws.Unprotect()

    try:
        excel.PrintCommunication = False
    except Exception:
        pass

    try:
        ps = ws.PageSetup
        if sheet_name == "Summary":
            ps.PrintArea = "$B$1:$L$78"
            ps.Orientation = 1  # xlPortrait
            ps.Zoom = False
            ps.FitToPagesWide = 1
            ps.FitToPagesTall = 1
        elif sheet_name == "Setup":
            ps.PrintArea = "$B$1:$M$71"
            ps.Orientation = 2  # xlLandscape
            ps.Zoom = False
            ps.FitToPagesWide = 1
            ps.FitToPagesTall = 1
        elif sheet_name == "Costs":
            m70 = str(ws.Range("M70").Value or "").strip().upper()
            ps.PrintArea = "$B$1:$W$1365" if m70.startswith("GST") else "$B$1:$V$1365"
            ps.Orientation = 2  # xlLandscape
            ps.Zoom = False
            ps.FitToPagesWide = 1
            ps.FitToPagesTall = False
        elif sheet_name == "Critical Path":
            ps.PrintArea = "$B$1:$T$35"
            ps.Orientation = 2
            ps.Zoom = False
            ps.FitToPagesWide = 1
            ps.FitToPagesTall = 1
        elif sheet_name == "Loans":
            ps.PrintArea = "$B$1:$V$60"
            ps.Orientation = 2
            ps.Zoom = False
            ps.FitToPagesWide = 1
            ps.FitToPagesTall = 1
        elif sheet_name == "Stage Summary":
            ps.PrintArea = "$B$1:$K$46"
            ps.Orientation = 1
            ps.Zoom = False
            ps.FitToPagesWide = 1
            ps.FitToPagesTall = 1
        elif sheet_name == "Cashflow":
            ps.PrintArea = "$B$1:$V$45"
            ps.Orientation = 2
            ps.Zoom = False
            ps.FitToPagesWide = 1
            ps.FitToPagesTall = 1
        elif sheet_name == "Revenue":
            ps.PrintArea = "$B$1:$R$112"
            ps.Orientation = 2  # xlLandscape
            ps.Zoom = False
            ps.FitToPagesWide = 1
            ps.FitToPagesTall = 1
        elif sheet_name == "Lots":
            cap_row = find_lots_qa_last_row(ws)
            ps.PrintArea = f"$B$1:$K${cap_row}"
            ps.Orientation = 2  # xlLandscape
            ps.Zoom = False
            ps.FitToPagesWide = 1
            ps.FitToPagesTall = 1

        margin = excel.InchesToPoints(0.25)
        ps.LeftMargin = margin
        ps.RightMargin = margin
        ps.TopMargin = margin
        ps.BottomMargin = margin
        ps.HeaderMargin = excel.InchesToPoints(0.1)
        ps.FooterMargin = excel.InchesToPoints(0.1)
        ps.CenterHorizontally = True
        ps.PrintGridlines = False
    finally:
        try:
            excel.PrintCommunication = True
        except Exception:
            pass


def render_pdf_to_pngs(pdf_path: str, out_dir: str, sheet_name: str, dpi: int) -> list:
    """Render PDF pages to PNG(s) and stitch multi-page PDFs vertically (up to 6 pages)."""
    doc = pymupdf.open(pdf_path)
    created = []
    try:
        zoom = dpi / 72.0
        mat = pymupdf.Matrix(zoom, zoom)
        page_count = len(doc)
        if page_count == 0:
            raise RuntimeError(f"{sheet_name}: exported PDF has 0 pages")

        if page_count == 1:
            pix = doc[0].get_pixmap(matrix=mat, alpha=False)
            out_png = os.path.join(out_dir, f"{sheet_name}.png")
            pix.save(out_png)
            created.append((out_png, pix.width, pix.height))
            return created

        page_imgs = []
        for idx in range(page_count):
            pix = doc[idx].get_pixmap(matrix=mat, alpha=False)
            p_path = os.path.join(out_dir, f"{sheet_name}_p{idx + 1}.png")
            pix.save(p_path)
            created.append((p_path, pix.width, pix.height))
            if idx < 6:
                page_imgs.append(Image.frombytes("RGB", [pix.width, pix.height], pix.samples))

        divider_h = 2
        max_w = max(im.width for im in page_imgs)
        total_h = sum(im.height for im in page_imgs) + divider_h * max(0, len(page_imgs) - 1)
        stitched = Image.new("RGB", (max_w, total_h), (255, 255, 255))
        draw = ImageDraw.Draw(stitched)
        y = 0
        for idx, im in enumerate(page_imgs):
            stitched.paste(im, (0, y))
            y += im.height
            if idx < len(page_imgs) - 1:
                draw.rectangle([0, y, max_w - 1, y + divider_h - 1], fill=(209, 213, 219))
                y += divider_h

        main_png = os.path.join(out_dir, f"{sheet_name}.png")
        stitched.save(main_png)
        created.insert(0, (main_png, stitched.width, stitched.height))
        return created
    finally:
        doc.close()


def export_zoom_crop(excel, ws, print_area: str, out_png: str, tmpdir: str, dpi: int = 240, landscape: bool = True) -> tuple:
    """Export a focused PrintArea crop to a high-DPI PNG."""
    if ws.ProtectContents:
        ws.Unprotect()
    try:
        excel.PrintCommunication = False
    except Exception:
        pass
    try:
        ps = ws.PageSetup
        ps.PrintArea = print_area
        ps.Orientation = 2 if landscape else 1
        ps.Zoom = False
        ps.FitToPagesWide = 1
        ps.FitToPagesTall = 1
        m = excel.InchesToPoints(0.15)
        ps.LeftMargin = m
        ps.RightMargin = m
        ps.TopMargin = m
        ps.BottomMargin = m
        ps.CenterHorizontally = True
    finally:
        try:
            excel.PrintCommunication = True
        except Exception:
            pass
    tmp_pdf = os.path.join(tmpdir, f"crop_{os.path.basename(out_png)}.pdf")
    ws.ExportAsFixedFormat(Type=0, Filename=tmp_pdf, Quality=0, IncludeDocProperties=False, IgnorePrintAreas=False, OpenAfterPublish=False)
    doc = pymupdf.open(tmp_pdf)
    try:
        mat = pymupdf.Matrix(dpi / 72.0, dpi / 72.0)
        pix = doc[0].get_pixmap(matrix=mat, alpha=False)
        pix.save(out_png)
        return (out_png, pix.width, pix.height)
    finally:
        doc.close()


def run_harness(xlsx_path: str, out_dir: str, dpi: int, strict_health: bool = False, full_qa: bool = False) -> int:
    src_abs = os.path.abspath(xlsx_path)
    out_abs = os.path.abspath(out_dir)
    if not os.path.isfile(src_abs):
        print(f"ERROR: Workbook not found: {src_abs}", file=sys.stderr)
        return 1

    os.makedirs(out_abs, exist_ok=True)
    print(f"=== NH Feaso Excel COM QA Harness ===")
    print(f"Workbook : {src_abs}")
    print(f"Out Dir  : {out_abs} (DPI={dpi})")

    with tempfile.TemporaryDirectory(prefix="nhfeaso_qa_") as tmpdir:
        tmp_xlsx = os.path.join(tmpdir, os.path.basename(src_abs))
        shutil.copy2(src_abs, tmp_xlsx)

        pythoncom.CoInitialize()
        excel = None
        wb = None
        try:
            excel = win32com.client.DispatchEx("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.ScreenUpdating = False
            excel.AskToUpdateLinks = False
            excel.EnableEvents = False
            excel.AutomationSecurity = 3  # msoAutomationSecurityForceDisable

            t0 = time.perf_counter()
            wb = excel.Workbooks.Open(
                tmp_xlsx,
                UpdateLinks=0,
                ReadOnly=False,
                IgnoreReadOnlyRecommended=True,
            )
            wait_calc(excel)
            t_open = time.perf_counter() - t0

            # 1. Recalculation Benchmark
            t1 = time.perf_counter()
            excel.Calculate()
            wait_calc(excel)
            t_inc = time.perf_counter() - t1

            t2 = time.perf_counter()
            excel.CalculateFullRebuild()
            wait_calc(excel)
            t_full = time.perf_counter() - t2

            # Single-edit incremental recalc benchmark on Costs!C4
            ws_costs = wb.Worksheets("Costs")
            costs_was_prot = bool(ws_costs.ProtectContents)
            if costs_was_prot:
                ws_costs.Unprotect()
            orig_c4 = ws_costs.Range("C4").Formula
            ws_costs.Range("C4").Value = 1000000
            t3 = time.perf_counter()
            excel.Calculate()
            wait_calc(excel)
            t_edit = time.perf_counter() - t3

            ws_costs.Range("C4").Formula = orig_c4 if orig_c4 not in (None, "") else ""
            excel.Calculate()
            wait_calc(excel)
            if costs_was_prot:
                ws_costs.Protect(
                    DrawingObjects=False,
                    Contents=True,
                    Scenarios=True,
                    AllowFormattingColumns=True,
                    AllowFormattingRows=True,
                )

            print("\n[1/4] Recalculation Benchmark")
            print(f"  Open + Initial Ready       : {t_open:.2f}s")
            print(f"  Incremental Calculate      : {t_inc:.2f}s")
            print(f"  Full Rebuild Calculate     : {t_full:.2f}s")
            print(f"  Single-Edit Recalc (C4)    : {t_edit:.2f}s")

            perf_ok = True
            if full_qa:
                ws_set_p = wb.Worksheets("Setup")
                ws_r_p = wb.Worksheets("Revenue")
                ws_cp_p = wb.Worksheets("Critical Path")
                ws_ss_p = wb.Worksheets("Stage Summary")
                for ws in (ws_set_p, ws_costs, ws_r_p, ws_cp_p, ws_ss_p):
                    if ws.ProtectContents:
                        ws.Unprotect()
                t_stg0 = time.perf_counter()
                excel.Calculation = -4135  # xlCalculationManual
                ws_set_p.Range("H20").Value = 13
                ws_set_p.Rows("43:71").Hidden = True
                ws_costs.Range("181:198,478:492,795:812,1135:1140").EntireRow.Hidden = False
                ws_r_p.Rows("17:19").Hidden = False
                ws_cp_p.Rows("29:31").Hidden = False
                ws_ss_p.Rows("16:17").Hidden = False
                excel.Calculation = -4105  # xlCalculationAutomatic
                wait_calc(excel)
                t_stg = time.perf_counter() - t_stg0
                print(f"  Add Stages (10->13) Batch  : {t_stg:.2f}s (budget < 4.00s)")
                perf_ok = t_stg < 4.0
                # Export zoomed crop of 13-stage Setup card before reverting!
                crop_13 = export_zoom_crop(excel, ws_set_p, "$F$19:$M$37", os.path.join(out_abs, "Setup_stages_13.png"), tmpdir)
                print(f"  Crop Setup_stages_13.png   : {crop_13[1]}x{crop_13[2]} px")
                # Revert back to 10 stages
                excel.Calculation = -4135
                ws_set_p.Range("H20").Value = 10
                ws_costs.Range("181:198,478:492,795:812,1135:1140").EntireRow.Hidden = True
                ws_r_p.Rows("17:19").Hidden = True
                ws_cp_p.Rows("29:31").Hidden = True
                ws_ss_p.Rows("16:17").Hidden = True
                excel.Calculation = -4105
                wait_calc(excel)

            # 2. Scan All Sheets for Formula Errors
            print("\n[2/4] Formula Error Scan Across All Sheets")
            sheets_scanned = 0
            total_cells = 0
            total_errors = 0
            for ws in wb.Worksheets:
                sheets_scanned += 1
                scanned, errs = scan_sheet_errors(ws)
                total_cells += scanned
                total_errors += len(errs)
                status_tag = "OK" if not errs else f"ERRORS ({len(errs)})"
                print(f"  {sheets_scanned:2d}. {ws.Name:<16} | cells={scanned:>7,} | {status_tag}")
                for addr, err_txt, formula in errs[:20]:
                    print(f"      -> {ws.Name}!{addr}: {err_txt}  formula={formula}")

            # 3. Model Health & Headline KPIs
            print("\n[3/4] Model Health & Headline KPIs")
            ws_setup = wb.Worksheets("Setup")
            ws_sum = wb.Worksheets("Summary")

            chk_lbls = normalize_2d(ws_setup.Range("F76:F85").Value)
            chk_vals = normalize_2d(ws_setup.Range("L76:L86").Value)
            proj_name = str(ws_setup.Range("C5").Value or "").strip()
            lots_val = ws_sum.Range("E19").Value
            nrv_val = ws_sum.Range("H24").Value
            costs_val = ws_sum.Range("H38").Value
            profit_val = ws_sum.Range("H41").Value
            margin_val = ws_sum.Range("H42").Value
            irr_val = ws_sum.Range("H44").Value

            is_blank = (
                proj_name == ""
                and (not lots_val or float(lots_val) == 0)
                and (not costs_val or float(costs_val) == 0)
            )
            blank_skip_indices = {3, 4}

            passed = 0
            structural_passed = 0
            for i in range(10):
                lbl = str(chk_lbls[i][0] if i < len(chk_lbls) else f"Check {i + 1}")
                val = chk_vals[i][0] if i < len(chk_vals) else None
                ok = val is True or val == 1
                if ok:
                    passed += 1
                    if i not in blank_skip_indices:
                        structural_passed += 1
                if not ok and is_blank and not strict_health and i in blank_skip_indices:
                    tag = "SKIP - blank template"
                else:
                    tag = "PASS" if ok else "FAIL"
                print(f"  [{tag}] {lbl}")

            overall_ok = str(chk_vals[10][0] if len(chk_vals) > 10 else "").strip().upper()
            if is_blank and not strict_health:
                health_ok = structural_passed == 8
                health_summary = f"{structural_passed}/8 structural checks PASS (blank template; {passed}/10 total -> {overall_ok})"
            else:
                health_ok = (passed == 10) and (overall_ok == "OK")
                health_summary = f"{passed}/10 -> {overall_ok}"

            print(f"  Overall Health (Setup!L86) : {health_summary}")

            print(
                f"  KPIs: Lots={lots_val} | NRV={fmt_currency(nrv_val)} | "
                f"Costs={fmt_currency(costs_val)} | Profit={fmt_currency(profit_val)} | "
                f"Margin={fmt_percent(margin_val)} | IRR={fmt_percent(irr_val)}"
            )

            # 4. High-Res PNG Export
            print("\n[4/4] Exporting QA PNGs")
            sheets_to_export = QA_SHEETS + (FULL_QA_EXTRA_SHEETS if full_qa else [])
            exported_main = {}
            for sname in sheets_to_export:
                ws = wb.Worksheets(sname)
                configure_page_setup(excel, ws, sname)
                tmp_pdf = os.path.join(tmpdir, f"{sname}.pdf")
                ws.ExportAsFixedFormat(
                    Type=0,
                    Filename=tmp_pdf,
                    Quality=0,
                    IncludeDocProperties=False,
                    IgnorePrintAreas=False,
                    OpenAfterPublish=False,
                )
                imgs = render_pdf_to_pngs(tmp_pdf, out_abs, sname, dpi)
                exported_main[sname] = imgs[0]
                for p_path, w, h in imgs:
                    print(f"  {os.path.basename(p_path):<16} -> {w}x{h} px ({os.path.getsize(p_path):,} bytes)")

            if full_qa:
                # Zoomed crops for visual QA of Wave 4A fixes
                c_mkt = export_zoom_crop(excel, wb.Worksheets("Costs"), "$Q$988:$X$1021", os.path.join(out_abs, "Costs_mkt_right.png"), tmpdir)
                print(f"  Costs_mkt_right.png        -> {c_mkt[1]}x{c_mkt[2]} px")
                c_cp = export_zoom_crop(excel, wb.Worksheets("Critical Path"), "$B$4:$M$15", os.path.join(out_abs, "CP_assumptions.png"), tmpdir)
                print(f"  CP_assumptions.png         -> {c_cp[1]}x{c_cp[2]} px")
                ws_ln = wb.Worksheets("Loans")
                if ws_ln.ProtectContents:
                    ws_ln.Unprotect()
                ws_ln.Range("M9").Value = 0.06
                excel.Calculate()
                wait_calc(excel)
                c_ln = export_zoom_crop(excel, ws_ln, "$I$8:$P$11", os.path.join(out_abs, "Loans_row9_cf.png"), tmpdir)
                print(f"  Loans_row9_cf.png          -> {c_ln[1]}x{c_ln[2]} px")

            all_pngs_ok = all(
                sname in exported_main and os.path.isfile(exported_main[sname][0]) and os.path.getsize(exported_main[sname][0]) > 0
                for sname in QA_SHEETS
            )
            expected_sheets = wb.Worksheets.Count
            ok_exit = (total_errors == 0) and (sheets_scanned == expected_sheets) and all_pngs_ok and health_ok and perf_ok

            print("\n=== QA HARNESS SUMMARY ===")
            print(f"  Sheets scanned : {sheets_scanned}/{expected_sheets} ({total_cells:,} cells)")
            print(f"  Formula errors : {total_errors}")
            print(f"  Model Health   : {health_summary}")
            print(f"  PNGs exported  : {len(exported_main)}/{len(QA_SHEETS)}")
            print(f"  Result         : {'PASS' if ok_exit else 'FAIL'}")
            return 0 if ok_exit else 1
        finally:
            if wb is not None:
                try:
                    wb.Close(SaveChanges=False)
                except Exception:
                    pass
                del wb
            if excel is not None:
                try:
                    excel.Quit()
                except Exception:
                    pass
                del excel
            gc.collect()
            pythoncom.CoUninitialize()


def main() -> int:
    parser = argparse.ArgumentParser(description="NH Feaso Headless Excel COM QA Harness")
    parser.add_argument(
        "xlsx_path",
        nargs="?",
        default="template/AU_Land_Feaso_Template_v23.xlsx",
        help="Path to the .xlsx workbook to test",
    )
    parser.add_argument("--out-dir", default="qa_renders", help="Directory for rendered PNGs")
    parser.add_argument("--dpi", type=int, default=200, help="PNG render DPI")
    parser.add_argument(
        "--strict-health",
        action="store_true",
        help="Require 10/10 Model Health OK even if the workbook is a blank template",
    )
    parser.add_argument(
        "--full-qa",
        action="store_true",
        help="Export 9 tabs + zoomed crops and benchmark Add Stages (<4s)",
    )
    args = parser.parse_args()
    return run_harness(args.xlsx_path, args.out_dir, args.dpi, strict_health=args.strict_health, full_qa=args.full_qa)


if __name__ == "__main__":
    sys.exit(main())
