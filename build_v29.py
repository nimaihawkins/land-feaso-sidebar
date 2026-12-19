#!/usr/bin/env python3
"""
Build AU_Land_Feaso_Template_v29.xlsx from AU_Land_Feaso_Template_v28.xlsx (25 sheets).

Enhancements:
  1. Extends native _xlfn.ISFORMULA() mint-green (dxfId="66") vs cream/cobalt (dxfId="67")
     Conditional Formatting on Costs to columns E:G (Qty Basis, Qty, Amount) and K:L
     (S-Curve, Escalate) across all 6 Standard Fees cost blocks:
       - Professional Fees:   rows 260..559
       - Civil & Landscaping: rows 567..866
       - Statutory Fees:      rows 874..1173
       - Marketing & Selling: rows 1182..1209
       - Land Holding:        rows 1220..1245
       - Bonds:               rows 1254..1553
  2. Sets hidden marker Costs!V1 = "v29" for instant template detection in Sidebar v0.13.
  3. Surgical ZIP + lxml.etree patcher (never saves with openpyxl).
"""
import os
import sys
import zipfile
from lxml import etree

SRC_XLSX = os.path.join("template", "AU_Land_Feaso_Template_v28.xlsx")
DST_XLSX = os.path.join("template", "AU_Land_Feaso_Template_v29.xlsx")

NS_M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

WS_ORDER = [
    "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData",
    "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter",
    "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr",
    "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions",
    "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks",
    "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing",
    "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects",
    "controls", "webPublishItems", "tableParts", "extLst",
]
WS_RANK = {t: i for i, t in enumerate(WS_ORDER)}

STD_FEES_BLOCKS = [
    (260, 559),
    (567, 866),
    (874, 1173),
    (1182, 1209),
    (1220, 1245),
    (1254, 1553),
]


def sort_worksheet_children(ws_root: etree._Element) -> None:
    children = list(ws_root)
    ranks = [WS_RANK.get(etree.QName(ch).localname, 999) for ch in children]
    if ranks == sorted(ranks):
        return
    children.sort(key=lambda ch: WS_RANK.get(etree.QName(ch).localname, 999))
    for ch in children:
        ws_root.remove(ch)
    for ch in children:
        ws_root.append(ch)


def set_hidden_v29_marker(sh_c: etree._Element, sst_root: etree._Element) -> None:
    # Find or add "v29" to sharedStrings.xml
    ss_idx = None
    for i, si in enumerate(sst_root):
        if len(si) == 1 and si[0].tag == f"{{{NS_M}}}t" and (si[0].text or "") == "v29":
            ss_idx = i
            break
    if ss_idx is None:
        si = etree.SubElement(sst_root, f"{{{NS_M}}}si")
        t = etree.SubElement(si, f"{{{NS_M}}}t")
        t.text = "v29"
        ss_idx = len(sst_root) - 1
        sst_root.set("count", str(int(sst_root.attrib.get("count", str(ss_idx))) + 1))
        sst_root.set("uniqueCount", str(len(sst_root)))

    sd = sh_c.find(f"{{{NS_M}}}sheetData")
    r1 = sd.find(f"{{{NS_M}}}row[@r='1']")
    if r1 is None:
        r1 = etree.Element(f"{{{NS_M}}}row", r="1")
        sd.insert(0, r1)
    c_v1 = r1.find(f"{{{NS_M}}}c[@r='V1']")
    if c_v1 is None:
        c_v1 = etree.SubElement(r1, f"{{{NS_M}}}c", r="V1")
    else:
        for ch in list(c_v1):
            c_v1.remove(ch)
    c_v1.set("t", "s")
    v_el = etree.SubElement(c_v1, f"{{{NS_M}}}v")
    v_el.text = str(ss_idx)


def patch_costs_cf(sh_c: etree._Element) -> None:
    max_pri = 1
    for cf in sh_c.findall(f"{{{NS_M}}}conditionalFormatting"):
        for r in cf.findall(f"{{{NS_M}}}cfRule"):
            max_pri = max(max_pri, int(r.attrib.get("priority", "1")))

    for r1, r2 in STD_FEES_BLOCKS:
        for c_start, c_end in [("E", "G"), ("K", "L")]:
            sq = f"{c_start}{r1}:{c_end}{r2}"
            cf = etree.SubElement(sh_c, f"{{{NS_M}}}conditionalFormatting", sqref=sq)

            max_pri += 1
            r_link = etree.SubElement(
                cf, f"{{{NS_M}}}cfRule",
                type="expression", dxfId="66", priority=str(max_pri),
            )
            etree.SubElement(r_link, f"{{{NS_M}}}formula").text = f"AND($T{r1}>=0,_xlfn.ISFORMULA({c_start}{r1}))"

            max_pri += 1
            r_man = etree.SubElement(
                cf, f"{{{NS_M}}}cfRule",
                type="expression", dxfId="67", priority=str(max_pri),
            )
            etree.SubElement(r_man, f"{{{NS_M}}}formula").text = f"AND($T{r1}>=0,NOT(ISBLANK({c_start}{r1})),NOT(_xlfn.ISFORMULA({c_start}{r1})))"

    sort_worksheet_children(sh_c)


def main() -> int:
    if not os.path.isfile(SRC_XLSX):
        print(f"ERROR: Missing {SRC_XLSX}", file=sys.stderr)
        return 1

    with zipfile.ZipFile(SRC_XLSX, "r") as zin:
        wb_root = etree.fromstring(zin.read("xl/workbook.xml"))
        rels_root = etree.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        sst_root = etree.fromstring(zin.read("xl/sharedStrings.xml"))

        rmap = {r.attrib["Id"]: r.attrib["Target"] for r in rels_root}
        sheet_paths = {s.attrib["name"]: "xl/" + rmap[s.attrib[f"{{{NS_R}}}id"]].lstrip("/") for s in wb_root.findall(f".//{{{NS_M}}}sheet")}

        sh_c = etree.fromstring(zin.read(sheet_paths["Costs"]))
        set_hidden_v29_marker(sh_c, sst_root)
        patch_costs_cf(sh_c)

        patched = {
            "xl/sharedStrings.xml": etree.tostring(sst_root, xml_declaration=True, encoding="UTF-8", standalone="yes"),
            sheet_paths["Costs"]: etree.tostring(sh_c, xml_declaration=True, encoding="UTF-8", standalone="yes"),
        }

        with zipfile.ZipFile(DST_XLSX, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                zout.writestr(item, patched.get(item.filename, zin.read(item.filename)))

    print(f"Built {DST_XLSX} cleanly!")
    return 0


if __name__ == "__main__":
    sys.exit(main())
