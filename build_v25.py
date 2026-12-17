#!/usr/bin/env python3
"""
NH Feaso — Build AU_Land_Feaso_Template_v25.xlsx from v24.xlsx (Wave 4A).

Surgical ZIP + lxml.etree patch (never saves via openpyxl):
1. Setup: Dynamic bottom border on Stage Schedule (ROW()=21+In_NStages), clear
   static Row 42 bottom borders, and paint inactive stage rows (#F0F0ED) with
   no side borders so there is no hollow white box.
2. Costs: Relocate X37->Y37 & X62->Y62 (updating In_DutyM / In_ContMeth), unhide
   Col X (width=2) as a clean right canvas margin so Col W right borders render
   crisply, and set R991:R992 height=28pt so wrapped Marketing notes fit cleanly.
3. Critical Path: Remove stray I4 fill, expand ASSUMPTIONS card cleanly across
   B4:L15 (merging H5:L5, H11:L11, H15:L15) so all dates and notes sit inside the
   black border.
4. Loans: Add _xlfn.ISFORMULA(K9) Conditional Formatting on K9:IP9 (mint green
   linked to $D$6 vs cream/cobalt hardcoded).
"""
import os
import re
import sys
import zipfile
from lxml import etree

NS_M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

CT_WORKSHEET_ORDER = [
    "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData",
    "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter",
    "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr",
    "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions",
    "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks",
    "customProperties", "cellWatches", "ignoredErrors", "smartTags",
    "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF",
    "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst",
]
ORDER_RANK = {name: idx for idx, name in enumerate(CT_WORKSHEET_ORDER)}

SRC_XLSX = "template/AU_Land_Feaso_Template_v24.xlsx"
DST_XLSX = "template/AU_Land_Feaso_Template_v25.xlsx"


def sort_worksheet_children(rt: etree._Element) -> None:
    children = list(rt)
    children.sort(key=lambda el: ORDER_RANK.get(etree.QName(el).localname, 999))
    for ch in children:
        rt.remove(ch)
    for ch in children:
        rt.append(ch)


def col_to_idx(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def set_cell_style(row_el: etree._Element, ref: str, style_id: int) -> etree._Element:
    c = next((ch for ch in row_el if ch.attrib.get("r") == ref), None)
    if c is None:
        c = etree.Element(f"{{{NS_M}}}c", r=ref, s=str(style_id))
        col_s = re.match(r"^([A-Z]+)", ref).group(1)
        t_idx = col_to_idx(col_s)
        inserted = False
        for pos, ch in enumerate(list(row_el)):
            m = re.match(r"^([A-Z]+)", ch.attrib.get("r", ""))
            if m and col_to_idx(m.group(1)) > t_idx:
                row_el.insert(pos, c)
                inserted = True
                break
        if not inserted:
            row_el.append(c)
    else:
        c.set("s", str(style_id))
    return c


def update_styles(st_root: etree._Element) -> dict:
    cell_xfs = st_root.find(f"{{{NS_M}}}cellXfs")
    dxfs = st_root.find(f"{{{NS_M}}}dxfs")
    borders = st_root.find(f"{{{NS_M}}}borders")

    # 1. Fix dxfs[73..75] (Setup inactive stage rows) -> canvas #F0F0ED, no borders
    for idx in (73, 74, 75):
        d = dxfs[idx]
        for ch in list(d):
            d.remove(ch)
        f_el = etree.SubElement(d, f"{{{NS_M}}}font")
        etree.SubElement(f_el, f"{{{NS_M}}}color", rgb="FFF0F0ED")
        fl_el = etree.SubElement(d, f"{{{NS_M}}}fill")
        pf = etree.SubElement(fl_el, f"{{{NS_M}}}patternFill", patternType="solid")
        etree.SubElement(pf, f"{{{NS_M}}}bgColor", rgb="FFF0F0ED")
        bd_el = etree.SubElement(d, f"{{{NS_M}}}border")
        for side in ("left", "right", "top", "bottom"):
            etree.SubElement(bd_el, f"{{{NS_M}}}{side}", style="none")

    # 2. Add Loans Row 9 CF dxfs (mint green linked, cream/cobalt manual)
    dxf_linked = etree.SubElement(dxfs, f"{{{NS_M}}}dxf")
    f1 = etree.SubElement(dxf_linked, f"{{{NS_M}}}font")
    etree.SubElement(f1, f"{{{NS_M}}}color", rgb="FF14532D")
    fl1 = etree.SubElement(dxf_linked, f"{{{NS_M}}}fill")
    pf1 = etree.SubElement(fl1, f"{{{NS_M}}}patternFill", patternType="solid")
    etree.SubElement(pf1, f"{{{NS_M}}}bgColor", rgb="FFDDF3E4")
    dxf_linked_idx = len(dxfs) - 1

    dxf_manual = etree.SubElement(dxfs, f"{{{NS_M}}}dxf")
    f2 = etree.SubElement(dxf_manual, f"{{{NS_M}}}font")
    etree.SubElement(f2, f"{{{NS_M}}}color", rgb="FF0033CC")
    fl2 = etree.SubElement(dxf_manual, f"{{{NS_M}}}fill")
    pf2 = etree.SubElement(fl2, f"{{{NS_M}}}patternFill", patternType="solid")
    etree.SubElement(pf2, f"{{{NS_M}}}bgColor", rgb="FFFEF6D8")
    dxf_manual_idx = len(dxfs) - 1
    dxfs.set("count", str(len(dxfs)))

    # 3. Add Critical Path body/bottom styles (matching existing fontIds 3, 5 and borderIds 35, 36, 39)
    # borderId=0 (no border), borderId=35 (bottom:medium), borderId=36 (right:medium, bottom:medium), borderId=39 (right:medium)
    bd_bot_right = borders[36]
    assert bd_bot_right.find(f"{{{NS_M}}}right") is not None

    def add_xf(**attrs_and_align):
        align = attrs_and_align.pop("align", None)
        xf = etree.SubElement(cell_xfs, f"{{{NS_M}}}xf", **{k: str(v) for k, v in attrs_and_align.items()})
        if align:
            etree.SubElement(xf, f"{{{NS_M}}}alignment", **align)
        return len(cell_xfs) - 1

    cp_body_center_plain = add_xf(
        numFmtId=0, fontId=3, fillId=0, borderId=0, xfId=0,
        applyFont=1, applyAlignment=1,
        align={"horizontal": "left", "vertical": "center"},
    )
    cp_body_italic_plain = add_xf(
        numFmtId=0, fontId=5, fillId=0, borderId=0, xfId=0,
        applyFont=1, applyAlignment=1,
        align={"horizontal": "left", "vertical": "center"},
    )
    cp_body_right = add_xf(
        numFmtId=0, fontId=0, fillId=0, borderId=39, xfId=0,
        applyBorder=1,
    )
    cp_bot_italic_mid = add_xf(
        numFmtId=0, fontId=5, fillId=0, borderId=35, xfId=0,
        applyFont=1, applyBorder=1, applyAlignment=1,
        align={"horizontal": "left", "vertical": "center"},
    )
    cp_bot_right = add_xf(
        numFmtId=0, fontId=0, fillId=0, borderId=36, xfId=0,
        applyBorder=1,
    )
    cell_xfs.set("count", str(len(cell_xfs)))

    return {
        "dxf_linked": dxf_linked_idx,
        "dxf_manual": dxf_manual_idx,
        "cp_body_center_plain": cp_body_center_plain,
        "cp_body_italic_plain": cp_body_italic_plain,
        "cp_body_right": cp_body_right,
        "cp_bot_italic_mid": cp_bot_italic_mid,
        "cp_bot_right": cp_bot_right,
    }


def patch_setup(sh3: etree._Element) -> None:
    # 1. Remove static Row 42 bottom:medium styles -> regular row styles
    r42_map = {"F42": 446, "G42": 400, "H42": 401, "I42": 401, "J42": 401, "K42": 401, "L42": 402, "M42": 447}
    for row in sh3.findall(f".//{{{NS_M}}}row"):
        if int(row.attrib["r"]) == 42:
            for c in row.findall(f"{{{NS_M}}}c"):
                if c.attrib["r"] in r42_map:
                    c.set("s", str(r42_map[c.attrib["r"]]))

    # 2. Update F22:M71 bottom border CF formula: ROW()=MAX(42,21+In_NStages) -> ROW()=21+In_NStages
    for cf in sh3.findall(f"{{{NS_M}}}conditionalFormatting"):
        if cf.attrib.get("sqref") == "F22:M71":
            for f_el in cf.findall(f".//{{{NS_M}}}formula"):
                if f_el.text == "ROW()=MAX(42,21+In_NStages)":
                    f_el.text = "ROW()=21+In_NStages"

    sort_worksheet_children(sh3)


def patch_costs(sh4: etree._Element) -> None:
    # 1. Split cols 24..32 so Col X (24) is visible width=2 canvas right margin, Y..AF (25..32) hidden
    cols_el = sh4.find(f"{{{NS_M}}}cols")
    new_cols = []
    for col in list(cols_el):
        mn, mx = int(col.attrib["min"]), int(col.attrib["max"])
        if mn == 24 and mx == 32:
            new_cols.append(etree.Element(f"{{{NS_M}}}col", min="24", max="24", width="2", customWidth="1"))
            new_cols.append(etree.Element(f"{{{NS_M}}}col", min="25", max="32", width="14", hidden="1", customWidth="1"))
        else:
            new_cols.append(col)
    for ch in list(cols_el):
        cols_el.remove(ch)
    for ch in new_cols:
        cols_el.append(ch)

    # 2. Relocate X37 -> Y37 and X62 -> Y62; set R991 & R992 ht=28
    for row in sh4.findall(f".//{{{NS_M}}}row"):
        rn = int(row.attrib["r"])
        if rn in (37, 62):
            for c in row.findall(f"{{{NS_M}}}c"):
                if c.attrib["r"] == f"X{rn}":
                    c.set("r", f"Y{rn}")
        elif rn in (991, 992):
            row.set("ht", "28")
            row.set("customHeight", "1")

    sort_worksheet_children(sh4)


def patch_critical_path(sh8: etree._Element, st_ids: dict) -> None:
    # Expand ASSUMPTIONS card cleanly from B4:H15 to B4:L15
    row_map = {int(row.attrib["r"]): row for row in sh8.findall(f".//{{{NS_M}}}row")}

    # Clear stray grey fill on I4..L4 -> clean header spanning H4:L4, right border on L4
    r4 = row_map[4]
    for col_s in ("H", "I", "J", "K"):
        set_cell_style(r4, f"{col_s}4", 505)  # top:medium, header fill, no right border
    set_cell_style(r4, "L4", 506)  # top:medium, right:medium, header fill

    # Rows 5..14: H..K plain, L right:medium
    for rn in range(5, 15):
        r_el = row_map[rn]
        if rn == 5:
            set_cell_style(r_el, "H5", st_ids["cp_body_center_plain"])
        elif rn == 11:
            set_cell_style(r_el, "H11", st_ids["cp_body_italic_plain"])
        else:
            set_cell_style(r_el, f"H{rn}", 315)
        for col_s in ("I", "J", "K"):
            set_cell_style(r_el, f"{col_s}{rn}", 315)
        set_cell_style(r_el, f"L{rn}", st_ids["cp_body_right"])

    # Row 15: H..K bottom:medium, L bottom:medium + right:medium
    r15 = row_map[15]
    set_cell_style(r15, "H15", st_ids["cp_bot_italic_mid"])
    for col_s in ("I", "J", "K"):
        set_cell_style(r15, f"{col_s}15", 472)
    set_cell_style(r15, "L15", st_ids["cp_bot_right"])

    # Update merges: replace H5:I5 with H5:L5, add H11:L11 and H15:L15
    mc = sh8.find(f"{{{NS_M}}}mergeCells")
    for m_el in list(mc):
        if m_el.attrib.get("ref") == "H5:I5":
            m_el.set("ref", "H5:L5")
    existing_merges = {m_el.attrib.get("ref") for m_el in mc}
    for ref in ("H11:L11", "H15:L15"):
        if ref not in existing_merges:
            etree.SubElement(mc, f"{{{NS_M}}}mergeCell", ref=ref)
    mc.set("count", str(len(mc)))

    sort_worksheet_children(sh8)


def patch_loans(sh9: etree._Element, st_ids: dict) -> None:
    # Remove any existing K9:IP9 CF, then add _xlfn.ISFORMULA(K9) + manual CF
    for cf in list(sh9.findall(f"{{{NS_M}}}conditionalFormatting")):
        if cf.attrib.get("sqref") == "K9:IP9":
            sh9.remove(cf)

    cf = etree.SubElement(sh9, f"{{{NS_M}}}conditionalFormatting", sqref="K9:IP9")
    r1 = etree.SubElement(cf, f"{{{NS_M}}}cfRule", type="expression", dxfId=str(st_ids["dxf_linked"]), priority="1")
    etree.SubElement(r1, f"{{{NS_M}}}formula").text = "_xlfn.ISFORMULA(K9)"
    r2 = etree.SubElement(cf, f"{{{NS_M}}}cfRule", type="expression", dxfId=str(st_ids["dxf_manual"]), priority="2")
    etree.SubElement(r2, f"{{{NS_M}}}formula").text = "AND(NOT(ISBLANK(K9)),NOT(_xlfn.ISFORMULA(K9)))"

    sort_worksheet_children(sh9)


def main() -> int:
    if not os.path.isfile(SRC_XLSX):
        print(f"ERROR: Missing {SRC_XLSX}", file=sys.stderr)
        return 1

    with zipfile.ZipFile(SRC_XLSX, "r") as zin:
        wb_root = etree.fromstring(zin.read("xl/workbook.xml"))
        rels_root = etree.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        rmap = {r.attrib["Id"]: r.attrib["Target"] for r in rels_root}

        sheet_paths = {}
        for s in wb_root.findall(f".//{{{NS_M}}}sheet"):
            sheet_paths[s.attrib["name"]] = "xl/" + rmap[s.attrib[f"{{{NS_R}}}id"]].lstrip("/")

        # Update Defined Names In_DutyM & In_ContMeth
        for dn in wb_root.findall(f".//{{{NS_M}}}definedName"):
            nm = dn.attrib.get("name")
            if nm == "In_DutyM":
                dn.text = "Costs!$Y$37"
            elif nm == "In_ContMeth":
                dn.text = "Costs!$Y$62"

        st_root = etree.fromstring(zin.read("xl/styles.xml"))
        st_ids = update_styles(st_root)

        sh3 = etree.fromstring(zin.read(sheet_paths["Setup"]))
        patch_setup(sh3)

        sh4 = etree.fromstring(zin.read(sheet_paths["Costs"]))
        patch_costs(sh4)

        sh8 = etree.fromstring(zin.read(sheet_paths["Critical Path"]))
        patch_critical_path(sh8, st_ids)

        sh9 = etree.fromstring(zin.read(sheet_paths["Loans"]))
        patch_loans(sh9, st_ids)

        patched = {
            "xl/workbook.xml": etree.tostring(wb_root, xml_declaration=True, encoding="UTF-8", standalone=True),
            "xl/styles.xml": etree.tostring(st_root, xml_declaration=True, encoding="UTF-8", standalone=True),
            sheet_paths["Setup"]: etree.tostring(sh3, xml_declaration=True, encoding="UTF-8", standalone=True),
            sheet_paths["Costs"]: etree.tostring(sh4, xml_declaration=True, encoding="UTF-8", standalone=True),
            sheet_paths["Critical Path"]: etree.tostring(sh8, xml_declaration=True, encoding="UTF-8", standalone=True),
            sheet_paths["Loans"]: etree.tostring(sh9, xml_declaration=True, encoding="UTF-8", standalone=True),
        }

        with zipfile.ZipFile(DST_XLSX, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                zout.writestr(item, patched.get(item.filename, zin.read(item.filename)))

    print(f"Built {DST_XLSX} cleanly!")
    return 0


if __name__ == "__main__":
    sys.exit(main())
