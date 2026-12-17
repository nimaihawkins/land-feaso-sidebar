#!/usr/bin/env python3
"""
NH Feaso — Build AU_Land_Feaso_Template_v24.xlsx from v23.xlsx.

Surgical ZIP + lxml.etree patch (never saves via openpyxl):
1. Inserts Col M ("GST (Y/N)") on Costs right after Escalate (Y/N) (Col L),
   shifting Costs cols M..AE -> N..AF across Costs, workbook.xml definedNames,
   GL Codes, Calc, and Budget Lines.
2. Adds 7 unlocked category GST Basis dropdown cells ("Ex GST" / "Inc GST")
   on Costs section banner rows (G34, G67, G374, G681, G988, G1024, G1061)
   with Defined Names In_GSTBasis_*, CF highlight for "Inc GST", and dynamic
   Col G headers.
3. Updates all 1,272 editable cost rows in Col H with Tier 1 GST normalisation:
   /IF(AND(In_GSTBasis_CAT="Inc GST",OR(M{R}=TRUE,M{R}="Y")),1+In_GSTRate,1)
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

SRC_XLSX = "template/AU_Land_Feaso_Template_v23.xlsx"
DST_XLSX = "template/AU_Land_Feaso_Template_v24.xlsx"

# (banner_row, col_header_row, defined_name)
GST_CATEGORIES = [
    (34, 36, "In_GSTBasis_ACQ"),
    (67, 70, "In_GSTBasis_PROF"),
    (374, 377, "In_GSTBasis_CIVIL"),
    (681, 684, "In_GSTBasis_STAT"),
    (988, 990, "In_GSTBasis_MKT"),
    (1024, 1026, "In_GSTBasis_HOLD"),
    (1061, 1064, "In_GSTBasis_BOND"),
]

# Editable cost blocks: (start_row, end_row, basis_name, default_yn)
EDITABLE_BLOCKS = [
    (39, 56, "In_GSTBasis_ACQ", "Y"),
    (71, 370, "In_GSTBasis_PROF", "Y"),
    (378, 677, "In_GSTBasis_CIVIL", "Y"),
    (685, 984, "In_GSTBasis_STAT", "N"),
    (993, 1020, "In_GSTBasis_MKT", "Y"),
    (1031, 1056, "In_GSTBasis_HOLD", "Y"),
    (1065, 1364, "In_GSTBasis_BOND", "N"),
]


def col_to_idx(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def idx_to_col(idx: int) -> str:
    out = []
    n = idx
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out.append(chr(65 + rem))
    return "".join(reversed(out))


def shift_col_str(col: str, min_col: int = 13, max_col: int = 40) -> str:
    ci = col_to_idx(col)
    if min_col <= ci <= max_col:
        return idx_to_col(ci + 1)
    return col


def shift_ref_token(tok: str) -> str:
    """Shift column letters >= M inside a cell/range/whole-col reference token."""
    def repl_cell(m):
        dollar_c, col, rest = m.group(1), m.group(2), m.group(3)
        return f"{dollar_c}{shift_col_str(col)}{rest}"

    # Handles A1, $A$1, A1:B2, $O:$P
    if ":" in tok:
        p1, p2 = tok.split(":", 1)
        return f"{shift_ref_token(p1)}:{shift_ref_token(p2)}"
    m_cell = re.match(r"^(\$?)([A-Z]{1,3})(\$\d+|\d+)$", tok)
    if m_cell:
        return repl_cell(m_cell)
    m_col = re.match(r"^(\$?)([A-Z]{1,3})$", tok)
    if m_col:
        return f"{m_col.group(1)}{shift_col_str(m_col.group(2))}"
    return tok


_FORMULA_TOKEN_RE = re.compile(
    r'"[^"]*"'
    r"|((?:'[^']+'|[A-Za-z0-9_]+)!)(\$?[A-Z]{1,3}(?:\$?\d+)?(?::\$?[A-Z]{1,3}(?:\$?\d+)?)?)"
    r"|(?<![A-Za-z0-9_!])(\$?)([A-Z]{1,3})(\$?\d+)(?![A-Za-z0-9_(])"
)


def shift_formula(formula: str, is_costs_sheet: bool) -> str:
    """Shift Costs!M+ references by +1 column without touching strings or other sheets' refs."""
    if not formula:
        return formula

    def repl(m):
        full = m.group(0)
        if full.startswith('"'):
            return full
        if m.group(1) is not None:
            sheet_prefix = m.group(1)
            ref_part = m.group(2)
            sname = sheet_prefix[:-1].strip("'")
            if sname == "Costs":
                return sheet_prefix + shift_ref_token(ref_part)
            return full
        if is_costs_sheet:
            dollar_c, col, row_part = m.group(3), m.group(4), m.group(5)
            return f"{dollar_c}{shift_col_str(col)}{row_part}"
        return full

    return _FORMULA_TOKEN_RE.sub(repl, formula)


def run_shifter_self_tests() -> None:
    assert shift_formula('IF(L1065="Y",INDEX(Calc!$K$5:$IP$8,1,MIN(240,MAX(1,N(I1065)))),1)', True) == \
        'IF(L1065="Y",INDEX(Calc!$K$5:$IP$8,1,MIN(240,MAX(1,N(I1065)))),1)'
    assert shift_formula('Costs!$B$71:$Q$370', False) == 'Costs!$B$71:$R$370'
    assert shift_formula('Costs!$O:$P', False) == 'Costs!$P:$Q'
    assert shift_formula('IF(S71<0,0,N(G71))', True) == 'IF(T71<0,0,N(G71))'
    assert shift_formula('IF(U37="Show",N(N37),0)', True) == 'IF(V37="Show",N(O37),0)'
    assert shift_formula('IF(Costs!S71<0,0,N(Costs!N71))', False) == 'IF(Costs!T71<0,0,N(Costs!O71))'
    assert shift_formula('AND($S71>=0,_xlfn.ISFORMULA(I71))', True) == 'AND($T71>=0,_xlfn.ISFORMULA(I71))'
    assert shift_formula('"Costs!M10"', True) == '"Costs!M10"'


def sort_worksheet_children(rt: etree._Element) -> None:
    children = list(rt)
    children.sort(key=lambda el: ORDER_RANK.get(etree.QName(el).localname, 999))
    for ch in children:
        rt.remove(ch)
    for ch in children:
        rt.append(ch)


def get_or_add_shared_string(sst_root: etree._Element, text: str) -> int:
    for idx, si in enumerate(sst_root.findall(f"{{{NS_M}}}si")):
        children = list(si)
        if len(children) == 1 and etree.QName(children[0]).localname == "t":
            if (children[0].text or "") == text:
                return idx
    new_si = etree.SubElement(sst_root, f"{{{NS_M}}}si")
    t_el = etree.SubElement(new_si, f"{{{NS_M}}}t")
    t_el.text = text
    if text != text.strip():
        t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    total = len(sst_root.findall(f"{{{NS_M}}}si"))
    sst_root.set("count", str(int(sst_root.attrib.get("count", total - 1)) + 1))
    sst_root.set("uniqueCount", str(total))
    return total - 1


def add_styles(st_root: etree._Element):
    fonts = st_root.find(f"{{{NS_M}}}fonts")
    fills = st_root.find(f"{{{NS_M}}}fills")
    borders = st_root.find(f"{{{NS_M}}}borders")
    cell_xfs = st_root.find(f"{{{NS_M}}}cellXfs")
    dxfs = st_root.find(f"{{{NS_M}}}dxfs")

    # Match existing workbook font family
    base_font = fonts[0].find(f"{{{NS_M}}}name")
    font_name = base_font.attrib.get("val", "Arial") if base_font is not None else "Arial"

    # Font 1: "Prices:" label on dark charcoal banner
    f_lbl = etree.SubElement(fonts, f"{{{NS_M}}}font")
    etree.SubElement(f_lbl, f"{{{NS_M}}}sz", val="8.5")
    etree.SubElement(f_lbl, f"{{{NS_M}}}color", rgb="FFD4D4D4")
    etree.SubElement(f_lbl, f"{{{NS_M}}}name", val=font_name)
    f_lbl_idx = len(fonts) - 1

    # Font 2: "Ex GST" badge text
    f_bdg = etree.SubElement(fonts, f"{{{NS_M}}}font")
    etree.SubElement(f_bdg, f"{{{NS_M}}}b")
    etree.SubElement(f_bdg, f"{{{NS_M}}}sz", val="8.5")
    etree.SubElement(f_bdg, f"{{{NS_M}}}color", rgb="FF1F1F1F")
    etree.SubElement(f_bdg, f"{{{NS_M}}}name", val=font_name)
    f_bdg_idx = len(fonts) - 1
    fonts.set("count", str(len(fonts)))

    # Fill 1: charcoal #1F1F1F (matches banner fill)
    fl_lbl = etree.SubElement(fills, f"{{{NS_M}}}fill")
    pf1 = etree.SubElement(fl_lbl, f"{{{NS_M}}}patternFill", patternType="solid")
    etree.SubElement(pf1, f"{{{NS_M}}}fgColor", rgb="FF1F1F1F")
    fl_lbl_idx = len(fills) - 1

    # Fill 2: light slate #E5E7EB for "Ex GST" badge
    fl_bdg = etree.SubElement(fills, f"{{{NS_M}}}fill")
    pf2 = etree.SubElement(fl_bdg, f"{{{NS_M}}}patternFill", patternType="solid")
    etree.SubElement(pf2, f"{{{NS_M}}}fgColor", rgb="FFE5E7EB")
    fl_bdg_idx = len(fills) - 1
    fills.set("count", str(len(fills)))

    # Border: thin #525252 all sides
    bd_bdg = etree.SubElement(borders, f"{{{NS_M}}}border")
    for side in ("left", "right", "top", "bottom"):
        s_el = etree.SubElement(bd_bdg, f"{{{NS_M}}}{side}", style="thin")
        etree.SubElement(s_el, f"{{{NS_M}}}color", rgb="FF525252")
    etree.SubElement(bd_bdg, f"{{{NS_M}}}diagonal")
    bd_bdg_idx = len(borders) - 1
    borders.set("count", str(len(borders)))

    # XF 1: "Prices:" label (locked)
    xf_lbl = etree.SubElement(
        cell_xfs, f"{{{NS_M}}}xf",
        numFmtId="0", fontId=str(f_lbl_idx), fillId=str(fl_lbl_idx), borderId="0", xfId="0",
        applyFont="1", applyFill="1", applyAlignment="1",
    )
    etree.SubElement(xf_lbl, f"{{{NS_M}}}alignment", horizontal="right", vertical="center")
    xf_lbl_idx = len(cell_xfs) - 1

    # XF 2: "Ex GST" / "Inc GST" badge (unlocked so user can use dropdown without sidebar)
    xf_bdg = etree.SubElement(
        cell_xfs, f"{{{NS_M}}}xf",
        numFmtId="0", fontId=str(f_bdg_idx), fillId=str(fl_bdg_idx), borderId=str(bd_bdg_idx), xfId="0",
        applyFont="1", applyFill="1", applyBorder="1", applyAlignment="1", applyProtection="1",
    )
    etree.SubElement(xf_bdg, f"{{{NS_M}}}alignment", horizontal="center", vertical="center")
    etree.SubElement(xf_bdg, f"{{{NS_M}}}protection", locked="0")
    xf_bdg_idx = len(cell_xfs) - 1
    cell_xfs.set("count", str(len(cell_xfs)))

    # DXF: warm amber highlight when cell == "Inc GST"
    dxf_inc = etree.SubElement(dxfs, f"{{{NS_M}}}dxf")
    df_font = etree.SubElement(dxf_inc, f"{{{NS_M}}}font")
    etree.SubElement(df_font, f"{{{NS_M}}}b")
    etree.SubElement(df_font, f"{{{NS_M}}}color", rgb="FF92400E")
    df_fill = etree.SubElement(dxf_inc, f"{{{NS_M}}}fill")
    df_pf = etree.SubElement(df_fill, f"{{{NS_M}}}patternFill", patternType="solid")
    etree.SubElement(df_pf, f"{{{NS_M}}}bgColor", rgb="FFFEF3C7")
    dxf_inc_idx = len(dxfs) - 1
    dxfs.set("count", str(len(dxfs)))

    return xf_lbl_idx, xf_bdg_idx, dxf_inc_idx


def insert_cell_sorted(row_el: etree._Element, col_idx_target: int, cell_el: etree._Element) -> None:
    children = list(row_el)
    for pos, ch in enumerate(children):
        r = ch.attrib.get("r", "")
        m = re.match(r"^([A-Z]+)\d+$", r)
        if m and col_to_idx(m.group(1)) > col_idx_target:
            row_el.insert(pos, cell_el)
            return
    row_el.append(cell_el)


def make_ss_cell(ref: str, style_id: int, ss_idx: int) -> etree._Element:
    c = etree.Element(f"{{{NS_M}}}c", r=ref, s=str(style_id), t="s")
    v = etree.SubElement(c, f"{{{NS_M}}}v")
    v.text = str(ss_idx)
    return c


def make_blank_cell(ref: str, style_id: int) -> etree._Element:
    return etree.Element(f"{{{NS_M}}}c", r=ref, s=str(style_id))


def transform_costs_sheet(
    sh4: etree._Element,
    ss_indices: dict,
    xf_lbl_idx: int,
    xf_bdg_idx: int,
    dxf_inc_idx: int,
) -> None:
    # 1. Dimension
    dim = sh4.find(f"{{{NS_M}}}dimension")
    if dim is not None and "ref" in dim.attrib:
        dim.set("ref", shift_ref_token(dim.attrib["ref"]))

    # 2. Cols: insert Col M (13) width 9, shift >= 13 by +1
    cols_el = sh4.find(f"{{{NS_M}}}cols")
    if cols_el is not None:
        new_cols = []
        inserted_m = False
        for col in list(cols_el):
            mn = int(col.attrib["min"])
            mx = int(col.attrib["max"])
            if mn >= 13:
                if not inserted_m:
                    new_cols.append(etree.Element(f"{{{NS_M}}}col", min="13", max="13", width="9", customWidth="1"))
                    inserted_m = True
                col.set("min", str(mn + 1))
                col.set("max", str(min(16384, mx + 1)))
            new_cols.append(col)
        for ch in list(cols_el):
            cols_el.remove(ch)
        for ch in new_cols:
            cols_el.append(ch)

    # 3. Shift all cells >= 13 and all formulas in sheetData
    row_map = {}
    for row in sh4.findall(f".//{{{NS_M}}}row"):
        rn = int(row.attrib["r"])
        row_map[rn] = row
        for c in row.findall(f"{{{NS_M}}}c"):
            ref = c.attrib["r"]
            m = re.match(r"^([A-Z]+)(\d+)$", ref)
            if m:
                col_s, row_s = m.group(1), m.group(2)
                if col_to_idx(col_s) >= 13:
                    c.set("r", f"{shift_col_str(col_s)}{row_s}")
            f_el = c.find(f"{{{NS_M}}}f")
            if f_el is not None:
                if "ref" in f_el.attrib:
                    f_el.set("ref", shift_ref_token(f_el.attrib["ref"]))
                if f_el.text:
                    f_el.text = shift_formula(f_el.text, is_costs_sheet=True)

    # 4. Shift mergeCells
    mc = sh4.find(f"{{{NS_M}}}mergeCells")
    if mc is not None:
        for m_el in mc:
            m_el.set("ref", shift_ref_token(m_el.attrib["ref"]))

    # 5. Shift conditionalFormatting
    for cf in sh4.findall(f"{{{NS_M}}}conditionalFormatting"):
        sq = cf.attrib.get("sqref", "")
        if sq:
            cf.set("sqref", " ".join(shift_ref_token(tok) for tok in sq.split()))
        for f_el in cf.findall(f".//{{{NS_M}}}formula"):
            if f_el.text:
                f_el.text = shift_formula(f_el.text, is_costs_sheet=True)

    # 6. Shift dataValidations & extend L_YN + add GST Basis list DV
    dvs = sh4.find(f"{{{NS_M}}}dataValidations")
    if dvs is not None:
        for dv in dvs:
            sq = dv.attrib.get("sqref", "")
            if sq:
                dv.set("sqref", " ".join(shift_ref_token(tok) for tok in sq.split()))
        dv_gst_line = etree.SubElement(
            dvs, f"{{{NS_M}}}dataValidation",
            type="list", allowBlank="0", showInputMessage="1", showErrorMessage="1",
            sqref="M39:M56 M71:M370 M378:M677 M685:M984 M993:M1020 M1031:M1056 M1065:M1364",
        )
        etree.SubElement(dv_gst_line, f"{{{NS_M}}}formula1").text = "L_YN"

        dv_gst_basis = etree.SubElement(
            dvs, f"{{{NS_M}}}dataValidation",
            type="list", allowBlank="0", showInputMessage="1", showErrorMessage="1",
            sqref="G34 G67 G374 G681 G988 G1024 G1061",
        )
        etree.SubElement(dv_gst_basis, f"{{{NS_M}}}formula1").text = '"Ex GST,Inc GST"'
        dvs.set("count", str(len(dvs)))

    # 7. Populate new Col M (col_idx = 13) across all sections
    def put_m(rn: int, el: etree._Element):
        insert_cell_sorted(row_map[rn], 13, el)

    for rn in (1, 61, 67, 374, 681, 988, 1024):
        put_m(rn, make_blank_cell(f"M{rn}", 32))
    for rn in (3, 34, 1061):
        put_m(rn, make_blank_cell(f"M{rn}", 45))
    put_m(2, make_blank_cell("M2", 397))

    put_m(9, make_blank_cell("M9", 462))
    for rn in range(10, 31):
        put_m(rn, make_blank_cell(f"M{rn}", 375))
    put_m(31, make_blank_cell("M31", 473))

    # Section 2: Acq
    put_m(36, make_ss_cell("M36", 462, ss_indices["GST (Y/N)"]))
    for rn in (37, 38):
        put_m(rn, make_ss_cell(f"M{rn}", 113, ss_indices["N"]))
    for rn in range(39, 57):
        put_m(rn, make_ss_cell(f"M{rn}", 48, ss_indices["Y"]))
    put_m(57, make_blank_cell("M57", 470))

    # Section 3: Contingency
    put_m(62, make_blank_cell("M62", 483))
    put_m(63, make_blank_cell("M63", 40))
    put_m(64, make_blank_cell("M64", 145))
    put_m(65, make_blank_cell("M65", 469))

    # Sections 4, 5, 6, 7, 8, 9
    for hdr_rn, tot_rn, st, en, val_key in [
        (70, 371, 71, 370, "Y"),
        (377, 678, 378, 677, "Y"),
        (684, 985, 685, 984, "N"),
        (990, 1021, 993, 1020, "Y"),
        (1026, 1057, 1031, 1056, "Y"),
        (1064, 1365, 1065, 1364, "N"),
    ]:
        put_m(hdr_rn, make_ss_cell(f"M{hdr_rn}", 462, ss_indices["GST (Y/N)"]))
        for rn in range(st, en + 1):
            put_m(rn, make_ss_cell(f"M{rn}", 48, ss_indices[val_key]))
        put_m(tot_rn, make_blank_cell(f"M{tot_rn}", 470))

    # Special locked rows in Mkt (991:992) & Hold (1027:1030)
    for rn in (991, 992):
        put_m(rn, make_ss_cell(f"M{rn}", 145, ss_indices["Y"]))
    for rn in (1027, 1028, 1029, 1030):
        put_m(rn, make_ss_cell(f"M{rn}", 113, ss_indices["N"]))

    # 8. Add "Prices:" in Col F & "Ex GST" badge in Col G on 7 banner rows + dynamic Col G header
    def set_or_replace_cell(rn: int, col_s: str, new_c: etree._Element):
        r_el = row_map[rn]
        target_ref = f"{col_s}{rn}"
        for existing in list(r_el):
            if existing.attrib.get("r") == target_ref:
                r_el.remove(existing)
                break
        insert_cell_sorted(r_el, col_to_idx(col_s), new_c)

    for hdr_rn, col_hdr_rn, basis_name in GST_CATEGORIES:
        set_or_replace_cell(hdr_rn, "F", make_ss_cell(f"F{hdr_rn}", xf_lbl_idx, ss_indices["Prices:"]))
        set_or_replace_cell(hdr_rn, "G", make_ss_cell(f"G{hdr_rn}", xf_bdg_idx, ss_indices["Ex GST"]))

        g_hdr_c = etree.Element(f"{{{NS_M}}}c", r=f"G{col_hdr_rn}", s="462", t="str")
        etree.SubElement(g_hdr_c, f"{{{NS_M}}}f").text = f'="Amount ($ "&IF({basis_name}="Inc GST","inc","exc")&" GST)"'
        etree.SubElement(g_hdr_c, f"{{{NS_M}}}v").text = "Amount ($ exc GST)"
        set_or_replace_cell(col_hdr_rn, "G", g_hdr_c)

    # 9. CF highlight for "Inc GST" on the 7 badge cells
    cf_gst = etree.SubElement(sh4, f"{{{NS_M}}}conditionalFormatting", sqref="G34 G67 G374 G681 G988 G1024 G1061")
    cf_rule = etree.SubElement(
        cf_gst, f"{{{NS_M}}}cfRule",
        type="cellIs", dxfId=str(dxf_inc_idx), priority="1", operator="equal",
    )
    etree.SubElement(cf_rule, f"{{{NS_M}}}formula").text = '"Inc GST"'

    # 10. Update Col H shared-formula masters on all 7 editable blocks (1,272 rows)
    updated_rows = 0
    for st, en, basis_name, _ in EDITABLE_BLOCKS:
        for rn in range(st, en + 1):
            r_el = row_map[rn]
            h_cell = next((c for c in r_el if c.attrib.get("r") == f"H{rn}"), None)
            if h_cell is None:
                continue
            f_el = h_cell.find(f"{{{NS_M}}}f")
            if f_el is not None and f_el.attrib.get("t") == "shared" and "ref" in f_el.attrib:
                ref_rng = f_el.attrib["ref"]
                m_rng = re.match(r"^H(\d+):H(\d+)$", ref_rng)
                assert m_rng and int(m_rng.group(1)) == rn, f"Unexpected shared ref {ref_rng} at H{rn}"
                span_cnt = int(m_rng.group(2)) - rn + 1
                f_el.text = (
                    f'IF(T{rn}<0,0,IF(E{rn}="Per Lot",IF(T{rn}>0,INDEX(Rev_StgLots,T{rn}),Rev_TotLots),'
                    f'IF(F{rn}="",1,F{rn}))*N(G{rn})/IF(AND({basis_name}="Inc GST",OR(M{rn}=TRUE,M{rn}="Y")),1+In_GSTRate,1))'
                )
                updated_rows += span_cnt

    assert updated_rows == 1272, f"Expected 1272 editable Col H rows updated, got {updated_rows}"

    # 11. Enforce strict ECMA-376 CT_Worksheet child order
    sort_worksheet_children(sh4)


def main() -> int:
    run_shifter_self_tests()
    if not os.path.isfile(SRC_XLSX):
        print(f"ERROR: Missing source template {SRC_XLSX}", file=sys.stderr)
        return 1

    with zipfile.ZipFile(SRC_XLSX, "r") as zin:
        wb_root = etree.fromstring(zin.read("xl/workbook.xml"))
        rels_root = etree.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        rmap = {r.attrib["Id"]: r.attrib["Target"] for r in rels_root}

        # Map sheet paths
        sheet_paths = {}
        for s in wb_root.findall(f".//{{{NS_M}}}sheet"):
            sname = s.attrib["name"]
            rid = s.attrib[f"{{{NS_R}}}id"]
            sheet_paths["xl/" + rmap[rid].lstrip("/")] = sname

        # 1. Update workbook.xml definedNames
        dns = wb_root.find(f"{{{NS_M}}}definedNames")
        for dn in dns.findall(f"{{{NS_M}}}definedName"):
            if dn.text and "Costs" in dn.text:
                dn.text = shift_formula(dn.text, is_costs_sheet=False)
        for hdr_rn, _, name in GST_CATEGORIES:
            new_dn = etree.SubElement(dns, f"{{{NS_M}}}definedName", name=name)
            new_dn.text = f"Costs!$G${hdr_rn}"

        # 2. Update styles.xml
        st_root = etree.fromstring(zin.read("xl/styles.xml"))
        xf_lbl_idx, xf_bdg_idx, dxf_inc_idx = add_styles(st_root)

        # 3. Update sharedStrings.xml
        sst_root = etree.fromstring(zin.read("xl/sharedStrings.xml"))
        ss_indices = {
            k: get_or_add_shared_string(sst_root, k)
            for k in ("GST (Y/N)", "Prices:", "Ex GST", "Inc GST", "Y", "N")
        }

        # 4. Patch modified parts and copy all other parts byte-for-byte
        patched = {
            "xl/workbook.xml": etree.tostring(wb_root, xml_declaration=True, encoding="UTF-8", standalone=True),
            "xl/styles.xml": etree.tostring(st_root, xml_declaration=True, encoding="UTF-8", standalone=True),
            "xl/sharedStrings.xml": etree.tostring(sst_root, xml_declaration=True, encoding="UTF-8", standalone=True),
        }

        shifted_ext = []
        for spath, sname in sheet_paths.items():
            raw_bytes = zin.read(spath)
            if sname == "Costs":
                sh4 = etree.fromstring(raw_bytes)
                transform_costs_sheet(sh4, ss_indices, xf_lbl_idx, xf_bdg_idx, dxf_inc_idx)
                patched[spath] = etree.tostring(sh4, xml_declaration=True, encoding="UTF-8", standalone=True)
            else:
                raw_txt = raw_bytes.decode("utf-8")
                if "Costs!" in raw_txt or "'Costs'!" in raw_txt:
                    sh_rt = etree.fromstring(raw_bytes)
                    cnt = 0
                    for f_el in sh_rt.findall(f".//{{{NS_M}}}f"):
                        if f_el.text and ("Costs!" in f_el.text or "'Costs'!" in f_el.text):
                            new_t = shift_formula(f_el.text, is_costs_sheet=False)
                            if new_t != f_el.text:
                                f_el.text = new_t
                                cnt += 1
                    if cnt > 0:
                        patched[spath] = etree.tostring(sh_rt, xml_declaration=True, encoding="UTF-8", standalone=True)
                        shifted_ext.append((sname, cnt))

        with zipfile.ZipFile(DST_XLSX, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = patched.get(item.filename, zin.read(item.filename))
                zout.writestr(item, data)

    print(f"Built {DST_XLSX} cleanly!")
    print(f"  External sheets shifted: {shifted_ext}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
