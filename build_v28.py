#!/usr/bin/env python3
"""
Build AU_Land_Feaso_Template_v28.xlsx from AU_Land_Feaso_Template_v27.xlsx (25 sheets).

Fixes & Enhancements:
  1. Costs Complex Mode Border & Visual Polish:
     - Top Land Summary box (B5:C7): closes top-right corner on C5 (medium top + right).
     - All 8 Complex Land Purchase cards (B{b}:N{b+9}): unified outer charcoal bounding box
       (medium top across B{b}:N{b}, medium left on B, medium right on N, thin internal dividers,
       medium bottom across B{b+9}:N{b+9}).
     - All 8 Complex Land Acquisition cards (B{a}:R{a+10}): removes vertical lines from
       sub-banner B{a}:R{a}, adds unified outer box + thin header top + crisp subtotal top.
     - Row 246 Grand Total Complex Acq: full 4-sided charcoal bounding box.
  2. Eliminates #N/A when switching Simple -> Complex:
     - Guards Simple Acq rows Costs!T128:T147 with IF(AND(In_LandMode="Simple",{k}<=$C$126),0,-1)
       and Costs!H128:H129 with IF(T{r}<0,0,N(G{r})).
     - Adds Complex Acq end month in Costs!Y{rk} (rows 152..243) and routes Calc!I1156 (ProjEnd)
       to MAX(Costs!Y152:Y243) when In_LandMode="Complex".
  3. Parent Parcel Live Link, Safe Sales GST Fallback, Red Orphan CF & Health Check:
     - Revenue!T7:T56 and T62:T111 default to live formula =Costs!$C$35 (keeps L_Parcels DV).
     - Revenue!W7:W56 and W62:W111 fall back to INDEX(LP_SalesGSTRate,1) instead of 0%.
     - Revenue!X7:X56 and X62:X111 flag orphaned/inactive parent parcels (0/1) in Complex mode,
       triggering red Conditional Formatting on Revenue!T and Setup!L79 Model Health REVIEW.
"""
import os
import sys
import zipfile
from lxml import etree

SRC_XLSX = os.path.join("template", "AU_Land_Feaso_Template_v27.xlsx")
DST_XLSX = os.path.join("template", "AU_Land_Feaso_Template_v28.xlsx")

NS_M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

N_PARCELS_MAX = 8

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


def col_to_idx(col: str) -> int:
    n = 0
    for ch in col:
        n = n * 26 + (ord(ch) - 64)
    return n


def idx_to_col(idx: int) -> str:
    s = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        s.append(chr(65 + rem))
    return "".join(reversed(s))


def upsert_cell(row_el: etree._Element, ref: str, style_id=None, t=None, f=None, v=None) -> etree._Element:
    col_i = col_to_idx("".join(ch for ch in ref if ch.isalpha()))
    existing = None
    insert_pos = len(row_el)
    for i, c in enumerate(row_el):
        c_ref = c.attrib.get("r", "")
        c_col_i = col_to_idx("".join(ch for ch in c_ref if ch.isalpha()))
        if c_ref == ref:
            existing = c
            break
        if c_col_i > col_i:
            insert_pos = i
            break
    if existing is None:
        c = etree.Element(f"{{{NS_M}}}c", r=ref)
        row_el.insert(insert_pos, c)
    else:
        c = existing
        for ch in list(c):
            c.remove(ch)
        for attr in ("t", "s"):
            if attr in c.attrib:
                del c.attrib[attr]
    if style_id is not None:
        c.set("s", str(style_id))
    if t is not None:
        c.set("t", t)
    if f is not None:
        f_el = etree.SubElement(c, f"{{{NS_M}}}f")
        f_el.text = f
    if v is not None:
        v_el = etree.SubElement(c, f"{{{NS_M}}}v")
        v_el.text = str(v)
    return c


class StyleBuilder:
    """Clones cellXfs with customized borders/fills/fonts while keeping styles.xml counts exact."""

    def __init__(self, st_root: etree._Element):
        self.st_root = st_root
        self.borders = st_root.find(f"{{{NS_M}}}borders")
        self.cell_xfs = st_root.find(f"{{{NS_M}}}cellXfs")
        self.dxfs = st_root.find(f"{{{NS_M}}}dxfs")
        self._border_cache = {}
        self._xf_cache = {}

    def _make_border(self, base_border_id: int, sides: dict) -> int:
        base_b = self.borders[base_border_id]
        new_b = etree.Element(f"{{{NS_M}}}border")
        for side_name in ("left", "right", "top", "bottom", "diagonal"):
            if side_name in sides:
                st = sides[side_name]
                if st is None:
                    etree.SubElement(new_b, f"{{{NS_M}}}{side_name}")
                else:
                    el = etree.SubElement(new_b, f"{{{NS_M}}}{side_name}", style=st)
                    etree.SubElement(el, f"{{{NS_M}}}color", rgb="FF1F1F1F")
            else:
                old_el = base_b.find(f"{{{NS_M}}}{side_name}")
                if old_el is not None:
                    new_b.append(etree.fromstring(etree.tostring(old_el)))
                else:
                    etree.SubElement(new_b, f"{{{NS_M}}}{side_name}")
        key = etree.tostring(new_b)
        if key in self._border_cache:
            return self._border_cache[key]
        self.borders.append(new_b)
        idx = len(self.borders) - 1
        self.borders.set("count", str(len(self.borders)))
        self._border_cache[key] = idx
        return idx

    def xf_with(self, base_xf_id: int, fill_id=None, font_id=None, align_left=False, **sides) -> int:
        cache_key = (base_xf_id, fill_id, font_id, align_left, tuple(sorted(sides.items())))
        if cache_key in self._xf_cache:
            return self._xf_cache[cache_key]
        base_xf = self.cell_xfs[base_xf_id]
        new_xf = etree.fromstring(etree.tostring(base_xf))
        base_bid = int(new_xf.attrib.get("borderId", "0"))
        new_bid = self._make_border(base_bid, sides)
        new_xf.set("borderId", str(new_bid))
        new_xf.set("applyBorder", "1")
        if fill_id is not None:
            new_xf.set("fillId", str(fill_id))
            new_xf.set("applyFill", "1")
        if font_id is not None:
            new_xf.set("fontId", str(font_id))
            new_xf.set("applyFont", "1")
        if align_left:
            al = new_xf.find(f"{{{NS_M}}}alignment")
            if al is None:
                al = etree.Element(f"{{{NS_M}}}alignment")
                new_xf.insert(0, al)
            al.set("horizontal", "left")
            al.set("vertical", "center")
            new_xf.set("applyAlignment", "1")
        self.cell_xfs.append(new_xf)
        idx = len(self.cell_xfs) - 1
        self.cell_xfs.set("count", str(len(self.cell_xfs)))
        self._xf_cache[cache_key] = idx
        return idx

    def add_red_alert_dxf(self) -> int:
        if self.dxfs is None:
            self.dxfs = etree.SubElement(self.st_root, f"{{{NS_M}}}dxfs", count="0")
        dxf = etree.SubElement(self.dxfs, f"{{{NS_M}}}dxf")
        font = etree.SubElement(dxf, f"{{{NS_M}}}font")
        etree.SubElement(font, f"{{{NS_M}}}b")
        etree.SubElement(font, f"{{{NS_M}}}color", rgb="FF991B1B")
        fill = etree.SubElement(dxf, f"{{{NS_M}}}fill")
        pf = etree.SubElement(fill, f"{{{NS_M}}}patternFill", patternType="solid")
        etree.SubElement(pf, f"{{{NS_M}}}bgColor", rgb="FFFEE2E2")
        self.dxfs.set("count", str(len(self.dxfs)))
        return len(self.dxfs) - 1


def set_cell_style(row_el: etree._Element, ref: str, style_id: int) -> None:
    c = row_el.find(f"{{{NS_M}}}c[@r='{ref}']")
    if c is None:
        c = upsert_cell(row_el, ref, style_id=style_id)
    else:
        c.set("s", str(style_id))


def re_style_cell(row_el: etree._Element, ref: str, sb: StyleBuilder, fill_id=None, font_id=None, align_left=False, **sides) -> None:
    c = row_el.find(f"{{{NS_M}}}c[@r='{ref}']")
    base_s = int(c.attrib.get("s", "0")) if c is not None else 0
    new_s = sb.xf_with(base_s, fill_id=fill_id, font_id=font_id, align_left=align_left, **sides)
    set_cell_style(row_el, ref, new_s)


def patch_costs(sh_c: etree._Element, sb: StyleBuilder) -> None:
    sd = sh_c.find(f"{{{NS_M}}}sheetData")
    rmap = {int(r.attrib["r"]): r for r in sd.findall(f"{{{NS_M}}}row")}

    # 1. Top Land Summary Box: close top-right corner on C5
    re_style_cell(rmap[5], "C5", sb, top="medium", right="medium")

    # 2. Guard Simple Section 2 rows (128..147) so hidden Simple formulas cannot leak #N/A into ProjEnd
    for k in range(1, 21):
        rn = 127 + k
        rr = rmap[rn]
        upsert_cell(rr, f"T{rn}", style_id=63, f=f'IF(AND(In_LandMode="Simple",{k}<=$C$126),0,-1)', v="0" if k <= 5 else "-1")
    upsert_cell(rmap[128], "G128", style_id=123, f=f"IF(T128<0,0,IF(IFERROR(N(G129),0)>0,0,FinA_DutyCalc))", v="0")
    upsert_cell(rmap[128], "H128", style_id=116, f=f"IF(T128<0,0,N(G128))", v="0")
    upsert_cell(rmap[129], "H129", style_id=116, f=f"IF(T129<0,0,IFERROR(N(G129),0))", v="0")

    # 3. Complex Land Purchase Cards (8 parcels, B{b}:N{b+9})
    for p in range(1, N_PARCELS_MAX + 1):
        b = 35 + (p - 1) * 11
        rb0, rb1, rb2 = rmap[b], rmap[b + 1], rmap[b + 2]

        # Row b+0: unified card top (medium top across B..N, med left B, med right N, thin bottom)
        for col_i in range(2, 15):  # B..N
            col = idx_to_col(col_i)
            kw = {"top": "medium", "bottom": "thin"}
            if col == "B":
                kw["left"] = "medium"
            elif col == "N":
                kw["right"] = "medium"
            re_style_cell(rb0, f"{col}{b}", sb, **kw)

        # Row b+1: price summary (clear top border from B, med left B, med right N, thin bottom)
        for col_i in range(2, 15):
            col = idx_to_col(col_i)
            kw = {"top": None, "bottom": "thin"}
            if col == "B":
                kw["left"] = "medium"
            elif col == "N":
                kw["right"] = "medium"
            re_style_cell(rb1, f"{col}{b+1}", sb, **kw)

        # Row b+2: tranche headers (thin top instead of medium, med left B, med right N, thin bottom)
        for col_i in range(2, 15):
            col = idx_to_col(col_i)
            kw = {"top": "thin", "bottom": "thin"}
            if col == "B":
                kw["left"] = "medium"
            elif col == "N":
                kw["right"] = "medium"
            re_style_cell(rb2, f"{col}{b+2}", sb, **kw)

        # 4. Complex Land Acquisition Cards (8 parcels, B{a}:R{a+10})
        a = 150 + (p - 1) * 12
        rs = b + 8
        ra0, ra1, rat = rmap[a], rmap[a + 1], rmap[a + 10]

        # Row a+0: sub-banner (#EDEDED fill_id=6, bold font_id=2 on B, med top across B..R, med left ONLY B, med right ONLY R, thin bottom)
        for col_i in range(2, 19):  # B..R
            col = idx_to_col(col_i)
            kw = {
                "fill_id": 6,
                "font_id": 2 if col == "B" else 0,
                "align_left": (col == "B"),
                "left": "medium" if col == "B" else None,
                "right": "medium" if col == "R" else None,
                "top": "medium",
                "bottom": "thin",
            }
            set_cell_style(ra0, f"{col}{a}", sb.xf_with(10, **kw))

        # Row a+1: column headers (thin top instead of medium, med left B, med right R, thin bottom)
        for col_i in range(2, 19):
            col = idx_to_col(col_i)
            kw = {"top": "thin", "bottom": "thin"}
            if col == "B":
                kw["left"] = "medium"
            elif col == "R":
                kw["right"] = "medium"
            re_style_cell(ra1, f"{col}{a+1}", sb, **kw)

        # Rows a+2..a+9: write Complex Acq end month in Col Y for ProjEnd
        for rd in (a + 2, a + 3):
            upsert_cell(rmap[rd], f"Y{rd}", style_id=63, f=f"IF(OR(T{rd}<0,H{rd}=0),0,MAX(1,N(I{rd})))", v="0")
        for rk in range(a + 4, a + 10):
            upsert_cell(
                rmap[rk], f"Y{rk}", style_id=63,
                f=f'IF(OR(T{rk}<0,H{rk}=0),0,IF(I{rk}="",IF(N(H{rs})>0,H{rs},In_LastSettle),MAX(1,N(I{rk})))+MAX(1,N(J{rk}))-1)',
                v="0",
            )

        # Row a+10: parcel subtotal (add thin top, keep med bottom, med left B, med right R)
        for col_i in range(2, 19):
            col = idx_to_col(col_i)
            kw = {"top": "thin", "bottom": "medium"}
            if col == "B":
                kw["left"] = "medium"
            elif col == "R":
                kw["right"] = "medium"
            re_style_cell(rat, f"{col}{a+10}", sb, **kw)

    # 5. Row 246: Grand Total Complex Acquisition Costs (full 4-sided charcoal bounding box)
    r246 = rmap[246]
    for col_i in range(2, 19):  # B..R
        col = idx_to_col(col_i)
        kw = {"top": "medium", "bottom": "medium"}
        if col == "B":
            kw["left"] = "medium"
            kw["fill_id"] = 6
            kw["font_id"] = 2
        elif col == "R":
            kw["right"] = "medium"
        re_style_cell(r246, f"{col}246", sb, **kw)

    sort_worksheet_children(sh_c)


def patch_calc(sh_calc: etree._Element) -> None:
    sd = sh_calc.find(f"{{{NS_M}}}sheetData")
    r1156 = sd.find(f".//{{{NS_M}}}row[@r='1156']")
    c = r1156.find(f"{{{NS_M}}}c[@r='I1156']")
    f_el = c.find(f"{{{NS_M}}}f")
    f_el.text = f_el.text.replace("MAX(Costs!U128:U147)", 'IF(In_LandMode="Complex",MAX(Costs!Y152:Y243),MAX(Costs!U128:U147))')
    sort_worksheet_children(sh_calc)


def patch_revenue(sh_r: etree._Element, red_dxf_id: int) -> None:
    sd = sh_r.find(f"{{{NS_M}}}sheetData")
    rmap = {int(r.attrib["r"]): r for r in sd.findall(f"{{{NS_M}}}row")}

    for rng in (range(7, 57), range(62, 112)):
        for rn in rng:
            rr = rmap[rn]
            # Live-link Parent Parcel to Costs!$C$35 by default (keeps L_Parcels dropdown DV)
            upsert_cell(rr, f"T{rn}", style_id=43, t="str", f="Costs!$C$35", v="Parcel 1")
            # Safe fallback to Parcel 1's Sales GST rate instead of 0% if T is blank/unmatched
            upsert_cell(
                rr, f"W{rn}",
                f=f'IF(T{rn}="",INDEX(LP_SalesGSTRate,1),IFERROR(INDEX(LP_SalesGSTRate,MATCH(T{rn},LP_Names,0)),INDEX(LP_SalesGSTRate,1)))',
                v="0",
            )
            # Orphan / unlinked parent parcel flag (0 = OK, 1 = active stage/superlot with invalid/inactive parcel)
            upsert_cell(
                rr, f"X{rn}",
                f=f'IF(AND(In_LandMode="Complex",D{rn}="Y"),IF(IFERROR(MATCH(T{rn},LP_Names,0),99)<=In_NParcels,0,1),0)',
                v="0",
            )

    # Red alert Conditional Formatting on T7:T56 (X7=1) and T62:T111 (X62=1)
    max_pri = 10
    for cf in sh_r.findall(f"{{{NS_M}}}conditionalFormatting"):
        for r in cf.findall(f"{{{NS_M}}}cfRule"):
            max_pri = max(max_pri, int(r.attrib.get("priority", "1")))

    for sq, expr in [("T7:T56", "X7=1"), ("T62:T111", "X62=1")]:
        max_pri += 1
        cf = etree.SubElement(sh_r, f"{{{NS_M}}}conditionalFormatting", sqref=sq)
        rule = etree.SubElement(cf, f"{{{NS_M}}}cfRule", type="expression", dxfId=str(red_dxf_id), priority=str(max_pri))
        etree.SubElement(rule, f"{{{NS_M}}}formula").text = expr

    dim = sh_r.find(f"{{{NS_M}}}dimension")
    if dim is not None:
        dim.set("ref", "A1:X112")
    sort_worksheet_children(sh_r)


def patch_setup(sh_set: etree._Element) -> None:
    c79 = sh_set.find(f".//{{{NS_M}}}c[@r='L79']")
    f_el = c79.find(f"{{{NS_M}}}f")
    f_el.text = (
        'AND(SUMPRODUCT((Revenue!D7:D56="Y")*((Revenue!E7:E56<=0)+(Revenue!G7:G56<=0)))=0,'
        'SUMPRODUCT((Revenue!D62:D111="Y")*(Revenue!G62:G111<=0))=0,'
        'SUM(Revenue!X7:X56)+SUM(Revenue!X62:X111)=0)'
    )
    sort_worksheet_children(sh_set)


def main() -> int:
    if not os.path.isfile(SRC_XLSX):
        print(f"ERROR: Missing {SRC_XLSX}", file=sys.stderr)
        return 1

    with zipfile.ZipFile(SRC_XLSX, "r") as zin:
        wb_root = etree.fromstring(zin.read("xl/workbook.xml"))
        rels_root = etree.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        st_root = etree.fromstring(zin.read("xl/styles.xml"))

        rmap = {r.attrib["Id"]: r.attrib["Target"] for r in rels_root}
        sheet_paths = {s.attrib["name"]: "xl/" + rmap[s.attrib[f"{{{NS_R}}}id"]].lstrip("/") for s in wb_root.findall(f".//{{{NS_M}}}sheet")}

        sb = StyleBuilder(st_root)
        red_dxf_id = sb.add_red_alert_dxf()

        sh_c = etree.fromstring(zin.read(sheet_paths["Costs"]))
        patch_costs(sh_c, sb)

        sh_calc = etree.fromstring(zin.read(sheet_paths["Calc"]))
        patch_calc(sh_calc)

        sh_r = etree.fromstring(zin.read(sheet_paths["Revenue"]))
        patch_revenue(sh_r, red_dxf_id)

        sh_set = etree.fromstring(zin.read(sheet_paths["Setup"]))
        patch_setup(sh_set)

        patched = {
            "xl/styles.xml": etree.tostring(st_root, xml_declaration=True, encoding="UTF-8", standalone="yes"),
            sheet_paths["Costs"]: etree.tostring(sh_c, xml_declaration=True, encoding="UTF-8", standalone="yes"),
            sheet_paths["Calc"]: etree.tostring(sh_calc, xml_declaration=True, encoding="UTF-8", standalone="yes"),
            sheet_paths["Revenue"]: etree.tostring(sh_r, xml_declaration=True, encoding="UTF-8", standalone="yes"),
            sheet_paths["Setup"]: etree.tostring(sh_set, xml_declaration=True, encoding="UTF-8", standalone="yes"),
        }

        with zipfile.ZipFile(DST_XLSX, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                zout.writestr(item, patched.get(item.filename, zin.read(item.filename)))

    print(f"Built {DST_XLSX} cleanly!")
    return 0


if __name__ == "__main__":
    sys.exit(main())
