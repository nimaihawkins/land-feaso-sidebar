#!/usr/bin/env python3
"""
Build AU_Land_Feaso_Template_v27.xlsx from AU_Land_Feaso_Template_v25.xlsx (25 sheets).

Wave 4B Consolidated (in-Costs Multi-Parcel Land Acquisition):
  1. Drops the separate 26th 'Land Parcels' tab and consolidates up to 8 parcels
     directly inside Costs Section 1 (Land Purchase) and Section 2 (Land Acquisition Costs).
  2. Each parcel has its own GST Treatment, per-parcel Entered Price Basis (Ex/Inc GST),
     MS Cost Base Override ($), global 1-5 Tranches (Deposit/Progress Pmt only) + locked
     Settlement balance, Individual Duty, and global 2-8 Acquisition Cost rows.
  3. Simple Mode keeps Costs!C4 editable and removes 'Settlement' from tranche Type DV
     (Costs!E11:E30 = "Deposit,Progress Pmt", E31 = locked "Settlement").
  4. Complex Mode locks & greys out Costs!C5 ("Total land price ($ inc GST)") to =SUM(LP_IncGST),
     shows per-parcel Section 1 & Section 2 boxes, and shows Revenue Col T ('Parent Parcel')
     cleanly to the LEFT of Notes (Col U).
  5. Surgical ZIP + lxml.etree patcher (never saves with openpyxl).
"""
import os
import re
import sys
import zipfile
from lxml import etree

SRC_XLSX = os.path.join("template", "AU_Land_Feaso_Template_v25.xlsx")
DST_XLSX = os.path.join("template", "AU_Land_Feaso_Template_v27.xlsx")

NS_M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

N_PARCELS_MAX = 8
N_TRANCHES_MAX = 5
N_ACQ_MAX = 8  # rows 1..2 duty, rows 3..8 editable (6 rows)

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


def get_or_add_ss(sst_root: etree._Element, text: str) -> int:
    for i, si in enumerate(sst_root):
        if len(si) == 1 and si[0].tag == f"{{{NS_M}}}t" and (si[0].text or "") == text:
            return i
        if "".join(si.itertext()) == text and len(si) == 1 and si[0].tag == f"{{{NS_M}}}t":
            return i
    si = etree.SubElement(sst_root, f"{{{NS_M}}}si")
    t = etree.SubElement(si, f"{{{NS_M}}}t")
    if text != text.strip() or "\n" in text:
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    t.text = text
    idx = len(sst_root) - 1
    sst_root.set("count", str(int(sst_root.attrib.get("count", str(idx))) + 1))
    sst_root.set("uniqueCount", str(len(sst_root)))
    return idx


def get_or_create_row(sd: etree._Element, rmap: dict, r_num: int) -> etree._Element:
    if r_num in rmap:
        return rmap[r_num]
    r_el = etree.Element(f"{{{NS_M}}}row", r=str(r_num))
    rmap[r_num] = r_el
    sd.append(r_el)
    return r_el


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
        f_el.text = f.lstrip("=")
    if v is not None:
        v_el = etree.SubElement(c, f"{{{NS_M}}}v")
        v_el.text = str(v)
    return c


# ==============================================================================
# 1. DETERMINISTIC COSTS ROW-SHIFT ENGINE
# ==============================================================================
def shift_costs_row(r: int) -> int:
    if r <= 4:
        return r
    if r <= 32:
        return r + 1      # +1 (Complex Total Land Price inserted at Row 5)
    if r <= 57:
        return r + 91     # +91 (Complex Land Purchase boxes at Rows 34..123)
    return r + 189        # +189 (Complex Land Acq boxes at Rows 149..246)


_EXT_COSTS_RE = re.compile(r"(Costs!\$?[A-Z]{1,3}\$?)(\d+)(:\$?[A-Z]{1,3}\$?)?(\d+)?")
_ANY_REF_RE = re.compile(
    r"(?:'[^']+'|[A-Za-z_][A-Za-z0-9_.]*)!\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?"
    r"|(?<![A-Za-z0-9_!'$])(\$?[A-Z]{1,3}\$?)(\d+)(?![A-Za-z0-9_!(])"
)


def _sub_outside_quotes(formula: str, fn) -> str:
    if not formula or ("Costs!" not in formula and fn is _ext_sub):
        return formula
    parts = re.split(r'("[^"]*")', formula)
    for i in range(0, len(parts), 2):
        parts[i] = fn(parts[i])
    return "".join(parts)


def _ext_sub(chunk: str) -> str:
    def repl(m):
        p1, r1, p2, r2 = m.group(1), int(m.group(2)), m.group(3), m.group(4)
        out = f"{p1}{shift_costs_row(r1)}"
        if p2 and r2:
            out += f"{p2}{shift_costs_row(int(r2))}"
        return out
    return _EXT_COSTS_RE.sub(repl, chunk)


def _int_sub(chunk: str) -> str:
    def repl(m):
        full = m.group(0)
        if "!" in full:
            return _ext_sub(full) if full.startswith("Costs!") else full
        return f"{m.group(1)}{shift_costs_row(int(m.group(2)))}"
    return _ANY_REF_RE.sub(repl, chunk)


def shift_external_costs_refs(formula: str) -> str:
    if not formula or "Costs!" not in formula:
        return formula
    return _sub_outside_quotes(formula, _ext_sub)


def shift_internal_costs_refs(formula: str) -> str:
    if not formula:
        return formula
    parts = re.split(r'("[^"]*")', formula)
    for i in range(0, len(parts), 2):
        parts[i] = _int_sub(parts[i])
    return "".join(parts)


def shift_ref_range(ref_str: str) -> str:
    def repl(m):
        return f"{m.group(1)}{shift_costs_row(int(m.group(2)))}"
    return re.sub(r"(\$?[A-Z]{1,3}\$?)(\d+)", repl, ref_str)


# ==============================================================================
# 2. STYLES
# ==============================================================================
def add_v27_styles(st_root: etree._Element) -> dict:
    cell_xfs = st_root.find(f"{{{NS_M}}}cellXfs")

    # 1. Locked badge (Costs!J3, L3)
    xf_583 = cell_xfs[583]
    xf_locked_badge = etree.fromstring(etree.tostring(xf_583))
    prot = xf_locked_badge.find(f"{{{NS_M}}}protection")
    if prot is not None:
        prot.set("locked", "1")
    cell_xfs.append(xf_locked_badge)
    locked_badge_idx = len(cell_xfs) - 1

    # 2. Locked grey currency (Costs!C5 in Complex Mode — clone xf[456] border/font/fmt, use fillId="19" grey)
    xf_456 = cell_xfs[456]
    xf_grey_curr = etree.fromstring(etree.tostring(xf_456))
    xf_grey_curr.set("fontId", "3")
    xf_grey_curr.set("fillId", "19")
    prot = xf_grey_curr.find(f"{{{NS_M}}}protection")
    if prot is not None:
        prot.set("locked", "1")
    else:
        etree.SubElement(xf_grey_curr, f"{{{NS_M}}}protection", locked="1")
        xf_grey_curr.set("applyProtection", "1")
    cell_xfs.append(xf_grey_curr)
    locked_grey_curr_idx = len(cell_xfs) - 1

    # 3. Locked green percentage (0.00%) for Eff. Sales GST (%)
    xf_116 = cell_xfs[116]
    xf_locked_pct = etree.fromstring(etree.tostring(xf_116))
    xf_locked_pct.set("numFmtId", "10")
    xf_locked_pct.set("applyNumberFormat", "1")
    cell_xfs.append(xf_locked_pct)
    locked_pct_idx = len(cell_xfs) - 1

    # 4. Unlocked integer centered (for C34 / C149 steppers)
    xf_122 = cell_xfs[122]
    xf_int = etree.fromstring(etree.tostring(xf_122))
    xf_int.set("numFmtId", "1")
    xf_int.set("applyNumberFormat", "1")
    al = xf_int.find(f"{{{NS_M}}}alignment")
    if al is None:
        al = etree.Element(f"{{{NS_M}}}alignment")
        xf_int.insert(0, al)
    al.set("horizontal", "center")
    al.set("vertical", "center")
    xf_int.set("applyAlignment", "1")
    cell_xfs.append(xf_int)
    unlocked_int_idx = len(cell_xfs) - 1

    # 5. Locked centered text ("Settlement" in Col E)
    xf_106 = cell_xfs[106]
    xf_locked_txt = etree.fromstring(etree.tostring(xf_106))
    al2 = xf_locked_txt.find(f"{{{NS_M}}}alignment")
    if al2 is None:
        al2 = etree.Element(f"{{{NS_M}}}alignment")
        xf_locked_txt.insert(0, al2)
    al2.set("horizontal", "center")
    al2.set("vertical", "center")
    xf_locked_txt.set("applyAlignment", "1")
    cell_xfs.append(xf_locked_txt)
    locked_center_txt_idx = len(cell_xfs) - 1

    cell_xfs.set("count", str(len(cell_xfs)))
    return {
        "locked_badge": locked_badge_idx,
        "locked_grey_curr": locked_grey_curr_idx,
        "locked_pct": locked_pct_idx,
        "unlocked_int": unlocked_int_idx,
        "locked_center_txt": locked_center_txt_idx,
    }


# ==============================================================================
# 3. PATCH COSTS (SHIFT + SECTION 1 & 2 CONSOLIDATED MULTI-PARCEL)
# ==============================================================================
def patch_costs(sh_c: etree._Element, sst_root: etree._Element, st_ids: dict) -> None:
    # A. Shift all existing rows, cells, formulas, merges, DVs, CFs
    sd = sh_c.find(f"{{{NS_M}}}sheetData")
    for row in sd.findall(f"{{{NS_M}}}row"):
        old_r = int(row.attrib["r"])
        new_r = shift_costs_row(old_r)
        row.set("r", str(new_r))
        for c in row.findall(f"{{{NS_M}}}c"):
            old_ref = c.attrib["r"]
            col_part = "".join(ch for ch in old_ref if ch.isalpha())
            c.set("r", f"{col_part}{new_r}")
            f_el = c.find(f"{{{NS_M}}}f")
            if f_el is not None:
                if f_el.text:
                    f_el.text = shift_internal_costs_refs(f_el.text)
                if "ref" in f_el.attrib:
                    f_el.set("ref", shift_ref_range(f_el.attrib["ref"]))

    mc_el = sh_c.find(f"{{{NS_M}}}mergeCells")
    if mc_el is not None:
        for mc in mc_el.findall(f"{{{NS_M}}}mergeCell"):
            mc.set("ref", shift_ref_range(mc.attrib["ref"]))

    dvs_el = sh_c.find(f"{{{NS_M}}}dataValidations")
    if dvs_el is not None:
        for dv in dvs_el.findall(f"{{{NS_M}}}dataValidation"):
            dv.set("sqref", " ".join(shift_ref_range(tok) for tok in dv.attrib["sqref"].split()))

    for cf in sh_c.findall(f"{{{NS_M}}}conditionalFormatting"):
        cf.set("sqref", " ".join(shift_ref_range(tok) for tok in cf.attrib["sqref"].split()))
        for f_el in cf.findall(f".//{{{NS_M}}}formula"):
            if f_el.text:
                f_el.text = shift_internal_costs_refs(f_el.text)

    # B. Shared strings needed for v27
    ss_keys = [
        "Prices:", "Inc GST", "Ex GST", "Land:", "Simple", "Parcels:", "Agg. Duty:", "N", "Y",
        "Total land price ($ inc GST)", "◄ Calculated total across active parcels below (Complex Land Mode)",
        "Tranches / parcel (1–5)", "Rows / parcel (2–8)",
        "Taxable Supply (Full GST)", "Entered:", "MS Cost Base:", "Eff. Sales GST %:", "Sales Alloc ($):",
        "GST on purchase ($):", "Price (ex GST):", "Price (inc GST):", "Indiv. Duty ($):",
        "GL code", "Parcel", "Land payment", "Type", "% of price (input)", "Month", "% of price", "Cashflow period",
        "14100 – Deposits on purchase", "Deposit", "Progress Pmt",
        "15120 – Inventory - Land at Cost", "Settlement (balance of price)", "Settlement",
        "15130 – Inventory - Land Acqusition Costs",
        "Transfer duty (calculated – state of project)", "Transfer duty (manual override – replaces calc)",
        "Stage", "Description", "Qty Basis", "Qty", "Total ($ exc GST)", "Start month", "Span (months)",
        "S-Curve (Y/N)", "Escalate (Y/N)", "GST (Y/N)", "Escalated total ($)", "Cost to date ($)",
        "Remaining ($)", "Notes", "Total land acquisition costs (all parcels)",
        *[f"PARCEL {p}" for p in range(1, N_PARCELS_MAX + 1)],
        *[f"Parcel {p}" for p in range(1, N_PARCELS_MAX + 1)],
    ]
    ss = {t: get_or_add_ss(sst_root, t) for t in ss_keys}

    rmap = {int(r.attrib["r"]): r for r in sd.findall(f"{{{NS_M}}}row")}

    # C. Row 3 Banner (In_GSTBasis_LAND=G3, In_LandMode=J3, In_NParcels=L3)
    r3 = rmap[3]
    upsert_cell(r3, "F3", style_id=582, t="s", v=str(ss["Prices:"]))
    upsert_cell(r3, "G3", style_id=583, t="s", v=str(ss["Inc GST"]))
    upsert_cell(r3, "I3", style_id=582, t="s", v=str(ss["Land:"]))
    upsert_cell(r3, "J3", style_id=st_ids["locked_badge"], t="s", v=str(ss["Simple"]))
    upsert_cell(r3, "K3", style_id=582, t="s", v=str(ss["Parcels:"]))
    upsert_cell(r3, "L3", style_id=st_ids["locked_badge"], v="2")

    # D. Row 4 (Simple Price Input) & Row 5 (Complex Greyed Locked Total)
    r4 = rmap[4]
    upsert_cell(r4, "B4", style_id=455, t="str", f='"Purchase price ($ "&IF(In_GSTBasis_LAND="Inc GST","inc","exc")&" GST)"', v="Purchase price ($ inc GST)")
    upsert_cell(r4, "S4", style_id=116, f='IF(In_LandMode="Complex",SUM(LP_ExGST),IF(AND(In_GSTBasis_LAND="Inc GST",In_GSTTreat=GST_TAX),N(C4)/(1+In_GSTRate),N(C4)))', v="0")
    upsert_cell(r4, "V4", style_id=116, t="str", f='IF(In_LandMode="Simple","Show","Hide")', v="Show")

    r5 = get_or_create_row(sd, rmap, 5)
    r5.set("hidden", "1")
    r5.set("ht", "20")
    r5.set("customHeight", "1")
    upsert_cell(r5, "A5", style_id=360)
    upsert_cell(r5, "B5", style_id=455, t="s", v=str(ss["Total land price ($ inc GST)"]))
    upsert_cell(r5, "C5", style_id=st_ids["locked_grey_curr"], f="SUM(LP_IncGST)", v="0")
    upsert_cell(r5, "E5", style_id=33, t="s", v=str(ss["◄ Calculated total across active parcels below (Complex Land Mode)"]))
    upsert_cell(r5, "S5", style_id=116, f='IF(In_LandMode="Complex",SUM(LP_IncGST),In_Price+C6)', v="0")
    upsert_cell(r5, "V5", style_id=116, t="str", f='IF(In_LandMode="Complex","Show","Hide")', v="Hide")

    # E. Row 6 & Row 7 (shifted from R5 & R6)
    r6 = rmap[6]
    upsert_cell(r6, "C6", style_id=458, f='IF(In_LandMode="Complex",SUM(LP_GST),IF(In_GSTTreat=GST_TAX,In_Price*In_GSTRate,0))', v="0")

    # F. Simple Table (Rows 9..33, shifted from R8..R32)
    for rn in (9, 10, 11, 31, 32, 33):
        upsert_cell(rmap[rn], f"V{rn}", style_id=116, t="str", f='IF(In_LandMode="Simple","Show","Hide")', v="Show")
    for idx in range(2, 21):
        rn = 10 + idx  # 12..30
        upsert_cell(rmap[rn], f"V{rn}", style_id=116, t="str", f=f'IF(AND(In_LandMode="Simple",{idx}<=Sel_LAND),"Show","Hide")', v="Show" if idx <= 2 else "Hide")

    r10 = rmap[10]
    upsert_cell(r10, "G10", style_id=462, t="str", f='"$ amount (input, "&IF(In_GSTBasis_LAND="Inc GST","inc","exc")&" GST)"', v="$ amount (input, inc GST)")
    upsert_cell(r10, "I10", style_id=463, t="str", f='"Amount ($ "&IF(In_GSTBasis_LAND="Inc GST","inc","exc")&" GST)"', v="Amount ($ inc GST)")
    upsert_cell(r10, "S10", style_id=63, f='IF(In_LandMode="Complex",IF(MIN($AH$35:$AH$42)=999,1,MIN($AH$35:$AH$42)),IF(MIN(T12:T31)=999,In_DepM,MIN(T12:T31)))', v="1")
    upsert_cell(rmap[11], "S11", style_id=63, f='IF(In_LandMode="Complex",MAX(1,MAX($AI$35:$AI$42)),MAX(In_DepM,MAX(U12:U31)))', v="1")

    # Lock Simple E31 ("Settlement") so it's no longer an editable dropdown
    upsert_cell(rmap[31], "E31", style_id=st_ids["locked_center_txt"], t="s", v=str(ss["Settlement"]))

    # G. Complex Land Purchase Control Row (Row 34) + 8 Parcel Boxes (Rows 35..122)
    r34 = get_or_create_row(sd, rmap, 34)
    r34.set("hidden", "1")
    r34.set("ht", "20")
    r34.set("customHeight", "1")
    upsert_cell(r34, "A34", style_id=360)
    upsert_cell(r34, "B34", style_id=10, t="s", v=str(ss["Tranches / parcel (1–5)"]))
    upsert_cell(r34, "C34", style_id=st_ids["unlocked_int"], v="2")
    upsert_cell(r34, "D34", style_id=34, t="str", f='"Parcels: "&In_NParcels&" of 8 | Tranches per parcel: "&C34&" of 5 (+ Settlement balance)"', v="Parcels: 2 of 8 | Tranches per parcel: 2 of 5 (+ Settlement balance)")
    upsert_cell(r34, "V34", style_id=116, t="str", f='IF(In_LandMode="Complex","Show","Hide")', v="Hide")

    merges_to_add = []
    dv_parcel_treat = []
    dv_parcel_basis = []
    dv_parcel_trtype = []
    dv_parcel_month = []
    cf_inc_gst = ["G3"]

    for p in range(1, N_PARCELS_MAX + 1):
        b = 35 + (p - 1) * 11  # 35, 46, 57, 68, 79, 90, 101, 112

        # b+0: Parcel Header Row
        rb0 = get_or_create_row(sd, rmap, b)
        rb0.set("hidden", "1")
        rb0.set("ht", "20")
        rb0.set("customHeight", "1")
        upsert_cell(rb0, f"A{b}", style_id=360)
        upsert_cell(rb0, f"B{b}", style_id=461, t="s", v=str(ss[f"PARCEL {p}"]))
        upsert_cell(rb0, f"C{b}", style_id=43, t="s", v=str(ss[f"Parcel {p}"]))
        upsert_cell(rb0, f"D{b}", style_id=43, t="s", v=str(ss["Taxable Supply (Full GST)"]))
        upsert_cell(rb0, f"E{b}", style_id=462, t="s", v=str(ss["Entered:"]))
        upsert_cell(rb0, f"F{b}", style_id=583, t="s", v=str(ss["Inc GST"]))
        upsert_cell(rb0, f"G{b}", style_id=462, t="s", v=str(ss["MS Cost Base:"]))
        upsert_cell(rb0, f"H{b}", style_id=122)
        upsert_cell(rb0, f"I{b}", style_id=462, t="s", v=str(ss["Eff. Sales GST %:"]))
        upsert_cell(rb0, f"J{b}", style_id=462)
        upsert_cell(rb0, f"K{b}", style_id=st_ids["locked_pct"], f=f"IF({p}>In_NParcels,0,IF(D{b}=GST_NONE,0,IF(D{b}=GST_MS,IF(N{b}=0,0,MAX(0,1-IF(N(H{b})>0,N(H{b}),G{b+1})/N{b})),1)*In_GSTRate/(1+In_GSTRate)))", v="0")
        upsert_cell(rb0, f"L{b}", style_id=462, t="s", v=str(ss["Sales Alloc ($):"]))
        upsert_cell(rb0, f"M{b}", style_id=462)
        upsert_cell(rb0, f"N{b}", style_id=124, f=f"IF({p}>In_NParcels,0,SUMIF(Rev_StgParcel,C{b},Revenue!$Q$7:$Q$56)+SUMIF(Rev_SupParcel,C{b},Revenue!$Q$62:$Q$111))", v="0")
        upsert_cell(rb0, f"V{b}", style_id=116, t="str", f=f'IF(AND(In_LandMode="Complex",{p}<=In_NParcels),"Show","Hide")', v="Hide")
        merges_to_add.extend([f"I{b}:J{b}", f"L{b}:M{b}"])
        dv_parcel_treat.append(f"D{b}")
        dv_parcel_basis.append(f"F{b}")
        cf_inc_gst.append(f"F{b}")

        # b+1: Parcel Price Summary Row
        rb1 = get_or_create_row(sd, rmap, b + 1)
        rb1.set("hidden", "1")
        rb1.set("ht", "20")
        rb1.set("customHeight", "1")
        upsert_cell(rb1, f"A{b+1}", style_id=360)
        upsert_cell(rb1, f"B{b+1}", style_id=455, t="str", f=f'"Purchase price ($ "&IF(F{b}="Inc GST","inc","exc")&" GST)"', v="Purchase price ($ inc GST)")
        upsert_cell(rb1, f"C{b+1}", style_id=122)
        upsert_cell(rb1, f"D{b+1}", style_id=10, t="s", v=str(ss["GST on purchase ($):"]))
        upsert_cell(rb1, f"E{b+1}", style_id=116, f=f'IF({p}>In_NParcels,0,IF(D{b}=GST_TAX,IF(F{b}="Inc GST",N(C{b+1})-N(C{b+1})/(1+In_GSTRate),N(C{b+1})*In_GSTRate),0))', v="0")
        upsert_cell(rb1, f"F{b+1}", style_id=10, t="s", v=str(ss["Price (ex GST):"]))
        upsert_cell(rb1, f"G{b+1}", style_id=116, f=f'IF({p}>In_NParcels,0,IF(F{b}="Inc GST",N(C{b+1})-E{b+1},N(C{b+1})))', v="0")
        upsert_cell(rb1, f"H{b+1}", style_id=10, t="s", v=str(ss["Price (inc GST):"]))
        upsert_cell(rb1, f"I{b+1}", style_id=333, f=f"IF({p}>In_NParcels,0,G{b+1}+E{b+1})", v="0")
        upsert_cell(rb1, f"J{b+1}", style_id=315)
        upsert_cell(rb1, f"K{b+1}", style_id=10, t="s", v=str(ss["Indiv. Duty ($):"]))
        upsert_cell(rb1, f"L{b+1}", style_id=10)
        upsert_cell(rb1, f"M{b+1}", style_id=10)
        upsert_cell(rb1, f"N{b+1}", style_id=116, f=f'IF(OR({p}>In_NParcels,I{b+1}<=0),0,IF(AND(In_State="NT",I{b+1}<=525000),0.06571441*(I{b+1}/1000)^2+15*(I{b+1}/1000),INDEX(Duty_Base,Y{b+1},In_StateIdx)+INDEX(Duty_Rate,Y{b+1},In_StateIdx)*(I{b+1}-INDEX(Duty_Over,Y{b+1},In_StateIdx))))', v="0")
        upsert_cell(rb1, f"Y{b+1}", f=f"IFERROR(MATCH(I{b+1},INDEX(Duty_Lower,0,In_StateIdx),1),1)", v="1")
        upsert_cell(rb1, f"V{b+1}", style_id=116, t="str", f=f'IF(AND(In_LandMode="Complex",{p}<=In_NParcels),"Show","Hide")', v="Hide")
        merges_to_add.extend([f"I{b+1}:J{b+1}", f"K{b+1}:M{b+1}"])

        # b+2: Tranche Headers
        rb2 = get_or_create_row(sd, rmap, b + 2)
        rb2.set("hidden", "1")
        rb2.set("ht", "22")
        rb2.set("customHeight", "1")
        upsert_cell(rb2, f"A{b+2}", style_id=360)
        upsert_cell(rb2, f"B{b+2}", style_id=461, t="s", v=str(ss["GL code"]))
        upsert_cell(rb2, f"C{b+2}", style_id=462, t="s", v=str(ss["Parcel"]))
        upsert_cell(rb2, f"D{b+2}", style_id=462, t="s", v=str(ss["Land payment"]))
        upsert_cell(rb2, f"E{b+2}", style_id=462, t="s", v=str(ss["Type"]))
        upsert_cell(rb2, f"F{b+2}", style_id=462, t="s", v=str(ss["% of price (input)"]))
        upsert_cell(rb2, f"G{b+2}", style_id=462, t="str", f=f'"$ amount (input, "&IF(F{b}="Inc GST","inc","exc")&" GST)"', v="$ amount (input, inc GST)")
        upsert_cell(rb2, f"H{b+2}", style_id=462, t="s", v=str(ss["Month"]))
        upsert_cell(rb2, f"I{b+2}", style_id=463, t="str", f=f'"Amount ($ "&IF(F{b}="Inc GST","inc","exc")&" GST)"', v="Amount ($ inc GST)")
        upsert_cell(rb2, f"J{b+2}", style_id=464)
        upsert_cell(rb2, f"K{b+2}", style_id=462, t="s", v=str(ss["% of price"]))
        upsert_cell(rb2, f"L{b+2}", style_id=462)
        upsert_cell(rb2, f"M{b+2}", style_id=462)
        upsert_cell(rb2, f"N{b+2}", style_id=465, t="s", v=str(ss["Cashflow period"]))
        upsert_cell(rb2, f"V{b+2}", style_id=116, t="str", f=f'IF(AND(In_LandMode="Complex",{p}<=In_NParcels),"Show","Hide")', v="Hide")
        merges_to_add.append(f"I{b+2}:J{b+2}")

        # b+3..b+7: 5 Payment Tranches
        for t_idx in range(1, N_TRANCHES_MAX + 1):
            rn = b + 2 + t_idx
            rr = get_or_create_row(sd, rmap, rn)
            rr.set("hidden", "1")
            upsert_cell(rr, f"A{rn}", style_id=360)
            if t_idx == 1:
                upsert_cell(rr, f"B{rn}", style_id=466, t="s", v=str(ss["14100 – Deposits on purchase"]))
                upsert_cell(rr, f"D{rn}", style_id=43, t="s", v=str(ss["Deposit"]))
                upsert_cell(rr, f"E{rn}", style_id=48, t="s", v=str(ss["Deposit"]))
                upsert_cell(rr, f"F{rn}", style_id=39, v="0.1")
                upsert_cell(rr, f"H{rn}", style_id=41, v="1")
            else:
                upsert_cell(rr, f"B{rn}", style_id=466)
                upsert_cell(rr, f"D{rn}", style_id=43)
                upsert_cell(rr, f"E{rn}", style_id=48, t="s", v=str(ss["Progress Pmt"]))
                upsert_cell(rr, f"F{rn}", style_id=39)
                upsert_cell(rr, f"H{rn}", style_id=41)
            upsert_cell(rr, f"C{rn}", style_id=106, t="str", f=f"C{b}", v=f"Parcel {p}")
            upsert_cell(rr, f"G{rn}", style_id=122)
            upsert_cell(rr, f"I{rn}", style_id=333, f=f"IF(OR({p}>In_NParcels,{t_idx}>Sel_LAND_C),0,IF(N(G{rn})>0,G{rn},N(F{rn})*N(C{b+1})))", v="0")
            upsert_cell(rr, f"J{rn}", style_id=315)
            upsert_cell(rr, f"K{rn}", style_id=19, f=f"IF(N(C{b+1})>0,I{rn}/C{b+1},0)", v="0")
            upsert_cell(rr, f"L{rn}", style_id=375)
            upsert_cell(rr, f"M{rn}", style_id=375)
            upsert_cell(rr, f"N{rn}", style_id=467, t="str", f=f'IF(N(H{rn})=0,"",TEXT(EDATE(In_Start,H{rn}-1),"mmm-yy"))', v="")
            upsert_cell(rr, f"V{rn}", style_id=116, t="str", f=f'IF(AND(In_LandMode="Complex",{p}<=In_NParcels,{t_idx}<=Sel_LAND_C),"Show","Hide")', v="Hide")
            upsert_cell(rr, f"W{rn}", style_id=281, f=f"IF(N(C{b+1})>0,I{rn}*G{b+1}/C{b+1},0)", v="0")
            upsert_cell(rr, f"X{rn}", style_id=281, f=f"IF(N(C{b+1})>0,I{rn}*E{b+1}/C{b+1},0)", v="0")
            merges_to_add.append(f"I{rn}:J{rn}")
            dv_parcel_trtype.append(f"E{rn}")
            dv_parcel_month.append(f"H{rn}")

        # b+8: Settlement (balance of price) — locked Type="Settlement"
        rs = b + 8
        rrs = get_or_create_row(sd, rmap, rs)
        rrs.set("hidden", "1")
        upsert_cell(rrs, f"A{rs}", style_id=360)
        upsert_cell(rrs, f"B{rs}", style_id=466, t="s", v=str(ss["15120 – Inventory - Land at Cost"]))
        upsert_cell(rrs, f"C{rs}", style_id=106, t="str", f=f"C{b}", v=f"Parcel {p}")
        upsert_cell(rrs, f"D{rs}", style_id=50, t="s", v=str(ss["Settlement (balance of price)"]))
        upsert_cell(rrs, f"E{rs}", style_id=st_ids["locked_center_txt"], t="s", v=str(ss["Settlement"]))
        upsert_cell(rrs, f"F{rs}", style_id=19, f=f"1-SUM(K{b+3}:K{b+7})", v="1")
        upsert_cell(rrs, f"G{rs}", style_id=116, f=f"N(C{b+1})-SUM(I{b+3}:I{b+7})", v="0")
        upsert_cell(rrs, f"H{rs}", style_id=41, v="3")
        upsert_cell(rrs, f"I{rs}", style_id=333, f=f"IF({p}>In_NParcels,0,G{rs})", v="0")
        upsert_cell(rrs, f"J{rs}", style_id=315)
        upsert_cell(rrs, f"K{rs}", style_id=19, f=f"F{rs}", v="1")
        upsert_cell(rrs, f"L{rs}", style_id=375)
        upsert_cell(rrs, f"M{rs}", style_id=375)
        upsert_cell(rrs, f"N{rs}", style_id=467, t="str", f=f'IF(N(H{rs})=0,"",TEXT(EDATE(In_Start,H{rs}-1),"mmm-yy"))', v="")
        upsert_cell(rrs, f"V{rs}", style_id=116, t="str", f=f'IF(AND(In_LandMode="Complex",{p}<=In_NParcels),"Show","Hide")', v="Hide")
        upsert_cell(rrs, f"W{rs}", style_id=281, f=f"IF(N(C{b+1})>0,I{rs}*G{b+1}/C{b+1},0)", v="0")
        upsert_cell(rrs, f"X{rs}", style_id=281, f=f"IF(N(C{b+1})>0,I{rs}*E{b+1}/C{b+1},0)", v="0")
        merges_to_add.append(f"I{rs}:J{rs}")
        dv_parcel_month.append(f"H{rs}")

        # b+9: Parcel Subtotal Row
        rt = b + 9
        rrt = get_or_create_row(sd, rmap, rt)
        rrt.set("hidden", "1")
        upsert_cell(rrt, f"A{rt}", style_id=360)
        upsert_cell(rrt, f"B{rt}", style_id=468)
        upsert_cell(rrt, f"C{rt}", style_id=469)
        upsert_cell(rrt, f"D{rt}", style_id=470, t="str", f=f'"Total "&C{b}&" land payments"', v=f"Total Parcel {p} land payments")
        for col_s in ("E", "F", "G", "H"):
            upsert_cell(rrt, f"{col_s}{rt}", style_id=469)
        upsert_cell(rrt, f"I{rt}", style_id=471, f=f"SUM(I{b+3}:I{rs})", v="0")
        upsert_cell(rrt, f"J{rt}", style_id=472)
        upsert_cell(rrt, f"K{rt}", style_id=473, f=f"SUM(K{b+3}:K{rs})", v="0")
        upsert_cell(rrt, f"L{rt}", style_id=473)
        upsert_cell(rrt, f"M{rt}", style_id=473)
        upsert_cell(rrt, f"N{rt}", style_id=474)
        upsert_cell(rrt, f"V{rt}", style_id=116, t="str", f=f'IF(AND(In_LandMode="Complex",{p}<=In_NParcels),"Show","Hide")', v="Hide")
        upsert_cell(rrt, f"W{rt}", style_id=281, f=f"SUM(W{b+3}:W{rs})", v="0")
        upsert_cell(rrt, f"X{rt}", style_id=281, f=f"SUM(X{b+3}:X{rs})", v="0")
        merges_to_add.append(f"I{rt}:J{rt}")

        # b+10: Spacer Row
        rsp = b + 10
        rrsp = get_or_create_row(sd, rmap, rsp)
        rrsp.set("hidden", "1")
        upsert_cell(rrsp, f"A{rsp}", style_id=360)
        upsert_cell(rrsp, f"V{rsp}", style_id=116, t="str", f=f'IF(AND(In_LandMode="Complex",{p}<=In_NParcels),"Show","Hide")', v="Hide")

        # Hidden Contiguous Summary Table at Z35:AJ42
        sr = 34 + p
        rs_el = rmap[sr]
        upsert_cell(rs_el, f"Z{sr}", t="str", f=f"C{b}", v=f"Parcel {p}")
        upsert_cell(rs_el, f"AA{sr}", f=f"G{b+1}", v="0")
        upsert_cell(rs_el, f"AB{sr}", f=f"I{b+1}", v="0")
        upsert_cell(rs_el, f"AC{sr}", f=f"E{b+1}", v="0")
        upsert_cell(rs_el, f"AD{sr}", f=f"N{b+1}", v="0")
        upsert_cell(rs_el, f"AE{sr}", f=f"K{b}", v="0")
        upsert_cell(rs_el, f"AF{sr}", f=f"H{rs}", v="3")
        upsert_cell(rs_el, f"AG{sr}", t="str", f=f"D{b}", v="Taxable Supply (Full GST)")
        upsert_cell(rs_el, f"AH{sr}", f=f"IF(AND({p}<=In_NParcels,G{b+1}>0,N(H{rs})>0),H{rs},999)", v="999")
        upsert_cell(rs_el, f"AI{sr}", f=f"IF(AND({p}<=In_NParcels,G{b+1}>0),N(H{rs}),0)", v="0")
        upsert_cell(rs_el, f"AJ{sr}", f=f"F{rs}", v="1")

    # Row 123: Spacer before Section 2
    r123 = get_or_create_row(sd, rmap, 123)
    upsert_cell(r123, "A123", style_id=360)
    upsert_cell(r123, "V123", style_id=116, t="str", v="Show")

    # H. Section 2: 2. LAND ACQUISITION COSTS (Row 125 Banner + Simple 126..148 + Complex 149..246)
    r125 = rmap[125]  # shifted from 34
    upsert_cell(r125, "B125", style_id=152, t="str", f='IF(In_LandMode="Complex","2. LAND ACQUISITION COSTS  (Per Parcel)","2. LAND ACQUISITION COSTS  (Global only)")', v="2. LAND ACQUISITION COSTS  (Global only)")
    upsert_cell(r125, "I125", style_id=582, t="s", v=str(ss["Agg. Duty:"]))
    upsert_cell(r125, "J125", style_id=583, t="s", v=str(ss["N"]))
    upsert_cell(r125, "V125", style_id=45, t="s", v=str(ss["Show"]) if "Show" in ss else str(get_or_add_ss(sst_root, "Show")))

    # Hide Simple Section 2 (126..148) when In_LandMode="Complex"
    for rn in (126, 127, 148):
        upsert_cell(rmap[rn], f"V{rn}", style_id=116, t="str", f='IF(In_LandMode="Simple","Show","Hide")', v="Show")
    for rn in range(128, 148):
        upsert_cell(rmap[rn], f"V{rn}", style_id=116, t="str", f=f'IF(OR(In_LandMode="Complex",T{rn}<0),"Hide","Show")', v="Show" if rn <= 132 else "Hide")

    # Complex Section 2 Control Row (Row 149)
    r149 = get_or_create_row(sd, rmap, 149)
    r149.set("hidden", "1")
    r149.set("ht", "20")
    r149.set("customHeight", "1")
    upsert_cell(r149, "A149", style_id=360)
    upsert_cell(r149, "B149", style_id=10, t="s", v=str(ss["Rows / parcel (2–8)"]))
    upsert_cell(r149, "C149", style_id=st_ids["unlocked_int"], v="4")
    upsert_cell(r149, "F149", style_id=34, t="str", f='"Rows per parcel: "&C149&" of 8 (first two = transfer duty)"', v="Rows per parcel: 4 of 8 (first two = transfer duty)")
    upsert_cell(r149, "V149", style_id=116, t="str", f='IF(In_LandMode="Complex","Show","Hide")', v="Hide")

    dv_acq_basis = []
    dv_acq_yn = []
    dv_acq_gl = []
    dv_acq_month = []
    sub_h_refs = []
    sub_o_refs = []

    for p in range(1, N_PARCELS_MAX + 1):
        b = 35 + (p - 1) * 11
        rs = b + 8
        a = 150 + (p - 1) * 12  # 150, 162, ..., 234

        # a+0: Sub-banner
        ra0 = get_or_create_row(sd, rmap, a)
        ra0.set("hidden", "1")
        ra0.set("ht", "20")
        ra0.set("customHeight", "1")
        upsert_cell(ra0, f"A{a}", style_id=360)
        upsert_cell(ra0, f"B{a}", style_id=455, t="str", f=f'=C{b}&" — Land Acquisition Costs"'.lstrip("="), v=f"Parcel {p} — Land Acquisition Costs")
        for col_i in range(3, 19):
            upsert_cell(ra0, f"{idx_to_col(col_i)}{a}", style_id=455)
        upsert_cell(ra0, f"V{a}", style_id=116, t="str", f=f'IF(AND(In_LandMode="Complex",{p}<=In_NParcels),"Show","Hide")', v="Hide")

        # a+1: Column Headers
        ra1 = get_or_create_row(sd, rmap, a + 1)
        ra1.set("hidden", "1")
        ra1.set("ht", "24")
        ra1.set("customHeight", "1")
        upsert_cell(ra1, f"A{a+1}", style_id=360)
        acq_hdrs = [
            ("B", 461, "GL code"), ("C", 462, "Stage"), ("D", 462, "Description"),
            ("E", 462, "Qty Basis"), ("F", 462, "Qty"),
            ("H", 462, "Total ($ exc GST)"), ("I", 462, "Start month"), ("J", 462, "Span (months)"),
            ("K", 462, "S-Curve (Y/N)"), ("L", 462, "Escalate (Y/N)"), ("M", 462, "GST (Y/N)"),
            ("N", 462, "Cashflow period"), ("O", 462, "Escalated total ($)"),
            ("P", 462, "Cost to date ($)"), ("Q", 462, "Remaining ($)"), ("R", 465, "Notes"),
        ]
        for col_c, sid, lbl in acq_hdrs:
            upsert_cell(ra1, f"{col_c}{a+1}", style_id=sid, t="s", v=str(ss[lbl]))
        upsert_cell(ra1, f"G{a+1}", style_id=462, t="str", f='"Amount ($ "&IF(In_GSTBasis_ACQ="Inc GST","inc","exc")&" GST)"', v="Amount ($ exc GST)")
        upsert_cell(ra1, f"V{a+1}", style_id=116, t="str", f=f'IF(AND(In_LandMode="Complex",{p}<=In_NParcels),"Show","Hide")', v="Hide")

        # a+2: Transfer duty (calculated)
        rd1 = a + 2
        rrd1 = get_or_create_row(sd, rmap, rd1)
        rrd1.set("hidden", "1")
        upsert_cell(rrd1, f"A{rd1}", style_id=360)
        upsert_cell(rrd1, f"B{rd1}", style_id=466, t="s", v=str(ss["15130 – Inventory - Land Acqusition Costs"]))
        upsert_cell(rrd1, f"C{rd1}", style_id=106, t="str", f=f'IF(T{rd1}<0,"",C{b})', v=f"Parcel {p}")
        upsert_cell(rrd1, f"D{rd1}", style_id=89, t="s", v=str(ss["Transfer duty (calculated – state of project)"]))
        upsert_cell(rrd1, f"E{rd1}", style_id=89)
        upsert_cell(rrd1, f"F{rd1}", style_id=123)
        upsert_cell(rrd1, f"G{rd1}", style_id=123, f=f'IF({p}>In_NParcels,0,IF(N(G{rd1+1})>0,0,IF(In_DutyAgg="Y",IF(SUM(LP_IncGST)=0,0,Funding!$E$6*INDEX(LP_IncGST,{p})/SUM(LP_IncGST)),INDEX(LP_Duty,{p}))))', v="0")
        upsert_cell(rrd1, f"H{rd1}", style_id=116, f=f"IF({p}>In_NParcels,0,N(G{rd1}))", v="0")
        upsert_cell(rrd1, f"I{rd1}", style_id=41, f=f"IF(N(H{rs})>0,H{rs},In_LastSettle)", v="3")
        upsert_cell(rrd1, f"J{rd1}", style_id=112, v="1")
        upsert_cell(rrd1, f"K{rd1}", style_id=113, t="s", v=str(ss["N"]))
        upsert_cell(rrd1, f"L{rd1}", style_id=113, t="s", v=str(ss["N"]))
        upsert_cell(rrd1, f"M{rd1}", style_id=113, t="s", v=str(ss["N"]))
        upsert_cell(rrd1, f"N{rd1}", style_id=106, t="str", f=f'IF(OR(T{rd1}<0,H{rd1}=0),"",TEXT(EDATE(In_Start,MAX(1,N(I{rd1}))-1),"mmm-yy"))', v="")
        upsert_cell(rrd1, f"O{rd1}", style_id=124, f=f"H{rd1}", v="0")
        upsert_cell(rrd1, f"P{rd1}", style_id=116, t="str", f='""', v="")
        upsert_cell(rrd1, f"Q{rd1}", style_id=116, t="str", f='""', v="")
        upsert_cell(rrd1, f"R{rd1}", style_id=475)
        upsert_cell(rrd1, f"S{rd1}", style_id=116, t="str", f=f'IF(B{rd1}="","",IFERROR(LEFT(B{rd1},FIND(" – ",B{rd1})-1),B{rd1}&""))', v="15130")
        upsert_cell(rrd1, f"T{rd1}", style_id=63, f=f'IF(AND(In_LandMode="Complex",{p}<=In_NParcels),0,-1)', v="-1")
        upsert_cell(rrd1, f"U{rd1}", style_id=63, t="s", v=str(ss["N"]))  # marker handled below -> "Duty"
        upsert_cell(rrd1, f"U{rd1}", style_id=63, t="str", f='"Duty"', v="Duty")
        upsert_cell(rrd1, f"V{rd1}", style_id=116, t="str", f=f'IF(T{rd1}<0,"Hide","Show")', v="Hide")
        upsert_cell(rrd1, f"W{rd1}", style_id=281, f=f'IF(V{rd1}="Show",N(O{rd1}),0)', v="0")
        upsert_cell(rrd1, f"Y{rd1}", style_id=63, f=f"MAX(1,N(I{rd1}))", v="3")
        dv_acq_month.append(f"I{rd1}")

        # a+3: Transfer duty (manual override)
        rd2 = a + 3
        rrd2 = get_or_create_row(sd, rmap, rd2)
        rrd2.set("hidden", "1")
        upsert_cell(rrd2, f"A{rd2}", style_id=360)
        upsert_cell(rrd2, f"B{rd2}", style_id=466, t="s", v=str(ss["15130 – Inventory - Land Acqusition Costs"]))
        upsert_cell(rrd2, f"C{rd2}", style_id=106, t="str", f=f'IF(T{rd2}<0,"",C{b})', v=f"Parcel {p}")
        upsert_cell(rrd2, f"D{rd2}", style_id=89, t="s", v=str(ss["Transfer duty (manual override – replaces calc)"]))
        upsert_cell(rrd2, f"E{rd2}", style_id=89)
        upsert_cell(rrd2, f"F{rd2}", style_id=123)
        upsert_cell(rrd2, f"G{rd2}", style_id=122)
        upsert_cell(rrd2, f"H{rd2}", style_id=116, f=f"IF({p}>In_NParcels,0,N(G{rd2}))", v="0")
        upsert_cell(rrd2, f"I{rd2}", style_id=112, f=f"I{rd1}", v="3")
        upsert_cell(rrd2, f"J{rd2}", style_id=112, v="1")
        upsert_cell(rrd2, f"K{rd2}", style_id=113, t="s", v=str(ss["N"]))
        upsert_cell(rrd2, f"L{rd2}", style_id=113, t="s", v=str(ss["N"]))
        upsert_cell(rrd2, f"M{rd2}", style_id=113, t="s", v=str(ss["N"]))
        upsert_cell(rrd2, f"N{rd2}", style_id=106, t="str", f=f'IF(OR(T{rd2}<0,H{rd2}=0),"",TEXT(EDATE(In_Start,MAX(1,N(I{rd2}))-1),"mmm-yy"))', v="")
        upsert_cell(rrd2, f"O{rd2}", style_id=124, f=f"H{rd2}", v="0")
        upsert_cell(rrd2, f"P{rd2}", style_id=116, t="str", f='""', v="")
        upsert_cell(rrd2, f"Q{rd2}", style_id=116, t="str", f='""', v="")
        upsert_cell(rrd2, f"R{rd2}", style_id=475)
        upsert_cell(rrd2, f"S{rd2}", style_id=116, t="str", f=f'IF(B{rd2}="","",IFERROR(LEFT(B{rd2},FIND(" – ",B{rd2})-1),B{rd2}&""))', v="15130")
        upsert_cell(rrd2, f"T{rd2}", style_id=63, f=f'IF(AND(In_LandMode="Complex",{p}<=In_NParcels),0,-1)', v="-1")
        upsert_cell(rrd2, f"U{rd2}", style_id=63, t="str", f='"Duty"', v="Duty")
        upsert_cell(rrd2, f"V{rd2}", style_id=116, t="str", f=f'IF(T{rd2}<0,"Hide","Show")', v="Hide")
        upsert_cell(rrd2, f"W{rd2}", style_id=281, f=f'IF(V{rd2}="Show",N(O{rd2}),0)', v="0")

        # a+4..a+9: 6 editable acquisition rows (k = 3..8)
        for k in range(3, N_ACQ_MAX + 1):
            rk = a + 1 + k
            rrk = get_or_create_row(sd, rmap, rk)
            rrk.set("hidden", "1")
            calc_row = 1877 + (p - 1) * 6 + (k - 3)
            upsert_cell(rrk, f"A{rk}", style_id=360)
            upsert_cell(rrk, f"B{rk}", style_id=466)
            upsert_cell(rrk, f"C{rk}", style_id=106, t="str", f=f'IF(T{rk}<0,"",C{b})', v=f"Parcel {p}")
            upsert_cell(rrk, f"D{rk}", style_id=43)
            upsert_cell(rrk, f"E{rk}", style_id=48)
            upsert_cell(rrk, f"F{rk}", style_id=43)
            upsert_cell(rrk, f"G{rk}", style_id=122)
            upsert_cell(rrk, f"H{rk}", style_id=116, f=f'IF(T{rk}<0,0,IF(E{rk}="Per Lot",IF(T{rk}>0,INDEX(Rev_StgLots,T{rk}),Rev_TotLots),IF(F{rk}="",1,F{rk}))*N(G{rk})/IF(AND(In_GSTBasis_ACQ="Inc GST",OR(M{rk}=TRUE,M{rk}="Y")),1+In_GSTRate,1))', v="0")
            upsert_cell(rrk, f"I{rk}", style_id=41)
            upsert_cell(rrk, f"J{rk}", style_id=41)
            upsert_cell(rrk, f"K{rk}", style_id=48, t="s", v=str(ss["N"]))
            upsert_cell(rrk, f"L{rk}", style_id=48, t="s", v=str(ss["Y"]))
            upsert_cell(rrk, f"M{rk}", style_id=48, t="s", v=str(ss["Y"]))
            upsert_cell(rrk, f"N{rk}", style_id=106, t="str", f=f'IF(OR(T{rk}<0,H{rk}=0),"",TEXT(EDATE(In_Start,IF(I{rk}="",MAX(1,N(H{rs})),MAX(1,N(I{rk})))-1),"mmm-yy")&IF(MAX(1,N(J{rk}))>1," – "&TEXT(EDATE(In_Start,IF(I{rk}="",MAX(1,N(H{rs})),MAX(1,N(I{rk})))+MAX(1,N(J{rk}))-2),"mmm-yy"),""))', v="")
            upsert_cell(rrk, f"O{rk}", style_id=124, f=f"Calc!I{calc_row}", v="0")
            upsert_cell(rrk, f"P{rk}", style_id=116, t="str", f='""', v="")
            upsert_cell(rrk, f"Q{rk}", style_id=116, t="str", f='""', v="")
            upsert_cell(rrk, f"R{rk}", style_id=475)
            upsert_cell(rrk, f"S{rk}", style_id=116, t="str", f=f'IF(B{rk}="","",IFERROR(LEFT(B{rk},FIND(" – ",B{rk})-1),B{rk}&""))', v="")
            upsert_cell(rrk, f"T{rk}", style_id=63, f=f'IF(AND(In_LandMode="Complex",{p}<=In_NParcels,{k}<=Sel_ACQ_C),0,-1)', v="-1")
            upsert_cell(rrk, f"U{rk}", style_id=63, v="0")
            upsert_cell(rrk, f"V{rk}", style_id=116, t="str", f=f'IF(T{rk}<0,"Hide","Show")', v="Hide")
            upsert_cell(rrk, f"W{rk}", style_id=281, f=f'IF(V{rk}="Show",N(O{rk}),0)', v="0")
            dv_acq_gl.append(f"B{rk}")
            dv_acq_basis.append(f"E{rk}")
            dv_acq_yn.append(f"K{rk}:M{rk}")
            dv_acq_month.append(f"I{rk}:J{rk}")

        # a+10: Parcel Acquisition Subtotal Row
        rat = a + 10
        rrat = get_or_create_row(sd, rmap, rat)
        rrat.set("hidden", "1")
        upsert_cell(rrat, f"A{rat}", style_id=360)
        upsert_cell(rrat, f"B{rat}", style_id=468, t="str", v=str(ss["Total land acquisition costs (all parcels)"]))
        upsert_cell(rrat, f"B{rat}", style_id=468, t="str", f=f'"Total "&C{b}&" acquisition costs"', v=f"Total Parcel {p} acquisition costs")
        for col_s in ("C", "D", "E", "F", "G"):
            upsert_cell(rrat, f"{col_s}{rat}", style_id=469)
        upsert_cell(rrat, f"H{rat}", style_id=477, f=f'SUMIF(V{a+2}:V{a+9},"Show",H{a+2}:H{a+9})', v="0")
        for col_s in ("I", "J", "K", "L", "M", "N"):
            upsert_cell(rrat, f"{col_s}{rat}", style_id=469)
        upsert_cell(rrat, f"O{rat}", style_id=477, f=f'SUMIF(V{a+2}:V{a+9},"Show",O{a+2}:O{a+9})', v="0")
        upsert_cell(rrat, f"P{rat}", style_id=477, v="0")
        upsert_cell(rrat, f"Q{rat}", style_id=477, v="0")
        upsert_cell(rrat, f"R{rat}", style_id=478)
        upsert_cell(rrat, f"V{rat}", style_id=116, t="str", f=f'IF(AND(In_LandMode="Complex",{p}<=In_NParcels),"Show","Hide")', v="Hide")
        sub_h_refs.append(f"H{rat}")
        sub_o_refs.append(f"O{rat}")

        # a+11: Spacer
        rasp = a + 11
        rrasp = get_or_create_row(sd, rmap, rasp)
        rrasp.set("hidden", "1")
        upsert_cell(rrasp, f"A{rasp}", style_id=360)
        upsert_cell(rrasp, f"V{rasp}", style_id=116, t="str", f=f'IF(AND(In_LandMode="Complex",{p}<=In_NParcels),"Show","Hide")', v="Hide")

    # Row 246: Grand Total Complex Acquisition Costs
    r246 = get_or_create_row(sd, rmap, 246)
    r246.set("hidden", "1")
    upsert_cell(r246, "A246", style_id=360)
    upsert_cell(r246, "B246", style_id=468, t="s", v=str(ss["Total land acquisition costs (all parcels)"]))
    for col_s in ("C", "D", "E", "F", "G"):
        upsert_cell(r246, f"{col_s}246", style_id=469)
    upsert_cell(r246, "H246", style_id=477, f=f"SUM({','.join(sub_h_refs)})", v="0")
    for col_s in ("I", "J", "K", "L", "M", "N"):
        upsert_cell(r246, f"{col_s}246", style_id=469)
    upsert_cell(r246, "O246", style_id=477, f=f"SUM({','.join(sub_o_refs)})", v="0")
    upsert_cell(r246, "P246", style_id=477, v="0")
    upsert_cell(r246, "Q246", style_id=477, v="0")
    upsert_cell(r246, "R246", style_id=478)
    upsert_cell(r246, "V246", style_id=116, t="str", f='IF(In_LandMode="Complex","Show","Hide")', v="Hide")

    # I. Sort sheetData rows strictly in ascending numerical order
    rows_sorted = sorted(sd.findall(f"{{{NS_M}}}row"), key=lambda x: int(x.attrib["r"]))
    for row in rows_sorted:
        sd.remove(row)
    for row in rows_sorted:
        sd.append(row)

    # J. Merge cells
    if mc_el is None:
        mc_el = etree.SubElement(sh_c, f"{{{NS_M}}}mergeCells")
    for mref in merges_to_add:
        etree.SubElement(mc_el, f"{{{NS_M}}}mergeCell", ref=mref)
    mc_el.set("count", str(len(mc_el)))

    # K. Data Validations:
    # - Remove "Settlement" from Simple E11:E30 ("Deposit,Progress Pmt") and remove E31 from that DV
    # - Add DVs for G3, Complex C34/C149, J125, and per-parcel inputs
    if dvs_el is None:
        dvs_el = etree.SubElement(sh_c, f"{{{NS_M}}}dataValidations")
    for dv in list(dvs_el):
        f1 = dv.find(f"{{{NS_M}}}formula1")
        ftxt = f1.text if f1 is not None else ""
        sq = dv.attrib.get("sqref", "")
        if ftxt == '"Deposit,Progress Pmt,Settlement"':
            f1.text = '"Deposit,Progress Pmt"'
            dv.set("sqref", " ".join([f"E11:E30", *dv_parcel_trtype]))
        elif ftxt == '"Ex GST,Inc GST"':
            dv.set("sqref", " ".join(["G3", sq, *dv_parcel_basis]))
        elif ftxt == "L_GSTT":
            dv.set("sqref", " ".join([sq, *dv_parcel_treat]))
        elif ftxt == "L_YN":
            dv.set("sqref", " ".join([sq, "J125", *dv_acq_yn]))
        elif ftxt == "L_GL":
            dv.set("sqref", " ".join([sq, *dv_acq_gl]))
        elif ftxt == '"Fixed,Per Lot"':
            dv.set("sqref", " ".join([sq, *dv_acq_basis]))
        elif ftxt == "1" and ("H11:H31" in sq or "H10:H30" in sq):
            dv.set("sqref", " ".join([sq, *dv_parcel_month, *dv_acq_month]))

    # Add explicit DVs if L_GSTT wasn't on Costs yet, plus C34 (1..5), C149 (2..8)
    if not any((dv.find(f"{{{NS_M}}}formula1") is not None and dv.find(f"{{{NS_M}}}formula1").text == "L_GSTT") for dv in dvs_el):
        dv_gt = etree.SubElement(dvs_el, f"{{{NS_M}}}dataValidation", type="list", allowBlank="0", showInputMessage="1", showErrorMessage="1", sqref=" ".join(dv_parcel_treat))
        etree.SubElement(dv_gt, f"{{{NS_M}}}formula1").text = "L_GSTT"
    dv_c34 = etree.SubElement(dvs_el, f"{{{NS_M}}}dataValidation", type="whole", operator="between", allowBlank="0", sqref="C34")
    etree.SubElement(dv_c34, f"{{{NS_M}}}formula1").text = "1"
    etree.SubElement(dv_c34, f"{{{NS_M}}}formula2").text = "5"
    dv_c149 = etree.SubElement(dvs_el, f"{{{NS_M}}}dataValidation", type="whole", operator="between", allowBlank="0", sqref="C149")
    etree.SubElement(dv_c149, f"{{{NS_M}}}formula1").text = "2"
    etree.SubElement(dv_c149, f"{{{NS_M}}}formula2").text = "8"
    dvs_el.set("count", str(len(dvs_el)))

    # L. Conditional Formatting: extend "Inc GST" amber CF & add "Complex"/"Y" amber CF
    for cf in sh_c.findall(f"{{{NS_M}}}conditionalFormatting"):
        if "G125" in cf.attrib.get("sqref", ""):
            cf.set("sqref", " ".join([cf.attrib["sqref"], *cf_inc_gst]))
            dxf_id = cf.find(f"{{{NS_M}}}cfRule").attrib["dxfId"]
            cf_j3 = etree.SubElement(sh_c, f"{{{NS_M}}}conditionalFormatting", sqref="J3")
            r_j3 = etree.SubElement(cf_j3, f"{{{NS_M}}}cfRule", type="cellIs", dxfId=dxf_id, priority="1", operator="equal")
            etree.SubElement(r_j3, f"{{{NS_M}}}formula").text = '"Complex"'
            cf_j125 = etree.SubElement(sh_c, f"{{{NS_M}}}conditionalFormatting", sqref="J125")
            r_j125 = etree.SubElement(cf_j125, f"{{{NS_M}}}cfRule", type="cellIs", dxfId=dxf_id, priority="1", operator="equal")
            etree.SubElement(r_j125, f"{{{NS_M}}}formula").text = '"Y"'
            break

    dim = sh_c.find(f"{{{NS_M}}}dimension")
    if dim is not None:
        dim.set("ref", "A1:AJ1575")

    sort_worksheet_children(sh_c)


# ==============================================================================
# 4. PATCH REVENUE (PARENT PARCEL IN COL T, NOTES MOVED TO COL U, BORDER FIX)
# ==============================================================================
def patch_revenue(sh_r: etree._Element, sst_root: etree._Element) -> None:
    ss = {t: get_or_add_ss(sst_root, t) for t in ["Parent Parcel", "Parcel 1"]}
    cols = sh_r.find(f"{{{NS_M}}}cols")
    new_cols = []
    for col in list(cols):
        mn, mx = int(col.attrib["min"]), int(col.attrib["max"])
        if mn == 20 and mx == 20:
            # Col T (20): Parent Parcel (hidden by default in Simple Mode)
            new_cols.append(etree.Element(f"{{{NS_M}}}col", min="20", max="20", width="18", hidden="1", customWidth="1"))
            # Col U (21): Notes (visible, outlineLevel=1, width=44)
            new_cols.append(etree.Element(f"{{{NS_M}}}col", min="21", max="21", width="44", customWidth="1", outlineLevel="1"))
        elif mn == 21 and mx == 33:
            # Col V (22): spacer/hidden, Col W (23): hidden SalesGSTRate, X..AG (24..33) hidden
            new_cols.append(etree.Element(f"{{{NS_M}}}col", min="22", max="33", width="13", hidden="1", customWidth="1"))
        else:
            new_cols.append(col)
    for col in list(cols):
        cols.remove(col)
    for col in new_cols:
        cols.append(col)

    sd = sh_r.find(f"{{{NS_M}}}sheetData")
    rmap = {int(r.attrib["r"]): r for r in sd.findall(f"{{{NS_M}}}row")}

    def get_cell_val_text(row_el, ref):
        for c in row_el.findall(f"{{{NS_M}}}c"):
            if c.attrib.get("r") == ref:
                v = c.find(f"{{{NS_M}}}v")
                return c.attrib.get("t"), (v.text if v is not None else None)
        return None, None

    # Move existing Notes (Col T -> Col U) and place Parent Parcel cleanly inside border in Col T
    for rn in (1, 3, 4, 5, 60):
        if rn in rmap:
            st_u = 32 if rn == 1 else 360
            upsert_cell(rmap[rn], f"T{rn}", style_id=st_u)
            upsert_cell(rmap[rn], f"U{rn}", style_id=st_u)

    for hdr_r in (6, 61):
        rr = rmap[hdr_r]
        upsert_cell(rr, f"T{hdr_r}", style_id=462, t="s", v=str(ss["Parent Parcel"]))
        upsert_cell(rr, f"U{hdr_r}", style_id=465, t="s", v=str(get_or_add_ss(sst_root, "Notes")))

    for tot_r in (57, 112):
        rr = rmap[tot_r]
        upsert_cell(rr, f"T{tot_r}", style_id=499)
        upsert_cell(rr, f"U{tot_r}", style_id=502)

    for rng in (range(7, 57), range(62, 112)):
        for rn in rng:
            rr = rmap[rn]
            old_t, old_v = get_cell_val_text(rr, f"T{rn}")
            upsert_cell(rr, f"T{rn}", style_id=43, t="s", v=str(ss["Parcel 1"]))
            upsert_cell(rr, f"U{rn}", style_id=475, t=old_t, v=old_v)
            upsert_cell(rr, f"W{rn}", f=f"IFERROR(INDEX(LP_SalesGSTRate,MATCH(T{rn},LP_Names,0)),0)", v="0")

    dvs = sh_r.find(f"{{{NS_M}}}dataValidations")
    if dvs is None:
        dvs = etree.SubElement(sh_r, f"{{{NS_M}}}dataValidations")
    dv_p = etree.SubElement(dvs, f"{{{NS_M}}}dataValidation", type="list", allowBlank="0", showInputMessage="1", showErrorMessage="1", sqref="T7:T56 T62:T111")
    etree.SubElement(dv_p, f"{{{NS_M}}}formula1").text = "L_Parcels"
    dvs.set("count", str(len(dvs)))

    dim = sh_r.find(f"{{{NS_M}}}dimension")
    if dim is not None:
        dim.set("ref", "A1:W112")
    sort_worksheet_children(sh_r)


# ==============================================================================
# 5. PATCH CALC (ROWS 1871..1924 + CALC!K129)
# ==============================================================================
def patch_calc(sh_calc: etree._Element, sst_root: etree._Element) -> None:
    sd = sh_calc.find(f"{{{NS_M}}}sheetData")
    rmap = {int(r.attrib["r"]): r for r in sd.findall(f"{{{NS_M}}}row")}
    ss = {t: get_or_add_ss(sst_root, t) for t in [
        "COMPLEX LAND ACQUISITION ENGINE (v27 inline on Costs)",
        "Complex Land Deposits ($ exc GST)",
        "Complex Land Progress & Settlement ($ exc GST)",
        "Complex Land GST Paid ($)",
        "Complex Transfer Duty Paid ($)",
        "Complex Sales GST Payable ($)",
        "Complex Other Acquisition Costs ($ exc GST)",
    ]}

    # Update Calc!K129:IP129 so Complex Mode routes rows 1877..1924
    r129 = rmap[129]
    for m in range(1, 241):
        col = idx_to_col(10 + m)
        upsert_cell(r129, f"{col}129", style_id=63, f=f'IF(In_LandMode="Complex",{col}1876,SUM({col}1620:{col}1637))', v="0")

    r1870 = get_or_create_row(sd, rmap, 1870)
    # Header/notes in 1871..1876
    specs = [
        (1871, "CL_DEP", "Complex Land Deposits ($ exc GST)",
         'SUMIFS(Costs!$W$38:$W$120,Costs!$E$38:$E$120,"Deposit",Costs!$H$38:$H$120,{col}$3)'),
        (1872, "CL_SET", "Complex Land Progress & Settlement ($ exc GST)",
         'SUMIFS(Costs!$W$38:$W$120,Costs!$E$38:$E$120,"Progress Pmt",Costs!$H$38:$H$120,{col}$3)+SUMIFS(Costs!$W$38:$W$120,Costs!$E$38:$E$120,"Settlement",Costs!$H$38:$H$120,{col}$3)'),
        (1873, "CL_GST", "Complex Land GST Paid ($)",
         "SUMIFS(Costs!$X$38:$X$120,Costs!$H$38:$H$120,{col}$3)"),
        (1874, "CL_DUTY", "Complex Transfer Duty Paid ($)",
         'SUMIFS(Costs!$H$152:$H$243,Costs!$U$152:$U$243,"Duty",Costs!$I$152:$I$243,{col}$3)'),
        (1875, "CL_SGST", "Complex Sales GST Payable ($)",
         "SUMPRODUCT({col}$10:{col}$59,Revenue!$W$7:$W$56)+SUMPRODUCT({col}$60:{col}$109,Revenue!$W$62:$W$111)"),
        (1876, "CL_ACQ", "Complex Other Acquisition Costs ($ exc GST)",
         "SUM({col}1877:{col}1924)"),
    ]
    for rn, code, label, m_tmpl in specs:
        rr = get_or_create_row(sd, rmap, rn)
        upsert_cell(rr, f"B{rn}", t="s", v=str(get_or_add_ss(sst_root, code)))
        upsert_cell(rr, f"C{rn}", t="s", v=str(ss[label]))
        upsert_cell(rr, f"I{rn}", style_id=116, f=f"SUM(K{rn}:IP{rn})", v="0")
        for m in range(1, 241):
            col = idx_to_col(10 + m)
            upsert_cell(rr, f"{col}{rn}", style_id=116, f=m_tmpl.format(col=col), v="0")

    # 48 monthly spread rows (1877..1924): 8 parcels x 6 editable acquisition rows
    for p in range(1, N_PARCELS_MAX + 1):
        b = 35 + (p - 1) * 11
        rs = b + 8
        a = 150 + (p - 1) * 12
        for k_idx in range(6):
            rk = a + 4 + k_idx
            rn = 1877 + (p - 1) * 6 + k_idx
            rr = get_or_create_row(sd, rmap, rn)
            upsert_cell(rr, f"B{rn}", t="s", v=str(get_or_add_ss(sst_root, f"P{p}A{k_idx+3}")))
            upsert_cell(rr, f"C{rn}", t="str", f=f'IF(Costs!T{rk}<0,"",Costs!D{rk})', v="")
            upsert_cell(rr, f"D{rn}", v="0")
            upsert_cell(rr, f"E{rn}", f=f"IF(Costs!T{rk}<0,0,Costs!H{rk})", v="0")
            upsert_cell(rr, f"F{rn}", f=f'IF(Costs!I{rk}="",IF(N(Costs!H{rs})>0,Costs!H{rs},In_LastSettle),MAX(1,N(Costs!I{rk})))', v="1")
            upsert_cell(rr, f"G{rn}", f=f"MAX(1,N(Costs!J{rk}))", v="1")
            upsert_cell(rr, f"H{rn}", t="str", f=f'IF(Costs!K{rk}="Y","Y","N")&IF(Costs!L{rk}="Y","Y","N")', v="NY")
            upsert_cell(rr, f"I{rn}", style_id=116, f=f"SUM(K{rn}:IP{rn})", v="0")
            for m in range(1, 241):
                col = idx_to_col(10 + m)
                upsert_cell(
                    rr, f"{col}{rn}", style_id=116,
                    f=f'IF(AND({col}$3>=$F{rn},{col}$3<$F{rn}+$G{rn}),$E{rn}*IF(LEFT($H{rn},1)="Y",(COS(PI()*({col}$3-$F{rn})/$G{rn})-COS(PI()*({col}$3-$F{rn}+1)/$G{rn}))/2,1/$G{rn})*IF(RIGHT($H{rn},1)="Y",{col}$1870,1),0)',
                    v="0",
                )

    dim = sh_calc.find(f"{{{NS_M}}}dimension")
    if dim is not None:
        dim.set("ref", "A1:IP1924")
    sort_worksheet_children(sh_calc)


# ==============================================================================
# 6. PATCH FUNDING, SETUP, SUMMARY
# ==============================================================================
def patch_funding(sh_f: etree._Element) -> None:
    rmap = {int(r.attrib["r"]): r for r in sh_f.findall(f".//{{{NS_M}}}row")}
    upsert_cell(rmap[5], "E5", style_id=116, f='IF(In_LandMode="Complex",SUM(LP_IncGST),$E$4*(1+IF(In_GSTTreat=GST_TAX,In_GSTRate,0)))', v="0")
    upsert_cell(rmap[7], "E7", style_id=116, f='IF(In_LandMode="Complex",SUM(K35:IP35),IF(In_DutyOver>0,In_DutyOver,E6))', v="0")
    for m in range(1, 241):
        col = idx_to_col(10 + m)
        upsert_cell(rmap[33], f"{col}33", style_id=116, f=f'IF(In_LandMode="Complex",Calc!{col}$1871,$E$4*Calc!{col}$119)', v="0")
        upsert_cell(rmap[34], f"{col}34", style_id=116, f=f'IF(In_LandMode="Complex",Calc!{col}$1872,$E$4*Calc!{col}$120)', v="0")
        upsert_cell(rmap[35], f"{col}35", style_id=116, f=f'IF(In_LandMode="Complex",Calc!{col}$1874,$E$7*Calc!{col}$121)', v="0")
        upsert_cell(rmap[38], f"{col}38", style_id=116, f=f'IF(In_LandMode="Complex",Calc!{col}$1873,IF(In_GSTTreat=GST_TAX,In_GSTRate*({col}33+{col}34),0))', v="0")
        upsert_cell(rmap[41], f"{col}41", style_id=116, f=f'IF(In_LandMode="Complex",Calc!{col}$1875,{col}40*$E$27)', v="0")
    sort_worksheet_children(sh_f)


def patch_setup_and_summary(sh_set: etree._Element, sh_sum: etree._Element) -> None:
    set_rmap = {int(r.attrib["r"]): r for r in sh_set.findall(f".//{{{NS_M}}}row")}
    upsert_cell(
        set_rmap[76], "L76", style_id=116,
        f='IF(In_LandMode="Complex",AND(SUMPRODUCT((ROW(Costs!$AJ$35:$AJ$42)-34<=In_NParcels)*(Costs!$AJ$35:$AJ$42<-0.000001))=0,SUMPRODUCT(((Costs!$E$38:$E$120="Deposit")+(Costs!$E$38:$E$120="Progress Pmt")+(Costs!$E$38:$E$120="Settlement"))*(ABS(Costs!$W$38:$W$120)>0.5)*(Costs!$H$38:$H$120<1))=0,SUMPRODUCT(((Costs!$E$38:$E$120="Deposit")+(Costs!$E$38:$E$120="Progress Pmt")+(Costs!$E$38:$E$120="Settlement"))*(ABS(Costs!$W$38:$W$120)>0.5)*(Costs!$H$38:$H$120>In_Horizon))=0),AND(Costs!F31>=-0.000001,SUMPRODUCT((ABS(Costs!I11:I31)>0.5)*(Costs!H11:H31<1))=0,SUMPRODUCT((ABS(Costs!I11:I31)>0.5)*(Costs!H11:H31>In_Horizon))=0))',
        v="1",
    )
    sort_worksheet_children(sh_set)


# ==============================================================================
# 7. MAIN
# ==============================================================================
def main() -> int:
    if not os.path.isfile(SRC_XLSX):
        print(f"ERROR: Missing {SRC_XLSX}", file=sys.stderr)
        return 1

    with zipfile.ZipFile(SRC_XLSX, "r") as zin:
        wb_root = etree.fromstring(zin.read("xl/workbook.xml"))
        rels_root = etree.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        st_root = etree.fromstring(zin.read("xl/styles.xml"))
        sst_root = etree.fromstring(zin.read("xl/sharedStrings.xml"))

        rmap = {r.attrib["Id"]: r.attrib["Target"] for r in rels_root}
        sheet_paths = {s.attrib["name"]: "xl/" + rmap[s.attrib[f"{{{NS_R}}}id"]].lstrip("/") for s in wb_root.findall(f".//{{{NS_M}}}sheet")}

        # 1. Shift existing Costs! definedNames & add v27 named ranges
        dns = wb_root.find(f"{{{NS_M}}}definedNames")
        for dn in dns.findall(f"{{{NS_M}}}definedName"):
            nm = dn.attrib.get("name", "")
            if dn.text and "Costs!" in dn.text:
                dn.text = shift_external_costs_refs(dn.text)
            if nm == "In_PriceInc":
                dn.text = "Costs!$S$5"
            elif nm == "Hide_Inputs":
                dn.text = "Costs!$V$2:$V$1565"
            elif nm == "Blk_RevStg":
                dn.text = "Revenue!$B$7:$U$56"
            elif nm == "Blk_RevSL":
                dn.text = "Revenue!$B$62:$U$111"

        for nm, val in [
            ("In_GSTBasis_LAND", "Costs!$G$3"),
            ("In_LandMode", "Costs!$J$3"),
            ("In_NParcels", "Costs!$L$3"),
            ("Sel_LAND_C", "Costs!$C$34"),
            ("Sel_ACQ_C", "Costs!$C$149"),
            ("In_DutyAgg", "Costs!$J$125"),
            ("L_Parcels", "OFFSET(Costs!$Z$35,0,0,In_NParcels,1)"),
            ("LP_Names", "Costs!$Z$35:$Z$42"),
            ("LP_ExGST", "Costs!$AA$35:$AA$42"),
            ("LP_IncGST", "Costs!$AB$35:$AB$42"),
            ("LP_GST", "Costs!$AC$35:$AC$42"),
            ("LP_Duty", "Costs!$AD$35:$AD$42"),
            ("LP_SalesGSTRate", "Costs!$AE$35:$AE$42"),
            ("LP_SettleM", "Costs!$AF$35:$AF$42"),
            ("LP_Treat", "Costs!$AG$35:$AG$42"),
            ("Rev_StgParcel", "Revenue!$T$7:$T$56"),
            ("Rev_SupParcel", "Revenue!$T$62:$T$111"),
        ]:
            dn = etree.SubElement(dns, f"{{{NS_M}}}definedName", name=nm)
            dn.text = val

        # 2. Shift Costs! references on Setup, GL Codes, Calc, Budget Lines
        ext_sheets = {}
        for sname in ("Setup", "GL Codes", "Calc", "Budget Lines"):
            sp = sheet_paths[sname]
            root = etree.fromstring(zin.read(sp))
            for f_el in root.findall(f".//{{{NS_M}}}f"):
                if f_el.text and "Costs!" in f_el.text:
                    f_el.text = shift_external_costs_refs(f_el.text)
            ext_sheets[sp] = root

        # 3. Styles + sheet-specific patches
        st_ids = add_v27_styles(st_root)

        sh_c = etree.fromstring(zin.read(sheet_paths["Costs"]))
        patch_costs(sh_c, sst_root, st_ids)

        sh_r = etree.fromstring(zin.read(sheet_paths["Revenue"]))
        patch_revenue(sh_r, sst_root)

        patch_calc(ext_sheets[sheet_paths["Calc"]], sst_root)

        sh_f = etree.fromstring(zin.read(sheet_paths["Funding"]))
        patch_funding(sh_f)

        sh_sum = etree.fromstring(zin.read(sheet_paths["Summary"]))
        patch_setup_and_summary(ext_sheets[sheet_paths["Setup"]], sh_sum)

        patched = {
            "xl/workbook.xml": etree.tostring(wb_root, xml_declaration=True, encoding="UTF-8", standalone="yes"),
            "xl/styles.xml": etree.tostring(st_root, xml_declaration=True, encoding="UTF-8", standalone="yes"),
            "xl/sharedStrings.xml": etree.tostring(sst_root, xml_declaration=True, encoding="UTF-8", standalone="yes"),
            sheet_paths["Costs"]: etree.tostring(sh_c, xml_declaration=True, encoding="UTF-8", standalone="yes"),
            sheet_paths["Revenue"]: etree.tostring(sh_r, xml_declaration=True, encoding="UTF-8", standalone="yes"),
            sheet_paths["Funding"]: etree.tostring(sh_f, xml_declaration=True, encoding="UTF-8", standalone="yes"),
        }
        for sp, root in ext_sheets.items():
            patched[sp] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")

        with zipfile.ZipFile(DST_XLSX, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                zout.writestr(item, patched.get(item.filename, zin.read(item.filename)))

    print(f"Built {DST_XLSX} cleanly (25 sheets)!")
    return 0


if __name__ == "__main__":
    sys.exit(main())
