#!/usr/bin/env python3
"""
NH Feaso — Build AU_Land_Feaso_Template_v26.xlsx from v25.xlsx (Wave 4B).

Surgical ZIP + lxml.etree patch (never saves via openpyxl):
1. Adds Land Purchase GST Entry Basis (In_GSTBasis_LAND = Costs!$G$3, default "Inc GST")
   and Simple/Complex Land Mode (In_LandMode = Costs!$J$3, default "Simple").
2. Adds 26th worksheet "Land Parcels" (xl/worksheets/sheet26.xml, hidden in Simple Mode)
   for 1-10 individual land transactions, each with independent GST Treatment,
   price, deposit/settlement timing, individual duty, and sales GST allocation.
3. Adds Col U ("Parent Parcel", hidden in Simple Mode) and Col W (helper sales GST rate)
   to Revenue!R7:56 & R62:111.
4. Appends Calc rows 1872-1876 for multi-parcel land deposits, settlements, land GST,
   individual duty, and per-stage sales GST; wires Funding, Setup, and Summary.
"""
import os
import re
import sys
import zipfile
from lxml import etree

NS_M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"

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

SRC_XLSX = "template/AU_Land_Feaso_Template_v25.xlsx"
DST_XLSX = "template/AU_Land_Feaso_Template_v26.xlsx"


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


def sort_worksheet_children(rt: etree._Element) -> None:
    children = list(rt)
    ranks = [ORDER_RANK.get(etree.QName(el).localname, 999) for el in children]
    if ranks == sorted(ranks):
        return
    children.sort(key=lambda el: ORDER_RANK.get(etree.QName(el).localname, 999))
    for ch in children:
        rt.remove(ch)
    for ch in children:
        rt.append(ch)


def get_or_add_ss(sst_root: etree._Element, text: str) -> int:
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


def upsert_cell(row_el: etree._Element, ref: str, style_id: int = None, t: str = None, v: str = None, f: str = None) -> etree._Element:
    c = next((ch for ch in row_el if ch.attrib.get("r") == ref), None)
    if c is None:
        c = etree.Element(f"{{{NS_M}}}c", r=ref)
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
    for ch in list(c):
        c.remove(ch)
    if style_id is not None:
        c.set("s", str(style_id))
    if t is not None:
        c.set("t", t)
    elif "t" in c.attrib:
        del c.attrib["t"]
    if f is not None:
        f_el = etree.SubElement(c, f"{{{NS_M}}}f")
        f_el.text = f
    if v is not None:
        v_el = etree.SubElement(c, f"{{{NS_M}}}v")
        v_el.text = str(v)
    return c


def get_or_create_row(sheet_data: etree._Element, row_map: dict, rn: int) -> etree._Element:
    if rn in row_map:
        return row_map[rn]
    r_el = etree.Element(f"{{{NS_M}}}row", r=str(rn))
    inserted = False
    for pos, ch in enumerate(list(sheet_data)):
        if int(ch.attrib["r"]) > rn:
            sheet_data.insert(pos, r_el)
            inserted = True
            break
    if not inserted:
        sheet_data.append(r_el)
    row_map[rn] = r_el
    return r_el


def add_v26_styles(st_root: etree._Element) -> dict:
    cell_xfs = st_root.find(f"{{{NS_M}}}cellXfs")
    # Clone xf[583] (unlocked GST badge) into locked version for Costs!J3 ("Simple"/"Complex") and Land Parcels!F4
    xf_583 = cell_xfs[583]
    xf_locked_badge = etree.fromstring(etree.tostring(xf_583))
    prot = xf_locked_badge.find(f"{{{NS_M}}}protection")
    if prot is not None:
        prot.set("locked", "1")
    cell_xfs.append(xf_locked_badge)
    locked_badge_idx = len(cell_xfs) - 1

    # Clone xf[43] (unlocked text) with center alignment for Land Parcels!I4 ("Y"/"N")
    xf_122 = cell_xfs[122]  # unlocked currency #,##0
    xf_pct = etree.fromstring(etree.tostring(xf_122))
    xf_pct.set("numFmtId", "10")  # 0.00%
    xf_pct.set("applyNumberFormat", "1")
    cell_xfs.append(xf_pct)
    unlocked_pct_idx = len(cell_xfs) - 1

    xf_int = etree.fromstring(etree.tostring(xf_122))
    xf_int.set("numFmtId", "1")  # 0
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

    xf_116 = cell_xfs[116]  # locked green/linked currency
    xf_locked_pct = etree.fromstring(etree.tostring(xf_116))
    xf_locked_pct.set("numFmtId", "10")  # 0.00%
    xf_locked_pct.set("applyNumberFormat", "1")
    cell_xfs.append(xf_locked_pct)
    locked_pct_idx = len(cell_xfs) - 1

    cell_xfs.set("count", str(len(cell_xfs)))
    return {
        "locked_badge": locked_badge_idx,
        "unlocked_pct": unlocked_pct_idx,
        "unlocked_int": unlocked_int_idx,
        "locked_pct": locked_pct_idx,
    }


def build_land_parcels_sheet(sst_root: etree._Element, st_ids: dict) -> etree._Element:
    ss = {t: get_or_add_ss(sst_root, t) for t in [
        "LAND ACQUISITION — MULTI-PARCEL SCHEDULE (COMPLEX MODE)",
        "INPUT KEY:", "Manual Input", "Linked / Calculated", "Sidebar Control",
        "Parcels:", "Prices entered:", "Aggregate duty?", "N",
        "Total ex GST:", "Applied duty:",
        "Parcel #", "Parcel / Contract Name", "GST Treatment",
        "GST on Purchase ($)", "Price ($ exc GST)", "Price ($ inc GST)",
        "Margin Scheme Override ($)", "Deposit (%)", "Deposit Mth", "Settle Mth",
        "Individual Duty ($)", "Sales Allocated ($)", "Eff. Sales GST (%)", "Notes",
        "Taxable Supply (Full GST)", "Total Land Parcels",
        *[f"Parcel {p}" for p in range(1, 11)],
    ]}

    rt = etree.Element(f"{{{NS_M}}}worksheet")
    etree.SubElement(rt, f"{{{NS_M}}}dimension", ref="A1:U18")

    svs = etree.SubElement(rt, f"{{{NS_M}}}sheetViews")
    sv = etree.SubElement(svs, f"{{{NS_M}}}sheetView", showGridLines="0", workbookViewId="0")
    etree.SubElement(sv, f"{{{NS_M}}}pane", ySplit="7", topLeftCell="A8", activePane="bottomLeft", state="frozen")

    etree.SubElement(rt, f"{{{NS_M}}}sheetFormatPr", defaultRowHeight="15")

    cols = etree.SubElement(rt, f"{{{NS_M}}}cols")
    for mn, mx, w, hid in [
        (1, 1, 2, False),
        (2, 2, 10, False),
        (3, 3, 24, False),
        (4, 4, 28, False),
        (5, 8, 16, False),
        (9, 9, 18, False),
        (10, 12, 11, False),
        (13, 14, 16, False),
        (15, 15, 14, False),
        (16, 16, 32, False),
        (17, 17, 2, False),   # right canvas margin
        (18, 21, 10, True),   # hidden helpers R..U
        (22, 16384, 10, True),
    ]:
        attrs = {"min": str(mn), "max": str(mx), "width": str(w), "customWidth": "1"}
        if hid:
            attrs["hidden"] = "1"
        etree.SubElement(cols, f"{{{NS_M}}}col", **attrs)

    sd = etree.SubElement(rt, f"{{{NS_M}}}sheetData")
    rmap = {}

    # Row 1: Title Banner
    r1 = get_or_create_row(sd, rmap, 1)
    r1.set("ht", "24")
    r1.set("customHeight", "1")
    upsert_cell(r1, "B1", style_id=31, t="s", v=str(ss["LAND ACQUISITION — MULTI-PARCEL SCHEDULE (COMPLEX MODE)"]))
    for c_idx in range(3, 17):
        upsert_cell(r1, f"{idx_to_col(c_idx)}1", style_id=32)

    # Row 2: Input Key
    r2 = get_or_create_row(sd, rmap, 2)
    upsert_cell(r2, "B2", style_id=396, t="s", v=str(ss["INPUT KEY:"]))
    upsert_cell(r2, "C2", style_id=43, t="s", v=str(ss["Manual Input"]))
    upsert_cell(r2, "D2", style_id=116, t="s", v=str(ss["Linked / Calculated"]))

    # Row 4: Controls
    r4 = get_or_create_row(sd, rmap, 4)
    r4.set("ht", "20")
    r4.set("customHeight", "1")
    upsert_cell(r4, "B4", style_id=10, t="s", v=str(ss["Parcels:"]))
    upsert_cell(r4, "C4", style_id=st_ids["unlocked_int"], v="2")
    upsert_cell(r4, "E4", style_id=10, t="s", v=str(ss["Prices entered:"]))
    upsert_cell(r4, "F4", style_id=st_ids["locked_badge"], t="str", f="In_GSTBasis_LAND", v="Inc GST")
    upsert_cell(r4, "H4", style_id=10, t="s", v=str(ss["Aggregate duty?"]))
    upsert_cell(r4, "I4", style_id=48, t="s", v=str(ss["N"]))
    upsert_cell(r4, "K4", style_id=10, t="s", v=str(ss["Total ex GST:"]))
    upsert_cell(r4, "L4", style_id=116, f="G18", v="0")
    upsert_cell(r4, "N4", style_id=10, t="s", v=str(ss["Applied duty:"]))
    upsert_cell(r4, "O4", style_id=116, f='IF(In_DutyAgg="Y",Funding!$E$6,M18)', v="0")

    # Row 7: Headers
    r7 = get_or_create_row(sd, rmap, 7)
    r7.set("ht", "26")
    r7.set("customHeight", "1")
    headers = [
        ("B7", 496, "Parcel #"),
        ("C7", 462, "Parcel / Contract Name"),
        ("D7", 462, "GST Treatment"),
        ("F7", 462, "GST on Purchase ($)"),
        ("G7", 462, "Price ($ exc GST)"),
        ("H7", 462, "Price ($ inc GST)"),
        ("I7", 462, "Margin Scheme Override ($)"),
        ("J7", 462, "Deposit (%)"),
        ("K7", 462, "Deposit Mth"),
        ("L7", 462, "Settle Mth"),
        ("M7", 462, "Individual Duty ($)"),
        ("N7", 462, "Sales Allocated ($)"),
        ("O7", 462, "Eff. Sales GST (%)"),
        ("P7", 465, "Notes"),
    ]
    for ref, sid, txt in headers:
        upsert_cell(r7, ref, style_id=sid, t="s", v=str(ss[txt]))
    upsert_cell(r7, "E7", style_id=462, t="str", f='"Entered Price ($ "&IF(In_GSTBasis_LAND="Inc GST","inc","exc")&" GST)"', v="Entered Price ($ inc GST)")

    # Rows 8..17: Parcels 1..10
    for p in range(1, 11):
        rn = 7 + p
        r_el = get_or_create_row(sd, rmap, rn)
        if p > 2:
            r_el.set("hidden", "1")
        upsert_cell(r_el, f"B{rn}", style_id=497, v=str(p))
        upsert_cell(r_el, f"C{rn}", style_id=43, t="s", v=str(ss[f"Parcel {p}"]))
        upsert_cell(r_el, f"D{rn}", style_id=43, t="s", v=str(ss["Taxable Supply (Full GST)"]))
        upsert_cell(r_el, f"E{rn}", style_id=122)
        upsert_cell(r_el, f"F{rn}", style_id=116, f=f'IF(B{rn}>In_NParcels,0,IF(D{rn}=GST_TAX,IF(In_GSTBasis_LAND="Inc GST",N(E{rn})-N(E{rn})/(1+In_GSTRate),N(E{rn})*In_GSTRate),0))', v="0")
        upsert_cell(r_el, f"G{rn}", style_id=116, f=f'IF(B{rn}>In_NParcels,0,IF(In_GSTBasis_LAND="Inc GST",N(E{rn})-F{rn},N(E{rn})))', v="0")
        upsert_cell(r_el, f"H{rn}", style_id=116, f=f"IF(B{rn}>In_NParcels,0,G{rn}+F{rn})", v="0")
        upsert_cell(r_el, f"I{rn}", style_id=122)
        upsert_cell(r_el, f"J{rn}", style_id=st_ids["unlocked_pct"], v="0.1")
        upsert_cell(r_el, f"K{rn}", style_id=st_ids["unlocked_int"], v="1")
        upsert_cell(r_el, f"L{rn}", style_id=st_ids["unlocked_int"], v="3")
        upsert_cell(r_el, f"R{rn}", f=f"IFERROR(MATCH(H{rn},INDEX(Duty_Lower,0,In_StateIdx),1),1)", v="1")
        upsert_cell(
            r_el, f"M{rn}", style_id=116,
            f=f'IF(OR(B{rn}>In_NParcels,H{rn}<=0),0,IF(AND(In_State="NT",H{rn}<=525000),0.06571441*(H{rn}/1000)^2+15*(H{rn}/1000),INDEX(Duty_Base,R{rn},In_StateIdx)+INDEX(Duty_Rate,R{rn},In_StateIdx)*(H{rn}-INDEX(Duty_Over,R{rn},In_StateIdx))))',
            v="0",
        )
        upsert_cell(r_el, f"N{rn}", style_id=116, f=f"IF(B{rn}>In_NParcels,0,SUMIF(Rev_StgParcel,C{rn},Revenue!$Q$7:$Q$56)+SUMIF(Rev_SupParcel,C{rn},Revenue!$Q$62:$Q$111))", v="0")
        upsert_cell(r_el, f"O{rn}", style_id=st_ids["locked_pct"], f=f"IF(B{rn}>In_NParcels,0,IF(D{rn}=GST_NONE,0,IF(D{rn}=GST_MS,IF(N{rn}=0,0,MAX(0,1-IF(N(I{rn})>0,N(I{rn}),G{rn})/N{rn})),1)*In_GSTRate/(1+In_GSTRate)))", v="0")
        upsert_cell(r_el, f"P{rn}", style_id=475)
        upsert_cell(r_el, f"S{rn}", t="str", f=f'IF(B{rn}<=In_NParcels,"Show","Hide")', v="Show" if p <= 2 else "Hide")
        upsert_cell(r_el, f"T{rn}", f=f"IF(AND(B{rn}<=In_NParcels,G{rn}>0),L{rn},999)", v="999")
        upsert_cell(r_el, f"U{rn}", f=f"IF(AND(B{rn}<=In_NParcels,G{rn}>0),L{rn},0)", v="0")

    # Row 18: Totals
    r18 = get_or_create_row(sd, rmap, 18)
    upsert_cell(r18, "B18", style_id=498)
    upsert_cell(r18, "C18", style_id=470, t="s", v=str(ss["Total Land Parcels"]))
    upsert_cell(r18, "D18", style_id=470)
    for col_s in ("E", "F", "G", "H"):
        upsert_cell(r18, f"{col_s}18", style_id=477, f=f"SUM({col_s}8:{col_s}17)", v="0")
    for col_s in ("I", "J", "K", "L"):
        upsert_cell(r18, f"{col_s}18", style_id=470)
    for col_s in ("M", "N"):
        upsert_cell(r18, f"{col_s}18", style_id=477, f=f"SUM({col_s}8:{col_s}17)", v="0")
    upsert_cell(r18, "O18", style_id=470)
    upsert_cell(r18, "P18", style_id=478)

    # Sheet Protection (NO objects="1"!)
    etree.SubElement(rt, f"{{{NS_M}}}sheetProtection", sheet="1", formatColumns="1", formatRows="1")

    # Data Validations
    dvs = etree.SubElement(rt, f"{{{NS_M}}}dataValidations", count="3")
    dv1 = etree.SubElement(dvs, f"{{{NS_M}}}dataValidation", type="list", allowBlank="0", showInputMessage="1", showErrorMessage="1", sqref="D8:D17")
    etree.SubElement(dv1, f"{{{NS_M}}}formula1").text = "L_GSTT"
    dv2 = etree.SubElement(dvs, f"{{{NS_M}}}dataValidation", type="list", allowBlank="0", showInputMessage="1", showErrorMessage="1", sqref="I4")
    etree.SubElement(dv2, f"{{{NS_M}}}formula1").text = "L_YN"
    dv3 = etree.SubElement(dvs, f"{{{NS_M}}}dataValidation", type="whole", operator="greaterThanOrEqual", allowBlank="1", sqref="K8:L17")
    etree.SubElement(dv3, f"{{{NS_M}}}formula1").text = "1"

    sort_worksheet_children(rt)
    return rt


def patch_costs(sh4: etree._Element, sst_root: etree._Element, st_ids: dict) -> None:
    ss = {t: get_or_add_ss(sst_root, t) for t in ["Prices:", "Inc GST", "Land:", "Simple"]}
    row_map = {int(r.attrib["r"]): r for r in sh4.findall(f".//{{{NS_M}}}row")}

    # Row 3: F3="Prices:", G3="Inc GST", I3="Land:", J3="Simple"
    r3 = row_map[3]
    upsert_cell(r3, "F3", style_id=582, t="s", v=str(ss["Prices:"]))
    upsert_cell(r3, "G3", style_id=583, t="s", v=str(ss["Inc GST"]))
    upsert_cell(r3, "I3", style_id=582, t="s", v=str(ss["Land:"]))
    upsert_cell(r3, "J3", style_id=st_ids["locked_badge"], t="s", v=str(ss["Simple"]))

    # Row 4..6: Dynamic labels & formulas
    r4 = row_map[4]
    upsert_cell(r4, "B4", style_id=455, t="str", f='IF(In_LandMode="Complex","Total land price (Land Parcels)","Purchase price ($ "&IF(In_GSTBasis_LAND="Inc GST","inc","exc")&" GST)")', v="Purchase price ($ inc GST)")
    upsert_cell(r4, "E4", style_id=33, t="str", f='IF(In_LandMode="Complex","◄ Complex Land Mode active – edit parcels & timing on the Land Parcels tab",IF(N(C4)=0,"◄ Enter the purchase price – the land payments below are calculated from it",""))', v="")
    upsert_cell(r4, "S4", style_id=116, f='IF(In_LandMode="Complex",SUM(LP_ExGST),IF(AND(In_GSTBasis_LAND="Inc GST",In_GSTTreat=GST_TAX),N(C4)/(1+In_GSTRate),N(C4)))', v="0")

    r5 = row_map[5]
    upsert_cell(r5, "C5", style_id=458, f='IF(In_LandMode="Complex",SUM(LP_GST),IF(In_GSTTreat=GST_TAX,In_Price*In_GSTRate,0))', v="0")
    upsert_cell(r5, "S5", style_id=116, f='IF(In_LandMode="Complex",SUM(LP_IncGST),In_Price+C5)', v="0")

    # Row 9 & 10: Dynamic G9, I9, S9, S10
    r9 = row_map[9]
    upsert_cell(r9, "G9", style_id=462, t="str", f='"$ amount (input, "&IF(In_GSTBasis_LAND="Inc GST","inc","exc")&" GST)"', v="$ amount (input, inc GST)")
    upsert_cell(r9, "I9", style_id=463, t="str", f='"Amount ($ "&IF(In_GSTBasis_LAND="Inc GST","inc","exc")&" GST)"', v="Amount ($ inc GST)")
    upsert_cell(r9, "S9", style_id=63, f="IF(In_LandMode=\"Complex\",IF(MIN('Land Parcels'!$T$8:$T$17)=999,1,MIN('Land Parcels'!$T$8:$T$17)),IF(MIN(T11:T30)=999,In_DepM,MIN(T11:T30)))", v="1")

    r10 = row_map[10]
    upsert_cell(r10, "S10", style_id=63, f="IF(In_LandMode=\"Complex\",MAX(1,MAX('Land Parcels'!$U$8:$U$17)),MAX(In_DepM,MAX(U11:U30)))", v="1")

    # Extend "Ex GST,Inc GST" DV to include G3
    dvs = sh4.find(f"{{{NS_M}}}dataValidations")
    for dv in dvs:
        f1 = dv.find(f"{{{NS_M}}}formula1")
        if f1 is not None and f1.text == '"Ex GST,Inc GST"':
            dv.set("sqref", "G3 " + dv.attrib.get("sqref", ""))

    # Extend "Inc GST" amber CF to include G3 & add "Complex" amber CF on J3
    for cf in sh4.findall(f"{{{NS_M}}}conditionalFormatting"):
        if "G34" in cf.attrib.get("sqref", ""):
            cf.set("sqref", "G3 " + cf.attrib["sqref"])
            dxf_id = cf.find(f"{{{NS_M}}}cfRule").attrib["dxfId"]
            cf_j3 = etree.SubElement(sh4, f"{{{NS_M}}}conditionalFormatting", sqref="J3")
            r_j3 = etree.SubElement(cf_j3, f"{{{NS_M}}}cfRule", type="cellIs", dxfId=dxf_id, priority="1", operator="equal")
            etree.SubElement(r_j3, f"{{{NS_M}}}formula").text = '"Complex"'
            break

    sort_worksheet_children(sh4)


def patch_revenue(sh5: etree._Element, sst_root: etree._Element) -> None:
    ss = {t: get_or_add_ss(sst_root, t) for t in ["Parent Parcel", "Parcel 1"]}
    cols = sh5.find(f"{{{NS_M}}}cols")
    new_cols = []
    for col in list(cols):
        mn, mx = int(col.attrib["min"]), int(col.attrib["max"])
        if mn == 21 and mx == 33:
            new_cols.append(etree.Element(f"{{{NS_M}}}col", min="21", max="21", width="18", hidden="1", customWidth="1"))
            new_cols.append(etree.Element(f"{{{NS_M}}}col", min="22", max="22", width="2", customWidth="1"))
            new_cols.append(etree.Element(f"{{{NS_M}}}col", min="23", max="33", width="13", hidden="1", customWidth="1"))
        else:
            new_cols.append(col)
    for ch in list(cols):
        cols.remove(ch)
    for ch in new_cols:
        cols.append(ch)

    row_map = {int(r.attrib["r"]): r for r in sh5.findall(f".//{{{NS_M}}}row")}
    for hdr_rn in (6, 61):
        upsert_cell(row_map[hdr_rn], f"U{hdr_rn}", style_id=465, t="s", v=str(ss["Parent Parcel"]))
    for rn in list(range(7, 57)) + list(range(62, 112)):
        r_el = row_map[rn]
        upsert_cell(r_el, f"U{rn}", style_id=43, t="s", v=str(ss["Parcel 1"]))
        upsert_cell(r_el, f"W{rn}", f=f"IFERROR(INDEX(LP_SalesGSTRate,MATCH(U{rn},LP_Names,0)),0)", v="0")
    for rn in range(62, 112):
        r_el = row_map[rn]
        upsert_cell(
            r_el, f"I{rn}", style_id=116,
            f=f'IF(D{rn}="Y",N(G{rn})*(1+IF(IF(In_LandMode="Complex",IFERROR(INDEX(LP_Treat,MATCH(U{rn},LP_Names,0)),GST_TAX),In_GSTTreat)=GST_NONE,0,In_GSTRate)),0)',
            v="0",
        )

    dvs = sh5.find(f"{{{NS_M}}}dataValidations")
    if dvs is None:
        dvs = etree.SubElement(sh5, f"{{{NS_M}}}dataValidations", count="0")
    dv_p = etree.SubElement(dvs, f"{{{NS_M}}}dataValidation", type="list", allowBlank="0", showInputMessage="1", showErrorMessage="1", sqref="U7:U56 U62:U111")
    etree.SubElement(dv_p, f"{{{NS_M}}}formula1").text = "L_Parcels"
    dvs.set("count", str(len(dvs)))

    sort_worksheet_children(sh5)


def patch_calc(sh20: etree._Element, sst_root: etree._Element) -> None:
    ss = {t: get_or_add_ss(sst_root, t) for t in [
        "MULTI-PARCEL LAND & COMPLEX SALES GST",
        "Complex land deposits ($ exc GST)",
        "Complex land settlements ($ exc GST)",
        "Complex land GST paid ($)",
        "Complex individual transfer duty ($)",
        "Complex sales GST payable ($)",
    ]}
    dim = sh20.find(f"{{{NS_M}}}dimension")
    if dim is not None:
        dim.set("ref", "A1:IP1876")
    sd = sh20.find(f"{{{NS_M}}}sheetData")
    rmap = {int(r.attrib["r"]): r for r in sd.findall(f"{{{NS_M}}}row")}

    r1871 = get_or_create_row(sd, rmap, 1871)
    upsert_cell(r1871, "B1871", t="s", v=str(ss["MULTI-PARCEL LAND & COMPLEX SALES GST"]))

    specs = [
        (1872, "Complex land deposits ($ exc GST)", lambda c: f"SUMPRODUCT(--(LP_DepM={c}$3),LP_ExGST,LP_DepPct)"),
        (1873, "Complex land settlements ($ exc GST)", lambda c: f"SUMPRODUCT(--(LP_SettleM={c}$3),LP_ExGST,1-LP_DepPct)"),
        (1874, "Complex land GST paid ($)", lambda c: f"SUMPRODUCT(--(LP_DepM={c}$3),LP_GST,LP_DepPct)+SUMPRODUCT(--(LP_SettleM={c}$3),LP_GST,1-LP_DepPct)"),
        (1875, "Complex individual transfer duty ($)", lambda c: f"SUMPRODUCT(--(LP_SettleM={c}$3),LP_Duty)"),
        (1876, "Complex sales GST payable ($)", lambda c: f"SUMPRODUCT({c}$1231:{c}$1280,Revenue!$W$7:$W$56)+SUMPRODUCT({c}$60:{c}$109,Revenue!$W$62:$W$111)"),
    ]
    for rn, lbl, f_fn in specs:
        r_el = get_or_create_row(sd, rmap, rn)
        upsert_cell(r_el, f"C{rn}", t="s", v=str(ss[lbl]))
        upsert_cell(r_el, f"I{rn}", f=f"SUM(K{rn}:IP{rn})", v="0")
        for ci in range(11, 251):  # K..IP
            col_s = idx_to_col(ci)
            upsert_cell(r_el, f"{col_s}{rn}", f=f_fn(col_s), v="0")

    sort_worksheet_children(sh20)


def patch_funding(sh19: etree._Element) -> None:
    rmap = {int(r.attrib["r"]): r for r in sh19.findall(f".//{{{NS_M}}}row")}
    upsert_cell(rmap[5], "E5", f='IF(In_LandMode="Complex",SUM(LP_IncGST),$E$4*(1+IF(In_GSTTreat=GST_TAX,In_GSTRate,0)))', v="0")
    e6_orig = rmap[6].find(f"{{{NS_M}}}c[@r='E6']/{{{NS_M}}}f").text
    upsert_cell(rmap[6], "E6", f='IF(AND(In_LandMode="Complex",In_DutyAgg<>"Y"),SUM(LP_Duty),' + e6_orig + ")", v="0")

    for ci in range(11, 251):  # K..IP
        col_s = idx_to_col(ci)
        upsert_cell(rmap[33], f"{col_s}33", f=f'IF(In_LandMode="Complex",Calc!{col_s}$1872,$E$4*Calc!{col_s}$119)', v="0")
        upsert_cell(rmap[34], f"{col_s}34", f=f'IF(In_LandMode="Complex",Calc!{col_s}$1873,$E$4*Calc!{col_s}$120)', v="0")
        upsert_cell(rmap[35], f"{col_s}35", f=f'IF(AND(In_LandMode="Complex",In_DutyAgg<>"Y",In_DutyOver<=0),Calc!{col_s}$1875,$E$7*Calc!{col_s}$121)', v="0")
        upsert_cell(rmap[38], f"{col_s}38", f=f'IF(In_LandMode="Complex",Calc!{col_s}$1874,IF(In_GSTTreat=GST_TAX,In_GSTRate*({col_s}33+{col_s}34),0))', v="0")
        upsert_cell(rmap[41], f"{col_s}41", f=f'IF(In_LandMode="Complex",Calc!{col_s}$1876,{col_s}40*$E$27)', v="0")

    sort_worksheet_children(sh19)


def patch_setup_and_summary(sh3: etree._Element, sh2: etree._Element) -> None:
    rmap3 = {int(r.attrib["r"]): r for r in sh3.findall(f".//{{{NS_M}}}row")}
    b25_orig = rmap3[25].find(f"{{{NS_M}}}c[@r='B25']/{{{NS_M}}}f").text
    upsert_cell(rmap3[25], "B25", style_id=rmap3[25].find(f"{{{NS_M}}}c[@r='B25']").attrib.get("s"), t="str", f='IF(In_LandMode="Complex","Complex Land Mode active – per-parcel GST treatments set on Land Parcels tab",' + b25_orig + ")", v="")
    l76_orig = rmap3[76].find(f"{{{NS_M}}}c[@r='L76']/{{{NS_M}}}f").text
    upsert_cell(rmap3[76], "L76", style_id=rmap3[76].find(f"{{{NS_M}}}c[@r='L76']").attrib.get("s"), f='IF(In_LandMode="Complex",TRUE,' + l76_orig + ")", v="1")
    sort_worksheet_children(sh3)

    rmap2 = {int(r.attrib["r"]): r for r in sh2.findall(f".//{{{NS_M}}}row")}
    e13_c = rmap2[13].find(f"{{{NS_M}}}c[@r='E13']")
    upsert_cell(rmap2[13], "E13", style_id=e13_c.attrib.get("s"), t="str", f='IF(In_LandMode="Complex","Multi-Parcel ("&In_NParcels&" parcels)",In_GSTTreat)', v="Taxable Supply (Full GST)")
    sort_worksheet_children(sh2)


def main() -> int:
    if not os.path.isfile(SRC_XLSX):
        print(f"ERROR: Missing {SRC_XLSX}", file=sys.stderr)
        return 1

    with zipfile.ZipFile(SRC_XLSX, "r") as zin:
        ct_root = etree.fromstring(zin.read("[Content_Types].xml"))
        wb_root = etree.fromstring(zin.read("xl/workbook.xml"))
        rels_root = etree.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        st_root = etree.fromstring(zin.read("xl/styles.xml"))
        sst_root = etree.fromstring(zin.read("xl/sharedStrings.xml"))

        rmap = {r.attrib["Id"]: r.attrib["Target"] for r in rels_root}
        sheet_paths = {s.attrib["name"]: "xl/" + rmap[s.attrib[f"{{{NS_R}}}id"]].lstrip("/") for s in wb_root.findall(f".//{{{NS_M}}}sheet")}

        # 1. Allocate rId for Land Parcels (sheet26.xml) and insert after Costs (index 4)
        max_rid = max(int(re.search(r"\d+", r.attrib["Id"]).group()) for r in rels_root)
        new_rid = f"rId{max_rid + 1}"
        etree.SubElement(
            rels_root, f"{{{NS_REL}}}Relationship",
            Id=new_rid,
            Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
            Target="worksheets/sheet26.xml",
        )
        etree.SubElement(
            ct_root, f"{{{NS_CT}}}Override",
            PartName="/xl/worksheets/sheet26.xml",
            ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
        )

        sheets_el = wb_root.find(f"{{{NS_M}}}sheets")
        new_sheet_el = etree.Element(f"{{{NS_M}}}sheet", name="Land Parcels", sheetId="26", state="hidden")
        new_sheet_el.set(f"{{{NS_R}}}id", new_rid)
        sheets_el.insert(4, new_sheet_el)

        # Shift localSheetId >= 4 by +1
        dns = wb_root.find(f"{{{NS_M}}}definedNames")
        for dn in dns.findall(f"{{{NS_M}}}definedName"):
            if "localSheetId" in dn.attrib and int(dn.attrib["localSheetId"]) >= 4:
                dn.set("localSheetId", str(int(dn.attrib["localSheetId"]) + 1))
            if dn.attrib.get("name") == "In_PriceInc":
                dn.text = "Costs!$S$5"

        for nm, val in [
            ("In_GSTBasis_LAND", "Costs!$G$3"),
            ("In_LandMode", "Costs!$J$3"),
            ("In_NParcels", "'Land Parcels'!$C$4"),
            ("In_DutyAgg", "'Land Parcels'!$I$4"),
            ("L_Parcels", "'Land Parcels'!$C$8:$C$17"),
            ("LP_Names", "'Land Parcels'!$C$8:$C$17"),
            ("LP_Treat", "'Land Parcels'!$D$8:$D$17"),
            ("LP_GST", "'Land Parcels'!$F$8:$F$17"),
            ("LP_ExGST", "'Land Parcels'!$G$8:$G$17"),
            ("LP_IncGST", "'Land Parcels'!$H$8:$H$17"),
            ("LP_DepPct", "'Land Parcels'!$J$8:$J$17"),
            ("LP_DepM", "'Land Parcels'!$K$8:$K$17"),
            ("LP_SettleM", "'Land Parcels'!$L$8:$L$17"),
            ("LP_Duty", "'Land Parcels'!$M$8:$M$17"),
            ("LP_SalesGSTRate", "'Land Parcels'!$O$8:$O$17"),
            ("Rev_StgParcel", "Revenue!$U$7:$U$56"),
            ("Rev_SupParcel", "Revenue!$U$62:$U$111"),
        ]:
            dn = etree.SubElement(dns, f"{{{NS_M}}}definedName", name=nm)
            dn.text = val

        # 2. Styles & Sheet patches
        st_ids = add_v26_styles(st_root)
        sh26 = build_land_parcels_sheet(sst_root, st_ids)

        sh4 = etree.fromstring(zin.read(sheet_paths["Costs"]))
        patch_costs(sh4, sst_root, st_ids)

        sh5 = etree.fromstring(zin.read(sheet_paths["Revenue"]))
        patch_revenue(sh5, sst_root)

        sh20 = etree.fromstring(zin.read(sheet_paths["Calc"]))
        patch_calc(sh20, sst_root)

        sh19 = etree.fromstring(zin.read(sheet_paths["Funding"]))
        patch_funding(sh19)

        sh3 = etree.fromstring(zin.read(sheet_paths["Setup"]))
        sh2 = etree.fromstring(zin.read(sheet_paths["Summary"]))
        patch_setup_and_summary(sh3, sh2)

        patched = {
            "[Content_Types].xml": etree.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone=True),
            "xl/workbook.xml": etree.tostring(wb_root, xml_declaration=True, encoding="UTF-8", standalone=True),
            "xl/_rels/workbook.xml.rels": etree.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone=True),
            "xl/styles.xml": etree.tostring(st_root, xml_declaration=True, encoding="UTF-8", standalone=True),
            "xl/sharedStrings.xml": etree.tostring(sst_root, xml_declaration=True, encoding="UTF-8", standalone=True),
            "xl/worksheets/sheet26.xml": etree.tostring(sh26, xml_declaration=True, encoding="UTF-8", standalone=True),
            sheet_paths["Costs"]: etree.tostring(sh4, xml_declaration=True, encoding="UTF-8", standalone=True),
            sheet_paths["Revenue"]: etree.tostring(sh5, xml_declaration=True, encoding="UTF-8", standalone=True),
            sheet_paths["Calc"]: etree.tostring(sh20, xml_declaration=True, encoding="UTF-8", standalone=True),
            sheet_paths["Funding"]: etree.tostring(sh19, xml_declaration=True, encoding="UTF-8", standalone=True),
            sheet_paths["Setup"]: etree.tostring(sh3, xml_declaration=True, encoding="UTF-8", standalone=True),
            sheet_paths["Summary"]: etree.tostring(sh2, xml_declaration=True, encoding="UTF-8", standalone=True),
        }

        with zipfile.ZipFile(DST_XLSX, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                zout.writestr(item, patched.get(item.filename, zin.read(item.filename)))
            zout.writestr("xl/worksheets/sheet26.xml", patched["xl/worksheets/sheet26.xml"])

    print(f"Built {DST_XLSX} cleanly (26 sheets)!")
    return 0


if __name__ == "__main__":
    sys.exit(main())
