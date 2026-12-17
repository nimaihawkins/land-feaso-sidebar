#!/usr/bin/env python3
"""
NH Feaso — Automated OOXML Visual & Layout Linter.

Catches visual/layout defects directly from XML before Excel COM rendering:
1. Clipped wrapped text (explicit row height too short for wrapped lines).
2. Merge ranges crossing a right:medium border on the start cell.
3. Unmerged literal text spilling past a right:medium border.
4. Stray non-canvas header/shaded fill immediately outside a right:medium border.
5. Right:medium table border sitting immediately adjacent to a hidden column.
6. Input-Key _xlfn.ISFORMULA() CF coverage on Loans!K9:IP9.

Usage:
    python audit_visual_ooxml.py template/AU_Land_Feaso_Template_v25.xlsx
"""
import math
import re
import sys
import zipfile
from lxml import etree

NS_M = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

CANVAS_FILLS = {"", "00000000", "FFFFFFFF", "FFF0F0ED", "FF000000"}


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


def parse_ref(ref: str):
    m = re.match(r"^([A-Z]+)(\d+)$", ref)
    return (col_to_idx(m.group(1)), int(m.group(2))) if m else (None, None)


def audit_visual(xlsx_path: str) -> list:
    issues = []
    with zipfile.ZipFile(xlsx_path, "r") as z:
        wb = etree.fromstring(z.read("xl/workbook.xml"))
        rels = etree.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rmap = {r.attrib["Id"]: r.attrib["Target"] for r in rels}
        st = etree.fromstring(z.read("xl/styles.xml"))
        xfs = list(st.find(f"{{{NS_M}}}cellXfs"))
        fills = list(st.find(f"{{{NS_M}}}fills"))
        borders = list(st.find(f"{{{NS_M}}}borders"))

        ss_root = etree.fromstring(z.read("xl/sharedStrings.xml"))
        sst = ["".join(t.text or "" for t in si.iter(f"{{{NS_M}}}t")) for si in ss_root.findall(f"{{{NS_M}}}si")]

        def get_xf_info(sid_str):
            if not sid_str:
                return {"wrap": False, "right_med": False, "fill_rgb": ""}
            xf = xfs[int(sid_str)]
            al = xf.find(f"{{{NS_M}}}alignment")
            wrap = al is not None and al.attrib.get("wrapText") == "1"
            bd = borders[int(xf.attrib.get("borderId", 0))]
            r_el = bd.find(f"{{{NS_M}}}right")
            right_med = r_el is not None and r_el.attrib.get("style") == "medium"
            fl = fills[int(xf.attrib.get("fillId", 0))]
            pf = fl.find(f"{{{NS_M}}}patternFill")
            fg = pf.find(f"{{{NS_M}}}fgColor") if pf is not None else None
            pt = pf.attrib.get("patternType", "") if pf is not None else ""
            rgb = fg.attrib.get("rgb", "") if (fg is not None and pt == "solid") else ""
            return {"wrap": wrap, "right_med": right_med, "fill_rgb": rgb}

        for s in wb.findall(f".//{{{NS_M}}}sheet"):
            sname = s.attrib["name"]
            if s.attrib.get("state") in ("hidden", "veryHidden"):
                continue
            spath = "xl/" + rmap[s.attrib[f"{{{NS_R}}}id"]].lstrip("/")
            rt = etree.fromstring(z.read(spath))

            # Build column width & hidden map
            col_width = {}
            col_hidden = {}
            for col in rt.findall(f".//{{{NS_M}}}col"):
                mn, mx = int(col.attrib["min"]), int(col.attrib["max"])
                w = float(col.attrib.get("width", 9))
                hid = col.attrib.get("hidden") == "1"
                for ci in range(mn, min(mx, 60) + 1):
                    col_width[ci] = w
                    col_hidden[ci] = hid

            # Merge map
            merged_starts = {}
            for m_el in rt.findall(f".//{{{NS_M}}}mergeCell"):
                ref = m_el.attrib["ref"]
                if ":" in ref:
                    p1, p2 = ref.split(":", 1)
                    c1, r1 = parse_ref(p1)
                    c2, r2 = parse_ref(p2)
                    if c1 and c2 and c2 > c1:
                        merged_starts[(c1, r1)] = (c2, r2)

            cell_map = {}
            for row in rt.findall(f".//{{{NS_M}}}row"):
                rn = int(row.attrib["r"])
                if row.attrib.get("hidden") == "1":
                    continue
                ht = float(row.attrib["ht"]) if (row.attrib.get("customHeight") == "1" and "ht" in row.attrib) else None
                for c in row.findall(f"{{{NS_M}}}c"):
                    ci, r_num = parse_ref(c.attrib["r"])
                    if ci is None or col_hidden.get(ci, False):
                        continue
                    sid = c.attrib.get("s", "")
                    info = get_xf_info(sid)
                    v_el = c.find(f"{{{NS_M}}}v")
                    f_el = c.find(f"{{{NS_M}}}f")
                    txt = ""
                    if f_el is None and v_el is not None:
                        txt = sst[int(v_el.text)] if c.attrib.get("t") == "s" else (v_el.text or "")
                    cell_map[(ci, r_num)] = (info, txt)

                    # Check 1: Clipped wrapped text (only when explicit customHeight < needed)
                    if info["wrap"] and ht is not None and txt and not txt.replace(".", "").replace("-", "").isdigit():
                        w = col_width.get(ci, 9.0)
                        if (ci, r_num) in merged_starts:
                            c2, _ = merged_starts[(ci, r_num)]
                            w = sum(col_width.get(k, 9.0) for k in range(ci, c2 + 1))
                        est_lines = max(1, math.ceil(len(txt) / max(1.0, w * 1.25)))
                        if est_lines >= 2 and ht < est_lines * 9.5:
                            issues.append(f"{sname}!{c.attrib['r']}: wrapped text (~{est_lines} lines) clipped by ht={ht}")

                    # Check 2: Merge crossing a right:medium border on start cell
                    if (ci, r_num) in merged_starts and info["right_med"]:
                        issues.append(f"{sname}!{c.attrib['r']}: merge start cell has right:medium border")

                    # Check 3: Non-merged literal text spilling past right:medium border
                    if (ci, r_num) not in merged_starts and info["right_med"] and not info["wrap"] and txt:
                        w = col_width.get(ci, 9.0)
                        if len(txt) > w * 1.35 + 4 and sname != "User Guide":
                            issues.append(f"{sname}!{c.attrib['r']}: text len={len(txt)} may spill past right:medium (width={w})")

            # Check 4 & 5: Stray fill outside right:medium border & right:medium against hidden col
            hidden_edge_cols = set()
            for (ci, rn), (info, _) in cell_map.items():
                if not info["right_med"]:
                    continue
                if col_hidden.get(ci + 1, False) and ci >= 20:
                    hidden_edge_cols.add(idx_to_col(ci))
                nxt = cell_map.get((ci + 1, rn))
                if nxt is not None:
                    nxt_info, nxt_txt = nxt
                    if nxt_info["fill_rgb"] not in CANVAS_FILLS and not nxt_info["right_med"] and nxt_txt == "":
                        # Check if ci+1 is actually inside another box (e.g. has left/top/bottom or is part of a wider row)
                        if rn <= 20 and sname in ("Critical Path", "Setup"):
                            issues.append(f"{sname}!{idx_to_col(ci+1)}{rn}: stray fill {nxt_info['fill_rgb']} outside right:medium border")

            if hidden_edge_cols and sname == "Costs":
                issues.append(f"{sname}: right:medium border touches hidden column after {sorted(hidden_edge_cols)}")

            # Check 6: Loans!K9:IP9 _xlfn.ISFORMULA CF
            if sname == "Loans":
                has_r9_cf = any(
                    cf.attrib.get("sqref") == "K9:IP9"
                    and any("_xlfn.ISFORMULA" in (f.text or "") for f in cf.findall(f".//{{{NS_M}}}formula"))
                    for cf in rt.findall(f"{{{NS_M}}}conditionalFormatting")
                )
                if not has_r9_cf:
                    issues.append("Loans!K9:IP9 missing _xlfn.ISFORMULA() conditional formatting")

    return issues


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python audit_visual_ooxml.py <workbook.xlsx>")
        sys.exit(2)
    errs = audit_visual(sys.argv[1])
    print(f"=== VISUAL OOXML LINT ({sys.argv[1]}): {len(errs)} ISSUE(S) ===")
    for e in errs:
        print("  ISSUE:", e)
    sys.exit(1 if errs else 0)
