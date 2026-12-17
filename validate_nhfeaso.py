#!/usr/bin/env python3
"""
NH Feaso — Automated OOXML, Styles, Shared-Formula, Office.js & Deploy Validator.
Run before every release:
    python validate_nhfeaso.py template/AU_Land_Feaso_Template_v23.xlsx site deploy
"""
import os, sys, zipfile, re
from lxml import etree

NS_M = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types'

CT_WORKSHEET_ORDER = [
    'sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData',
    'sheetCalcPr', 'sheetProtection', 'protectedRanges', 'scenarios', 'autoFilter',
    'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells', 'phoneticPr',
    'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions',
    'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks',
    'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags',
    'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF',
    'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst'
]
ORDER_RANK = {name: idx for idx, name in enumerate(CT_WORKSHEET_ORDER)}

def audit_xlsx(xlsx_path):
    errors = []
    print(f"\n[1/3] Auditing Workbook: {xlsx_path}")
    with zipfile.ZipFile(xlsx_path, 'r') as z:
        names = set(z.namelist())
        # 1. Content Types
        ct = etree.fromstring(z.read('[Content_Types].xml'))
        defaults = {ch.attrib['Extension'].lower(): ch.attrib['ContentType'] for ch in ct.findall(f'{{{NS_CT}}}Default')}
        overrides = {ch.attrib['PartName'].lstrip('/'): ch.attrib['ContentType'] for ch in ct.findall(f'{{{NS_CT}}}Override')}
        for fn in sorted(names):
            if fn == '[Content_Types].xml': continue
            ext = fn.rsplit('.', 1)[-1].lower() if '.' in fn else ''
            if fn not in overrides and ext not in defaults:
                errors.append(f"OPC Missing ContentType: {fn}")
        for pn in overrides:
            if pn not in names:
                errors.append(f"OPC Dangling Override: {pn}")

        # 2. Relationships
        for fn in sorted(names):
            if fn.endswith('.rels'):
                rroot = etree.fromstring(z.read(fn))
                base_dir = os.path.dirname(os.path.dirname(fn)) if '/_rels/' in fn else ''
                for r in rroot:
                    if r.attrib.get('TargetMode') == 'External': continue
                    tgt = r.attrib['Target']
                    resolved = os.path.normpath(os.path.join(base_dir, tgt)).replace('\\', '/').lstrip('/')
                    if resolved not in names:
                        errors.append(f"OPC Dangling Rel in {fn}: {tgt} -> {resolved}")

        # 3. Styles counts
        st = etree.fromstring(z.read('xl/styles.xml'))
        for tag in ('fonts', 'fills', 'borders', 'cellXfs', 'dxfs'):
            el = st.find(f'{{{NS_M}}}{tag}')
            if el is not None and int(el.attrib.get('count', -1)) != len(el):
                errors.append(f"styles.xml {tag} count attr={el.attrib.get('count')} != actual={len(el)}")
        max_xf = len(st.find(f'{{{NS_M}}}cellXfs')) - 1
        max_dxf = len(st.find(f'{{{NS_M}}}dxfs')) - 1
        xf_order = {'alignment': 0, 'protection': 1, 'extLst': 2}
        for xi, xf in enumerate(st.find(f'{{{NS_M}}}cellXfs')):
            xranks = [xf_order.get(etree.QName(ch).localname, -1) for ch in xf]
            if any(r == -1 for r in xranks) or xranks != sorted(xranks):
                errors.append(f"styles.xml cellXfs[{xi}] CT_Xf child order violation: {[etree.QName(c).localname for c in xf]}")

        # 4. Macro-free check
        if any('vbaProject' in n for n in names):
            errors.append("Workbook still contains vbaProject binary!")

        # 5. Worksheet audits
        wb = etree.fromstring(z.read('xl/workbook.xml'))
        rels = etree.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        rmap = {r.attrib['Id']: r.attrib['Target'] for r in rels}
        for s in wb.findall(f'.//{{{NS_M}}}sheet'):
            sname = s.attrib['name']
            spath = 'xl/' + rmap[s.attrib[f'{{{NS_R}}}id']].lstrip('/')
            raw = z.read(spath).decode('utf-8')
            if re.search(r'(?<!_xlfn\.)ISFORMULA\(', raw):
                errors.append(f"{sname}: unprefixed ISFORMULA() found (must be _xlfn.ISFORMULA)")
            # Light check for Calc/Funding (large), full DOM check for all other sheets
            rt = etree.fromstring(raw.encode('utf-8'))
            ranks = [ORDER_RANK.get(etree.QName(ch).localname, -1) for ch in rt]
            if any(r == -1 for r in ranks) or ranks != sorted(ranks):
                errors.append(f"{sname}: XSD CT_Worksheet element order violation")
            sp = rt.find(f'{{{NS_M}}}sheetProtection')
            if sp is not None and sp.attrib.get('objects') == '1':
                errors.append(f"{sname}: sheetProtection has objects='1' (greys out Add-ins ribbon!)")
            for c in rt.findall(f'.//{{{NS_M}}}c'):
                if 's' in c.attrib and int(c.attrib['s']) > max_xf:
                    errors.append(f"{sname}!{c.attrib['r']}: style {c.attrib['s']} > max {max_xf}")
                    break
            for r in rt.findall(f'.//{{{NS_M}}}cfRule'):
                if 'dxfId' in r.attrib and int(r.attrib['dxfId']) > max_dxf:
                    errors.append(f"{sname}: dxfId {r.attrib['dxfId']} > max {max_dxf}")
            masters, slaves = set(), set()
            for f_el in rt.findall(f'.//{{{NS_M}}}f'):
                if f_el.attrib.get('t') == 'shared':
                    si = f_el.attrib.get('si')
                    if 'ref' in f_el.attrib: masters.add(si)
                    else: slaves.add(si)
            if slaves - masters:
                errors.append(f"{sname}: orphaned shared formula si={sorted(slaves - masters)[:5]}")

    # 6. openpyxl read-only smoke test
    try:
        import openpyxl
        wb_op = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=False)
        print(f"  openpyxl read_only load OK ({len(wb_op.sheetnames)} sheets)")
        wb_op.close()
    except ImportError:
        print("  (openpyxl not installed; skipped smoke test)")
    except Exception as ex:
        errors.append(f"openpyxl load failed: {ex}")
    return errors

def audit_site(site_dir):
    errors = []
    print(f"\n[2/3] Auditing Sidebar Web Assets: {site_dir}")
    html_p = os.path.join(site_dir, 'index.html')
    js_p = os.path.join(site_dir, 'app.js')
    html = open(html_p, encoding='utf-8').read()
    js = open(js_p, encoding='utf-8').read()

    if 'workbook.onCalculated' in js:
        errors.append("app.js uses invalid workbook.onCalculated (must be worksheets.onCalculated)")
    if 'CalculationType.full' in js:
        errors.append("app.js uses slow CalculationType.full (use CalculationType.recalculate)")

    html_ids_chk = set(re.findall(r'id="([^"]+)"', html))
    for dyn_id in sorted(set(re.findall(r'["\']((?:ctx|nav)-[a-z0-9-]+)["\']', js))):
        if dyn_id not in html_ids_chk:
            errors.append(f"app.js references missing ctx/nav DOM ID: {dyn_id}")

    # JS Lexer delimiter balance audit
    i = 0; n = len(js); line = 1; stack = []; prev_tok = ''
    pairs = {'(': ')', '{': '}', '[': ']'}
    closing = {')': '(', '}': '{', ']': '['}
    while i < n:
        ch = js[i]
        if ch == '\n': line += 1; i += 1; continue
        if ch in ' \t\r': i += 1; continue
        if ch == '/' and i + 1 < n and js[i+1] == '/':
            while i < n and js[i] != '\n': i += 1
            continue
        if ch == '/' and i + 1 < n and js[i+1] == '*':
            i += 2
            while i + 1 < n and not (js[i] == '*' and js[i+1] == '/'):
                if js[i] == '\n': line += 1
                i += 1
            i += 2; continue
        if ch in ("'", '"', '`'):
            q = ch; i += 1
            while i < n:
                if js[i] == '\\': i += 2; continue
                if js[i] == '\n': line += 1
                if js[i] == q: i += 1; break
                i += 1
            prev_tok = 'STR'; continue
        if ch == '/' and prev_tok in ('(', '=', ':', ',', '?', '!', '[', ';', 'KW', ''):
            i += 1; in_cc = False
            while i < n:
                if js[i] == '\\': i += 2; continue
                if js[i] == '[': in_cc = True
                elif js[i] == ']': in_cc = False
                elif js[i] == '/' and not in_cc:
                    i += 1
                    while i < n and js[i].isalpha(): i += 1
                    break
                i += 1
            prev_tok = 'RE'; continue
        if ch in pairs:
            stack.append((ch, line)); prev_tok = ch; i += 1; continue
        if ch in closing:
            if not stack or stack[-1][0] != closing[ch]:
                errors.append(f"app.js delimiter mismatch {ch!r} at L{line}")
                break
            stack.pop(); prev_tok = ch; i += 1; continue
        if ch.isalnum() or ch in '_$':
            s = i
            while i < n and (js[i].isalnum() or js[i] in '_$'): i += 1
            w = js[s:i]
            prev_tok = 'KW' if w in ('return', 'typeof', 'case', 'in', 'of', 'new', 'throw') else 'ID'
            continue
        prev_tok = ch; i += 1
    if stack:
        errors.append(f"app.js unclosed delimiters: {stack[:5]}")

    js_ids = set(re.findall(r'\$\("([^"]+)"\)', js))
    html_ids = set(re.findall(r'id="([^"]+)"', html))
    missing_ids = js_ids - html_ids
    if missing_ids:
        errors.append(f"DOM IDs referenced in app.js missing from index.html: {sorted(missing_ids)}")

    print(f"  app.js={line} lines | DOM IDs checked={len(js_ids)}")
    return errors

def audit_deploy(deploy_dir):
    errors = []
    print(f"\n[3/3] Auditing Deploy Scripts & Manifest: {deploy_dir}")
    for fn in ('manifest.xml', 'setup-sideload.ps1', 'uninstall-sideload.ps1'):
        p = os.path.join(deploy_dir, fn)
        if not os.path.exists(p): continue
        txt = open(p, encoding='utf-8').read()
        bad = [(i+1, ch, ord(ch)) for i, ln in enumerate(txt.splitlines()) for ch in ln if ord(ch) > 127]
        if bad:
            errors.append(f"{fn} contains non-ASCII characters: {bad[:5]}")
        if fn.endswith('.xml'):
            try:
                etree.fromstring(txt.encode('utf-8'))
            except Exception as ex:
                errors.append(f"{fn} XML parse error: {ex}")
    return errors

if __name__ == '__main__':
    if len(sys.argv) < 4:
        print("Usage: python validate_nhfeaso.py <template.xlsx> <site_dir> <deploy_dir>")
        sys.exit(2)
    errs = []
    errs.extend(audit_xlsx(sys.argv[1]))
    errs.extend(audit_site(sys.argv[2]))
    errs.extend(audit_deploy(sys.argv[3]))
    print(f"\n=== AUDIT COMPLETE: {len(errs)} ERROR(S) ===")
    for e in errs:
        print("  ERROR:", e)
    sys.exit(1 if errs else 0)
