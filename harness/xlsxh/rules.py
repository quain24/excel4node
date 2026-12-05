"""Layer 2 - SpreadsheetML rules that Excel enforces (usually with a "We found a problem with some
content... Do you want us to try to recover" dialog) but that XSD validation cannot express.

Only rules with a known Excel consequence are implemented; each rule cites its reason.
"""
import json
import os
import re

from openpyxl.formula.tokenizer import Tokenizer, Token

from .opc import Finding
from .profiles import PROFILES

NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
M = '{%s}' % NS['m']
CATALOG = json.load(open(os.path.join(os.path.dirname(__file__), 'function_catalog.json')))
LEGACY = set(CATALOG['legacy'])
FUTURE = CATALOG['future']  # NAME -> required prefix
INVALID_SHEET_CHARS = set(':\\/?*[]')
REF_RE = re.compile(r'^([A-Z]{1,3})([0-9]+)$')


def col_to_num(col):
    n = 0
    for ch in col:
        n = n * 26 + ord(ch) - 64
    return n


def parse_ref(ref):
    m = REF_RE.match(ref)
    if not m:
        return None
    return int(m.group(2)), col_to_num(m.group(1))


def parse_range(rng):
    a, _, b = rng.partition(':')
    a, b = parse_ref(a), parse_ref(b or a)
    if a is None or b is None:
        return None
    return (min(a[0], b[0]), min(a[1], b[1]), max(a[0], b[0]), max(a[1], b[1]))


def formula_functions(formula):
    """Function names used in a formula, as written in the file (e.g. '_xlfn.XLOOKUP')."""
    text = formula if formula.startswith('=') else '=' + formula
    try:
        tokens = Tokenizer(text).items
    except Exception:
        return None
    return [t.value[:-1] for t in tokens if t.type == Token.FUNC and t.subtype == Token.OPEN]


def check_formula(formula, profile, part, where, findings):
    names = formula_functions(formula)
    if names is None:
        findings.append(Finding('rules', 'formula-unparsable', part, f'{where}: {formula!r}'))
        return
    allow_future = PROFILES[profile]['allow_future_functions']
    for raw in names:
        upper = raw.upper()
        bare = upper
        for prefix in ('_XLFN._XLWS.', '_XLFN.'):
            if bare.startswith(prefix):
                bare = bare[len(prefix):]
        if bare in FUTURE:
            if upper == bare:
                # Excel reads an unprefixed future function as an unknown name -> #NAME?
                findings.append(Finding('rules', 'future-function-unprefixed', part,
                                        f'{where}: {raw}() must be stored as {FUTURE[bare]}{bare}()'))
            elif not allow_future:
                findings.append(Finding('rules', 'future-function-in-legacy', part,
                                        f'{where}: {raw}() is not available in the legacy profile'))
        elif bare not in LEGACY:
            findings.append(Finding('rules', 'unknown-function', part, f'{where}: {raw}() is not a known Excel function'))


# Office 365-only content (not part of the Excel 2007 format). Forbidden in the legacy profile.
OFFICE365_PARTS = [
    ('xl/metadata.xml', 'part xl/metadata.xml is Office 365 only (spill formulas / rich values)'),
    ('xl/richData/', 'parts xl/richData/* are Office 365 only (richData: images in cells)'),
    ('xl/featurePropertyBag/', 'parts xl/featurePropertyBag/* are Office 365 only (featurePropertyBag: checkboxes)'),
    ('xl/threadedComments/', 'parts xl/threadedComments/* are Office 365 only (threaded comments)'),
    ('xl/persons/', 'parts xl/persons/* are Office 365 only (threaded comment persons)'),
]
OFFICE365_SHEET_EXTENSIONS = {
    '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}': 'sparklines (x14 extension)',
    '{78C0D931-6437-407d-A8EE-F0AAD7539E65}': 'extended conditional formatting (x14 extension)',
}
OFFICE365_CELL_ATTRIBUTES = {'cm': 'Office 365 cell metadata', 'vm': 'Office 365 value metadata'}


def check_office365_content(pkg, findings):
    for prefix, message in OFFICE365_PARTS:
        matches = sorted(n for n in pkg.parts if n.startswith(prefix))
        if matches:
            findings.append(Finding('rules', 'office365-only-in-legacy', matches[0], message))
    for sheet_name, part in pkg.sheet_parts():
        if part not in pkg.parts:
            continue
        ws = pkg.xml(part)
        for c in ws.iter(M + 'c'):
            for attr, what in OFFICE365_CELL_ATTRIBUTES.items():
                if c.get(attr) is not None:
                    findings.append(Finding('rules', 'office365-only-in-legacy', part, f'cell {sheet_name}!{c.get("r")} has attribute {attr} ({what})'))
        ext_lst = ws.find('m:extLst', NS)
        if ext_lst is not None:
            for ext in ext_lst.findall('m:ext', NS):
                what = OFFICE365_SHEET_EXTENSIONS.get(ext.get('uri'))
                if what:
                    findings.append(Finding('rules', 'office365-only-in-legacy', part, f'sheet {sheet_name} uses {what}'))


def check_spill_metadata(pkg, wb_part, findings):
    """Spill (dynamic array) formulas: cell@cm must point into xl/metadata.xml cellMetadata, with f t="array"."""
    meta_part = pkg.rel_target(wb_part, '/sheetMetadata')
    cell_meta = 0
    has_xldapr = False
    if meta_part and meta_part in pkg.parts:
        meta = pkg.xml(meta_part)
        cm = meta.find('m:cellMetadata', NS)
        cell_meta = len(cm.findall('m:bk', NS)) if cm is not None else 0
        has_xldapr = any(t.get('name') == 'XLDAPR' for t in meta.iter(M + 'metadataType'))
    spill_cells = 0
    for sheet_name, part in pkg.sheet_parts():
        if part not in pkg.parts:
            continue
        for c in pkg.xml(part).iter(M + 'c'):
            cm = c.get('cm')
            if cm is None:
                continue
            spill_cells += 1
            where = f'cell {sheet_name}!{c.get("r")}'
            if not meta_part:
                findings.append(Finding('rules', 'spill-metadata', part, f'{where} has cm="{cm}" but the workbook has no metadata part'))
            elif not (cm.isdigit() and 1 <= int(cm) <= cell_meta):
                findings.append(Finding('rules', 'spill-metadata', part, f'{where} has cm="{cm}" but metadata has {cell_meta} cell metadata entries'))
            f = c.find('m:f', NS)
            if f is None or f.get('t') != 'array' or not f.get('ref'):
                findings.append(Finding('rules', 'spill-metadata', part, f'{where} has cm but no <f t="array" ref=...> formula'))
    if spill_cells and meta_part and not has_xldapr:
        findings.append(Finding('rules', 'spill-metadata', meta_part, 'cells use cm but metadata has no XLDAPR (dynamic array) type'))


def check_tables(pkg, sst, findings):
    """Tables (§18.5.1.2): unique names/ids, no overlaps with other tables or merged cells, header cells = column names."""
    names, ids = {}, {}
    for sheet_name, part in pkg.sheet_parts():
        if part not in pkg.parts:
            continue
        ws = pkg.xml(part)
        merges = [parse_range(m.get('ref')) for m in ws.findall('m:mergeCells/m:mergeCell', NS)]
        cells = {c.get('r'): c for c in ws.iter(M + 'c')}
        ranges = []
        for rel in pkg.relationships(part):
            if not rel['Type'].endswith('/table') or rel['resolved'] not in pkg.parts:
                continue
            tpart = rel['resolved']
            t = pkg.xml(tpart)
            name, tid, ref = t.get('name') or '', t.get('id'), t.get('ref')
            if name.lower() in names:
                findings.append(Finding('rules', 'table-name', tpart, f'table name {name!r} is also used by {names[name.lower()]}'))
            names[name.lower()] = tpart
            if tid in ids:
                findings.append(Finding('rules', 'table-id', tpart, f'table id {tid} is also used by {ids[tid]}'))
            ids[tid] = tpart
            rng = parse_range(ref or '')
            if rng is None:
                findings.append(Finding('rules', 'table-ref', tpart, f'table {name} has invalid ref {ref!r}'))
                continue
            for other_name, other in ranges:
                if not (rng[2] < other[0] or rng[0] > other[2] or rng[3] < other[1] or rng[1] > other[3]):
                    findings.append(Finding('rules', 'table-overlap', tpart, f'table {name} ({ref}) overlaps table {other_name}'))
            ranges.append((name, rng))
            for m in merges:
                if m and not (rng[2] < m[0] or rng[0] > m[2] or rng[3] < m[1] or rng[1] > m[3]):
                    findings.append(Finding('rules', 'table-overlap', tpart, f'table {name} ({ref}) overlaps merged cells'))
            columns = [c.get('name') for c in t.findall('m:tableColumns/m:tableColumn', NS)]
            if len(columns) != rng[3] - rng[1] + 1:
                findings.append(Finding('rules', 'table-columns', tpart, f'table {name} has {len(columns)} columns but {ref} is {rng[3] - rng[1] + 1} wide'))
            if t.get('headerRowCount') != '0':
                for i, col_name in enumerate(columns):
                    ref_cell = f'{num_to_col(rng[1] + i)}{rng[0]}'
                    c = cells.get(ref_cell)
                    text = None
                    if c is not None and c.get('t') == 's':
                        v = c.findtext('m:v', namespaces=NS)
                        text = sst[int(v)] if v and v.isdigit() and int(v) < len(sst) else None
                    elif c is not None and c.get('t') == 'inlineStr':
                        text = ''.join(c.itertext())
                    if text != col_name:
                        findings.append(Finding('rules', 'table-header', tpart, f'table {name}: header cell {sheet_name}!{ref_cell} is {text!r}, column name is {col_name!r}'))


TC = '{http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments}'


def check_threaded_comments(pkg, wb_part, findings):
    """Threaded comments: persons exist, replies point to a thread on the same cell, ids are unique, and
    every thread has a legacy note (author tc={thread id}) for older Excel."""
    person_part = pkg.rel_target(wb_part, '/person')
    persons = set()
    if person_part and person_part in pkg.parts:
        persons = {p.get('id') for p in pkg.xml(person_part).iter(TC + 'person')}
    seen_ids = set()
    for sheet_name, part in pkg.sheet_parts():
        if part not in pkg.parts:
            continue
        tc_part = pkg.rel_target(part, '/threadedComment')
        if not tc_part or tc_part not in pkg.parts:
            continue
        comments = list(pkg.xml(tc_part).iter(TC + 'threadedComment'))
        by_id = {c.get('id'): c for c in comments}
        legacy_part = pkg.rel_target(part, '/comments')
        legacy = {}
        if legacy_part and legacy_part in pkg.parts:
            lx = pkg.xml(legacy_part)
            authors = [a.text for a in lx.findall('m:authors/m:author', NS)]
            for c in lx.findall('m:commentList/m:comment', NS):
                aid = int(c.get('authorId', 0))
                legacy[c.get('ref')] = authors[aid] if aid < len(authors) else None
        for c in comments:
            cid, ref = c.get('id'), c.get('ref')
            if cid in seen_ids:
                findings.append(Finding('rules', 'threaded-comment', tc_part, f'threaded comment id {cid} is used more than once'))
            seen_ids.add(cid)
            if c.get('personId') not in persons:
                findings.append(Finding('rules', 'threaded-comment', tc_part, f'{sheet_name}!{ref}: personId {c.get("personId")} is not in the persons part'))
            parent = c.get('parentId')
            if parent is not None:
                if parent not in by_id or by_id[parent].get('ref') != ref:
                    findings.append(Finding('rules', 'threaded-comment', tc_part, f'{sheet_name}!{ref}: reply parentId {parent} is not a thread on this cell'))
            elif legacy.get(ref) != f'tc={cid}':
                findings.append(Finding('rules', 'threaded-comment', tc_part, f'{sheet_name}!{ref}: no legacy note with author tc={cid} for older Excel'))


def num_to_col(n):
    s = ''
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def check_rules(pkg, profile='legacy'):
    findings = []

    def f(code, part, msg):
        findings.append(Finding('rules', code, part, msg))

    wb_part = pkg.workbook_part()
    wb = pkg.xml(wb_part)
    if profile == 'legacy':
        check_office365_content(pkg, findings)
    check_spill_metadata(pkg, wb_part, findings)
    check_threaded_comments(pkg, wb_part, findings)

    # Sheet names: Excel UI/file rules (unique case-insensitively, 1..31 chars, no : \ / ? * [ ],
    # must not start or end with an apostrophe). Violations trigger workbook repair.
    seen = {}
    for sheet in wb.findall('m:sheets/m:sheet', NS):
        name = sheet.get('name') or ''
        if not 1 <= len(name) <= 31:
            f('sheet-name-length', wb_part, f'sheet name {name!r} has {len(name)} characters (1..31 allowed)')
        if INVALID_SHEET_CHARS & set(name):
            f('sheet-name-chars', wb_part, f'sheet name {name!r} contains one of : \\ / ? * [ ]')
        if name.startswith("'") or name.endswith("'"):
            f('sheet-name-apostrophe', wb_part, f'sheet name {name!r} starts or ends with an apostrophe')
        if name.lower() in seen:
            f('sheet-name-duplicate', wb_part, f'sheet name {name!r} duplicates {seen[name.lower()]!r}')
        seen[name.lower()] = name

    # Defined names must be unique per scope (name, localSheetId); duplicates trigger repair.
    dn_seen = set()
    for dn in wb.findall('m:definedNames/m:definedName', NS):
        key = ((dn.get('name') or '').lower(), dn.get('localSheetId'))
        if key in dn_seen:
            f('defined-name-duplicate', wb_part, f'defined name {dn.get("name")!r} (localSheetId={key[1]}) is defined more than once')
        dn_seen.add(key)
        if dn.text and not dn.get('name', '').startswith('_xlnm.'):
            check_formula(dn.text, profile, wb_part, f'definedName {dn.get("name")}', findings)

    # Shared strings and styles (index bounds -> repair / unreadable content)
    sst_part = pkg.rel_target(wb_part, '/sharedStrings')
    sst = [''.join(si.itertext()) for si in pkg.xml(sst_part).findall('m:si', NS)] if sst_part else []
    sst_count = len(sst)
    check_tables(pkg, sst, findings)
    styles_part = pkg.rel_target(wb_part, '/styles')
    xf_count = dxf_count = 0
    if styles_part:
        st = pkg.xml(styles_part)
        fonts = len(st.findall('m:fonts/m:font', NS))
        fills = len(st.findall('m:fills/m:fill', NS))
        borders = len(st.findall('m:borders/m:border', NS))
        numfmts = {int(n.get('numFmtId')) for n in st.findall('m:numFmts/m:numFmt', NS)}
        xfs = st.findall('m:cellXfs/m:xf', NS)
        xf_count = len(xfs)
        dxf_count = len(st.findall('m:dxfs/m:dxf', NS))
        for i, xf in enumerate(xfs):
            for attr, limit in (('fontId', fonts), ('fillId', fills), ('borderId', borders)):
                v = xf.get(attr)
                if v is not None and not 0 <= int(v) < limit:
                    f('style-index', styles_part, f'cellXfs[{i}] {attr}={v} but only {limit} defined')
            nf = xf.get('numFmtId')
            if nf is not None and int(nf) >= 164 and int(nf) not in numfmts:
                f('style-index', styles_part, f'cellXfs[{i}] numFmtId={nf} is custom but not defined in numFmts')

    for sheet_name, part in pkg.sheet_parts():
        if part is None or part not in pkg.parts:
            continue  # reported by the package layer
        ws = pkg.xml(part)
        prev_row = 0
        for row in ws.findall('m:sheetData/m:row', NS):
            r = int(row.get('r'))
            if r <= prev_row:
                f('row-order', part, f'row {r} follows row {prev_row} (rows must be ascending and unique)')
            prev_row = r
            if row.get('s') is not None and not 0 <= int(row.get('s')) < xf_count:
                f('style-index', part, f'row {r} s={row.get("s")} but only {xf_count} cellXfs')
            prev_col = 0
            for c in row.findall('m:c', NS):
                ref = c.get('r')
                pos = parse_ref(ref) if ref else None
                if pos is None:
                    f('cell-ref', part, f'cell reference {ref!r} is invalid')
                    continue
                if pos[0] != r:
                    f('cell-ref', part, f'cell {ref} is inside row {r}')
                if pos[1] <= prev_col:
                    f('cell-order', part, f'cell {ref} is out of order or duplicated in row {r}')
                prev_col = pos[1]
                s = c.get('s')
                if s is not None and not 0 <= int(s) < xf_count:
                    f('style-index', part, f'cell {ref} s={s} but only {xf_count} cellXfs')
                v = c.find('m:v', NS)
                if c.get('t') == 's':
                    if v is None or not v.text or not v.text.isdigit() or not int(v.text) < sst_count:
                        f('sst-index', part, f'cell {ref} references shared string {v.text if v is not None else None} but only {sst_count} exist')
                fe = c.find('m:f', NS)
                if fe is not None and fe.text:
                    check_formula(fe.text, profile, part, f'{sheet_name}!{ref}', findings)
        for col in ws.findall('m:cols/m:col', NS):
            if col.get('style') is not None and not 0 <= int(col.get('style')) < xf_count:
                f('style-index', part, f'col {col.get("min")}-{col.get("max")} style={col.get("style")} but only {xf_count} cellXfs')

        # Merged ranges must not overlap (Excel removes them on repair)
        ranges = []
        for mc in ws.findall('m:mergeCells/m:mergeCell', NS):
            rng = parse_range(mc.get('ref'))
            if rng is None:
                f('merge-ref', part, f'merge ref {mc.get("ref")!r} is invalid')
                continue
            for other_ref, other in ranges:
                if not (rng[2] < other[0] or rng[0] > other[2] or rng[3] < other[1] or rng[1] > other[3]):
                    f('merge-overlap', part, f'merge {mc.get("ref")} overlaps {other_ref}')
            ranges.append((mc.get('ref'), rng))

        for cf in ws.iter(M + 'cfRule'):
            d = cf.get('dxfId')
            if d is not None and not 0 <= int(d) < dxf_count:
                f('dxf-index', part, f'cfRule dxfId={d} but only {dxf_count} dxfs')
            for fe in cf.findall('m:formula', NS):
                if fe.text:
                    check_formula(fe.text, profile, part, f'{sheet_name} conditional formatting', findings)
        for dv in ws.iter(M + 'dataValidation'):
            for tag in ('formula1', 'formula2'):
                fe = dv.find('m:' + tag, NS)
                # list literals are quoted strings, not formulas with functions -> tokenizer handles both
                if fe is not None and fe.text:
                    check_formula(fe.text, profile, part, f'{sheet_name} data validation {dv.get("sqref")}', findings)
    return findings
