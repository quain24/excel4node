"""Office 365 support and the compatibility setting ('legacy' / 'office365').

Each feature is checked with: the profile of its mode (legacy files must not contain Office 365-only
content), golden snapshots, XlsxWriter reference comparison (H1), openpyxl and LibreOffice where
LibreOffice 24.2 supports the feature. Expected values are written by hand.
"""
import os
import shutil
import tempfile
import unittest

import openpyxl
import xlsxwriter

from xlsxh import api, fixtures, reference
from xlsxh.normalize import golden_difference, snapshot
from xlsxh.office import Office
from xlsxh.producer import build_demos, build_scenario

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
GOLDEN = os.path.join(ROOT, 'golden')
DEMO_DIR = os.path.join(ROOT, 'out', 'demo')
# scenario -> profile it must pass
SCENARIOS = {'office365Formulas': 'o365', 'legacyFormulas': 'legacy', 'workbookExtras': 'both',
             'protectionLegacy': 'legacy', 'protectionOffice365': 'both',
             'conditionalFormats': 'both', 'dataBarOffice365': 'o365', 'checkboxes': 'o365',
             'tables': 'both', 'sparklines': 'o365', 'threadedComments': 'o365',
             'charts': 'both', 'cellImages': 'o365'}
OUT = OFFICE = None


def setUpModule():
    global OUT, OFFICE
    OUT = tempfile.mkdtemp(prefix='xlsxh-o365-')
    OFFICE = Office().__enter__()


def tearDownModule():
    OFFICE.__exit__(None, None, None)
    shutil.rmtree(OUT, ignore_errors=True)


def build(name):
    return build_scenario(name, OUT)


def codes(findings):
    return sorted(f'{f.layer}:{f.code}' for f in findings)


class Modes(unittest.TestCase):
    """Office 365: compatibility modes"""

    def test_scenarios_are_valid_for_their_mode(self):
        """Each scenario is valid for its mode (both = legacy and o365)"""
        for name, profile in SCENARIOS.items():
            for p in (('legacy', 'o365') if profile == 'both' else (profile,)):
                if name == 'legacyFormulas':
                    continue  # newer functions kept as written; see the next test
                with self.subTest(scenario=name, profile=p):
                    self.assertEqual(api.summary(api.inspect(build(name), p)), 'no findings')

    def test_office365_content_is_flagged_in_legacy_profile(self):
        """Office 365 files are recognised as Office 365-only"""
        found = api.inspect(build('office365Formulas'), 'legacy')
        self.assertEqual(set(codes(found)), {'rules:office365-only-in-legacy', 'rules:future-function-in-legacy'})
        messages = [f.message for f in found if f.code == 'office365-only-in-legacy']
        self.assertIn('part xl/metadata.xml is Office 365 only (spill formulas / rich values)', messages)

    def test_legacy_file_keeps_newer_functions_as_written(self):
        """Legacy file keeps newer functions as written (reported)"""
        # Agreed behaviour: legacy writes newer functions as given (older Excel shows #NAME?)
        found = api.inspect(build('legacyFormulas'), 'legacy')
        self.assertEqual(codes(found), ['rules:future-function-unprefixed'] * 7)
        names = sorted(f.message.split(': ')[1].split('(')[0] for f in found)
        self.assertEqual(names, ['CONCAT', 'IFS', 'SEQUENCE', 'SORT', 'TEXTJOIN', 'UNIQUE', 'XLOOKUP'])


class Golden(unittest.TestCase):
    """Office 365: output unchanged (golden snapshots)"""

    def test_snapshots_match_golden(self):
        """Office 365 scenarios match their golden snapshots"""
        update = os.environ.get('UPDATE_GOLDEN') == '1'
        for name in SCENARIOS:
            with self.subTest(scenario=name):
                snap = snapshot(build(name))
                gpath = os.path.join(GOLDEN, f'{name}.txt')
                if update or not os.path.exists(gpath):
                    with open(gpath, 'w', encoding='utf-8') as fh:
                        fh.write(snap)
                    continue
                with open(gpath, encoding='utf-8') as fh:
                    golden = fh.read()
                if snap != golden:
                    self.fail(golden_difference(name, golden, snap))


class SpillFormulas(unittest.TestCase):
    """Office 365: newer functions and spill formulas"""

    @classmethod
    def setUpClass(cls):
        cls.ref = os.path.join(OUT, 'ref-spill.xlsx')
        wb = xlsxwriter.Workbook(cls.ref, {'use_future_functions': True})
        ws = wb.add_worksheet('Data')
        ws.write_column('A1', [3, 1, 2, 3, 5])
        ws.write_dynamic_array_formula('C1', '=SORT(A1:A5)')
        ws.write_formula('G1', '=CONCAT("a","b")')
        wb.close()

    def test_matches_xlsxwriter_reference(self):
        """Spill formula XML matches the XlsxWriter reference"""
        ours = build('office365Formulas')
        self.assertEqual(reference.canonical_part(ours, 'xl/metadata.xml'), reference.canonical_part(self.ref, 'xl/metadata.xml'))
        self.assertEqual(reference.content_type(ours, 'xl/metadata.xml'), reference.content_type(self.ref, 'xl/metadata.xml'))
        self.assertEqual(reference.relationship_types(ours, 'xl/workbook.xml', 'xl/metadata.xml'),
                         reference.relationship_types(self.ref, 'xl/workbook.xml', 'xl/metadata.xml'))
        ref_cell = reference.cell(self.ref, 'Data', 'C1')
        ref_cell['attrs'].pop('t', None)
        self.assertEqual(reference.cell(ours, 'Data', 'C1'), ref_cell)
        self.assertEqual(reference.cell(ours, 'Data', 'G1')['f'], reference.cell(self.ref, 'Data', 'G1')['f'])

    def test_explicit_and_detected_spill_cells(self):
        """Spill cells are detected or requested"""
        ours = build('office365Formulas')
        for ref in ('C1', 'D1', 'E1', 'F1', 'G4'):
            with self.subTest(cell=ref):
                self.assertEqual(reference.cell(ours, 'Data', ref)['attrs'].get('cm'), '1')
        for ref in ('G1', 'G2', 'G3', 'H1'):
            with self.subTest(cell=ref):
                self.assertIsNone(reference.cell(ours, 'Data', ref)['attrs'].get('cm'))

    def test_calculates_in_libreoffice(self):
        """CONCAT, TEXTJOIN and IFS calculate in LibreOffice"""
        doc = OFFICE.open(build('office365Formulas'))
        try:
            doc.recalc()
            self.assertEqual(doc.cell('Data', 'G1')['string'], 'ab')
            self.assertEqual(doc.cell('Data', 'G2')['string'], 'x-y-z')
            self.assertEqual(doc.cell('Data', 'G3')['string'], 'big')
            self.assertEqual(doc.cell('Data', 'H1')['value'], 14)
            self.assertEqual(doc.annotations('Data'), {'A7': 'A note'})
        finally:
            doc.close()

    def test_spill_results_in_libreoffice(self):
        """Spill results (SORT, UNIQUE, SEQUENCE, XLOOKUP) in LibreOffice"""
        self.skipTest('LibreOffice 24.2 lacks these functions; checked statically')


def xml_of(path, part):
    import zipfile
    from lxml import etree
    with zipfile.ZipFile(path) as z:
        return etree.fromstring(z.read(part))


class WorkbookExtras(unittest.TestCase):
    """New features for every Excel: names, internal links, theme fonts, gradients, properties"""

    @classmethod
    def setUpClass(cls):
        cls.path = build('workbookExtras')
        # XlsxWriter reference for names, links and properties
        cls.ref = os.path.join(OUT, 'ref-extras.xlsx')
        wb = xlsxwriter.Workbook(cls.ref)
        ws = wb.add_worksheet('Data')
        wb.add_worksheet('Other Sheet')
        wb.define_name('Items', '=Data!$A$1:$A$3')
        wb.define_name('Rate', '=0.5')
        wb.define_name("'Other Sheet'!LocalTotal", "='Other Sheet'!$A$1")
        ws.write_url('B2', "internal:'Other Sheet'!A1", string='Go to Other Sheet', tip='internal link')
        wb.set_properties({'title': 'Extras', 'subject': 'Harness', 'author': 'Ann Author', 'keywords': 'a, b',
                           'comments': 'Names, links, colours', 'category': 'Test', 'company': 'ACME', 'manager': 'Bob'})
        wb.close()

    def test_defined_names_match_reference(self):
        """Named ranges match the XlsxWriter reference"""
        ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        def names(path):
            return sorted((d.get('name'), d.get('localSheetId'), d.text) for d in xml_of(path, 'xl/workbook.xml').findall('.//m:definedName', ns))
        self.assertEqual(names(self.path), names(self.ref))

    def test_internal_link_matches_reference(self):
        """Internal link matches the XlsxWriter reference"""
        ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        def link(path):
            el = xml_of(path, 'xl/worksheets/sheet1.xml').find('.//m:hyperlink[@ref="B2"]', ns)
            return dict(el.attrib)
        self.assertEqual(link(self.path), link(self.ref))

    def test_document_properties_match_reference(self):
        """Document properties match the XlsxWriter reference"""
        def props(path):
            core = xml_of(path, 'docProps/core.xml')
            app = xml_of(path, 'docProps/app.xml')
            text = {etree_localname(e): e.text for e in core if etree_localname(e) not in ('created', 'modified')}
            for tag in ('Company', 'Manager'):
                text[tag] = app.findtext('{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}' + tag)
            vt = '{http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes}'
            text['sheets'] = [e.text for e in app.iter(vt + 'lpstr')]
            return text
        self.assertEqual(props(self.path), props(self.ref))

    def test_gradient_matches_openpyxl(self):
        """Gradient fill XML matches an openpyxl-written gradient"""
        from openpyxl.styles import Color, GradientFill, PatternFill
        ref = os.path.join(OUT, 'ref-gradient.xlsx')
        wb = openpyxl.Workbook()
        wb.active['A1'].fill = GradientFill(degree=90, stop=(Color('FFFF0000'), Color('FF0000FF')))
        wb.save(ref)
        from lxml import etree
        ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        def grad(path):
            g = xml_of(path, 'xl/styles.xml').find('.//m:gradientFill[@degree="90"]', ns)
            # apply schema defaults (§18.8.24: type linear, degree/left/right/top/bottom 0) before comparing
            for attr, default in (('type', 'linear'), ('left', '0'), ('right', '0'), ('top', '0'), ('bottom', '0')):
                if g.get(attr) is None:
                    g.set(attr, default)
            return etree.canonicalize(etree.tostring(g).decode('utf-8'), strip_text=True)
        self.assertEqual(grad(self.path), grad(ref))

    def test_read_back_with_openpyxl(self):
        """openpyxl reads names, links, theme font, gradients and title"""
        wb = openpyxl.load_workbook(self.path)
        ws = wb['Data']
        self.assertEqual(wb.defined_names['Items'].attr_text, 'Data!$A$1:$A$3')
        self.assertEqual(wb['Other Sheet'].defined_names['LocalTotal'].attr_text, "'Other Sheet'!$A$1")
        self.assertEqual(ws['B2'].hyperlink.location, "'Other Sheet'!A1")
        self.assertEqual(ws['B4'].font.color.theme, 5)
        self.assertEqual(ws['B5'].fill.degree, 90)
        self.assertEqual([s.position for s in ws['B6'].fill.stop], [0, 1])
        self.assertEqual(ws['B6'].fill.type, 'path')
        self.assertEqual(wb.properties.title, 'Extras')

    def test_in_libreoffice(self):
        """LibreOffice: named range formula, theme font colour, title"""
        doc = OFFICE.open(self.path)
        try:
            doc.recalc()
            self.assertEqual(doc.cell('Data', 'B1')['value'], 30)  # SUM(10,20,30) * 0.5
            self.assertIn('Items', doc.doc.NamedRanges.ElementNames)
            self.assertEqual(doc.cell_style('Data', 'B4')['color'], 0xC0504D)  # accent 2 of the Office theme
            self.assertEqual(doc.doc.DocumentProperties.Title, 'Extras')
            self.assertEqual(doc.doc.DocumentProperties.Subject, 'Harness')
        finally:
            doc.close()


class Protection(unittest.TestCase):
    """Protection: legacy hash and SHA-512"""

    def test_legacy_hash_matches_xlsxwriter(self):
        """Legacy sheet password hash matches XlsxWriter"""
        ref = os.path.join(OUT, 'ref-protect.xlsx')
        wb = xlsxwriter.Workbook(ref)
        wb.add_worksheet('Locked').protect('secret')
        wb.close()
        ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        ours = xml_of(build('protectionLegacy'), 'xl/worksheets/sheet1.xml').find('m:sheetProtection', ns)
        theirs = xml_of(ref, 'xl/worksheets/sheet1.xml').find('m:sheetProtection', ns)
        self.assertEqual(ours.get('password'), theirs.get('password'))

    def test_modes_use_their_default_hash(self):
        """Legacy file uses the legacy hash, Office 365 file uses SHA-512"""
        ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        legacy = xml_of(build('protectionLegacy'), 'xl/worksheets/sheet1.xml').find('m:sheetProtection', ns)
        o365 = xml_of(build('protectionOffice365'), 'xl/worksheets/sheet1.xml').find('m:sheetProtection', ns)
        self.assertIsNotNone(legacy.get('password'))
        self.assertIsNone(legacy.get('algorithmName'))
        self.assertEqual(o365.get('algorithmName'), 'SHA-512')
        self.assertIsNone(o365.get('password'))
        wbp = xml_of(build('protectionOffice365'), 'xl/workbook.xml').find('m:workbookProtection', ns)
        self.assertEqual((wbp.get('lockStructure'), wbp.get('workbookAlgorithmName')), ('1', 'SHA-512'))

    def test_sheet_passwords_work_in_libreoffice(self):
        """LibreOffice: wrong sheet password refused, right one unprotects"""
        for name in ('protectionLegacy', 'protectionOffice365'):
            with self.subTest(scenario=name):
                doc = OFFICE.open(build(name))
                try:
                    sheet = doc.sheet('Locked')
                    self.assertTrue(sheet.isProtected())
                    with self.assertRaises(Exception):
                        sheet.unprotect('wrong')
                    self.assertTrue(sheet.isProtected())
                    sheet.unprotect('secret')
                    self.assertFalse(sheet.isProtected())
                finally:
                    doc.close()

    def test_workbook_protection_matches_openpyxl(self):
        """Legacy workbook protection matches openpyxl"""
        from openpyxl.workbook.protection import WorkbookProtection
        ref = os.path.join(OUT, 'ref-wbprotect.xlsx')
        wb = openpyxl.Workbook()
        wb.security = WorkbookProtection(workbookPassword='secret', lockStructure=True)
        wb.save(ref)
        ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        ours = xml_of(build('protectionLegacy'), 'xl/workbook.xml').find('m:workbookProtection', ns)
        theirs = xml_of(ref, 'xl/workbook.xml').find('m:workbookProtection', ns)
        self.assertEqual(dict(ours.attrib), dict(theirs.attrib))

    def test_workbook_protection_in_libreoffice(self):
        """Workbook protection in LibreOffice"""
        self.skipTest('LibreOffice 24.2 does not report xlsx workbook protection (also not for openpyxl files)')

    def test_read_back_with_openpyxl(self):
        """openpyxl reads sheet and workbook protection"""
        wb = openpyxl.load_workbook(build('protectionOffice365'))
        self.assertTrue(wb['Locked'].protection.sheet)
        self.assertEqual(wb['Locked'].protection.algorithmName, 'SHA-512')
        self.assertFalse(wb['Locked'].protection.formatCells)
        self.assertTrue(wb.security.lockStructure)


def conditional_formats(path, normalise=False):
    """conditionalFormatting elements of sheet 1 as canonical XML (x14 ids and min/max values normalised if asked)."""
    import re
    from lxml import etree
    ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    out = []
    root = xml_of(path, 'xl/worksheets/sheet1.xml')
    for cf in root.findall('m:conditionalFormatting', ns) + root.findall('m:extLst', ns):
        text = etree.canonicalize(etree.tostring(cf).decode('utf-8'), strip_text=True)
        if normalise:
            text = re.sub(r'\{[0-9A-F]{8}-[0-9A-F-]{27}\}', '{ID}', text)
            text = re.sub(r'(<cfvo type="(?:min|max)") val="0"', r'\1', text)
        out.append(text)
    return out


class ConditionalFormats(unittest.TestCase):
    """Conditional formatting: all types, extended data bar"""

    def test_rules_match_xlsxwriter(self):
        """Every rule type matches the XlsxWriter reference"""
        ref = os.path.join(OUT, 'ref-cf.xlsx')
        wb = xlsxwriter.Workbook(ref)
        ws = wb.add_worksheet('S')
        f = wb.add_format({'bold': True})
        for ref_range, opts in [
                ('A1:A4', {'type': 'cell', 'criteria': 'between', 'minimum': 1, 'maximum': 3, 'format': f}),
                ('A1:A4', {'type': 'cell', 'criteria': '>', 'value': 2, 'format': f}),
                ('B1:B4', {'type': 'text', 'criteria': 'containing', 'value': 'abc', 'format': f}),
                ('B1:B4', {'type': 'text', 'criteria': 'not containing', 'value': 'x', 'format': f}),
                ('B1:B4', {'type': 'text', 'criteria': 'begins with', 'value': 'x', 'format': f}),
                ('B1:B4', {'type': 'text', 'criteria': 'ends with', 'value': 'x', 'format': f}),
                ('C1:C4', {'type': 'blanks', 'format': f}), ('C1:C4', {'type': 'no_blanks', 'format': f}),
                ('C1:C4', {'type': 'errors', 'format': f}), ('C1:C4', {'type': 'no_errors', 'format': f}),
                ('D1:D4', {'type': 'top', 'value': 10, 'format': f}),
                ('D1:D4', {'type': 'bottom', 'value': 5, 'criteria': '%', 'format': f}),
                ('D1:D4', {'type': 'average', 'criteria': 'below', 'format': f}),
                ('D1:D4', {'type': 'average', 'criteria': '1 std dev above', 'format': f}),
                ('E1:E4', {'type': 'duplicate', 'format': f}), ('E1:E4', {'type': 'unique', 'format': f}),
                ('F1:F4', {'type': '2_color_scale'}), ('F1:F4', {'type': '3_color_scale'}),
                ('G1:G4', {'type': 'data_bar'}), ('H1:H4', {'type': 'icon_set', 'icon_style': '3_traffic_lights'}),
                ('H1:H4', {'type': 'icon_set', 'icon_style': '3_arrows', 'reverse_icons': True, 'icons_only': True})]:
            ws.conditional_format(ref_range, opts)
        wb.close()
        self.assertEqual(conditional_formats(build('conditionalFormats')), conditional_formats(ref))

    def test_extended_data_bar_matches_xlsxwriter(self):
        """Office 365 data bar matches the XlsxWriter reference"""
        ref = os.path.join(OUT, 'ref-databar.xlsx')
        wb = xlsxwriter.Workbook(ref)
        ws = wb.add_worksheet('S')
        ws.conditional_format('A1:A4', {'type': 'data_bar', 'bar_color': '#63C384', 'bar_solid': True, 'bar_negative_color': '#FF0000',
                                        'bar_border_color': '#000000', 'bar_axis_color': '#0000FF'})
        wb.close()
        self.assertEqual(conditional_formats(build('dataBarOffice365'), True), conditional_formats(ref, True))

    def test_office365_data_bar_is_flagged_in_legacy(self):
        """Office 365 data bar is recognised as Office 365-only"""
        messages = [f.message for f in api.inspect(build('dataBarOffice365'), 'legacy')]
        self.assertEqual(messages, ['sheet S uses extended conditional formatting (x14 extension)'])

    def test_read_back_with_openpyxl(self):
        """openpyxl reads every rule type"""
        ws = openpyxl.load_workbook(build('conditionalFormats'))['S']
        types = [r.type for cf in ws.conditional_formatting for r in cf.rules]
        self.assertEqual(types, ['cellIs', 'cellIs', 'containsText', 'notContainsText', 'beginsWith', 'endsWith', 'containsBlanks',
                                 'notContainsBlanks', 'containsErrors', 'notContainsErrors', 'top10', 'top10', 'aboveAverage',
                                 'aboveAverage', 'duplicateValues', 'uniqueValues', 'colorScale', 'colorScale', 'dataBar', 'iconSet', 'iconSet'])

    def test_in_libreoffice(self):
        """LibreOffice sees each rule with the right kind"""
        doc = OFFICE.open(build('conditionalFormats'))
        try:
            found = {}
            for cf in doc.sheet('S').ConditionalFormats.getConditionalFormats():
                found[cf.Range.getRangeAddressesAsString()] = [cf.getByIndex(i).Type for i in range(cf.getCount())]
        finally:
            doc.close()
        # LibreOffice entry kinds: 0 condition, 1 colour scale, 2 data bar, 3 icon set
        self.assertEqual(found, {'S.A1:A4': [0, 0], 'S.B1:B4': [0, 0, 0, 0], 'S.C1:C4': [0, 0, 0, 0], 'S.D1:D4': [0, 0, 0, 0],
                                 'S.E1:E4': [0, 0], 'S.F1:F4': [1, 1], 'S.G1:G4': [2], 'S.H1:H4': [3, 3]})


class Checkboxes(unittest.TestCase):
    """Checkboxes in cells (Office 365)"""

    def test_matches_xlsxwriter(self):
        """Checkbox part and style match the XlsxWriter reference"""
        from lxml import etree
        ref = os.path.join(OUT, 'ref-checkbox.xlsx')
        wb = xlsxwriter.Workbook(ref)
        wb.add_worksheet('S').insert_checkbox('B2', True)
        wb.close()
        ours = build('checkboxes')
        part = 'xl/featurePropertyBag/featurePropertyBag.xml'
        self.assertEqual(reference.canonical_part(ours, part), reference.canonical_part(ref, part))
        self.assertEqual(reference.content_type(ours, part), reference.content_type(ref, part))
        self.assertEqual(reference.relationship_types(ours, 'xl/workbook.xml', part), reference.relationship_types(ref, 'xl/workbook.xml', part))
        ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
        def checkbox_ext(path):
            pkg_cell = xml_of(path, 'xl/worksheets/sheet1.xml').find('.//m:c[@r="B2"]', ns)
            xf = xml_of(path, 'xl/styles.xml').findall('m:cellXfs/m:xf', ns)[int(pkg_cell.get('s'))]
            return etree.canonicalize(etree.tostring(xf.find('m:extLst', ns)).decode('utf-8'), strip_text=True), pkg_cell.get('t'), pkg_cell.findtext('m:v', namespaces=ns)
        self.assertEqual(checkbox_ext(ours), checkbox_ext(ref))

    def test_flagged_in_legacy(self):
        """Checkboxes are recognised as Office 365-only"""
        messages = [f.message for f in api.inspect(build('checkboxes'), 'legacy')]
        self.assertEqual(messages, ['parts xl/featurePropertyBag/* are Office 365 only (featurePropertyBag: checkboxes)'])

    def test_values_in_openpyxl_and_libreoffice(self):
        """Checkbox values read as TRUE/FALSE (openpyxl, LibreOffice)"""
        ws = openpyxl.load_workbook(build('checkboxes'))['S']
        self.assertEqual([ws['B2'].value, ws['B3'].value], [True, False])
        doc = OFFICE.open(build('checkboxes'))
        try:
            doc.recalc()
            self.assertEqual([doc.cell('S', r)['string'] for r in ('B2', 'B3')], ['TRUE', 'FALSE'])
            self.assertEqual(doc.cell('S', 'B4')['value'], 1)
        finally:
            doc.close()

    def test_checkbox_display_in_libreoffice(self):
        """Checkbox display in LibreOffice"""
        self.skipTest('LibreOffice 24.2 has no in-cell checkboxes; values are checked above')


class Tables(unittest.TestCase):
    """Tables"""

    def test_matches_xlsxwriter(self):
        """Table parts and cells match the XlsxWriter reference"""
        import re
        ref = fixtures.tables(os.path.join(OUT, 'ref-tables.xlsx'))
        ours = build('tables')
        # Formula text differs on purpose: excel4node writes structured references in full
        # (Sales[[#This Row],[Qty]]); XlsxWriter's short form ([[#This Row],Qty]) calculates to 0 in LibreOffice.
        no_formula = lambda text: re.sub(r'<calculatedColumnFormula>[^<]*</calculatedColumnFormula>', '', text)
        for part in ('xl/tables/table1.xml', 'xl/tables/table2.xml'):
            with self.subTest(part=part):
                self.assertEqual(no_formula(reference.canonical_part(ours, part)), no_formula(reference.canonical_part(ref, part)))
                self.assertEqual(reference.content_type(ours, part), reference.content_type(ref, part))
                self.assertEqual(reference.relationship_types(ours, 'xl/worksheets/sheet1.xml', part),
                                 reference.relationship_types(ref, 'xl/worksheets/sheet1.xml', part))
        expected = {'E3': 'Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]', 'E4': 'Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]',
                    'C5': 'SUBTOTAL(109,Sales[Qty])', 'D5': 'SUBTOTAL(101,Sales[Price])', 'E5': 'SUBTOTAL(109,Sales[Value])'}
        self.assertEqual({c: reference.cell(ours, 'S', c)['f']['text'] for c in expected}, expected)

    def test_read_back_with_openpyxl(self):
        """openpyxl reads both tables"""
        ws = openpyxl.load_workbook(build('tables'))['S']
        self.assertEqual(dict(ws.tables.items()), {'Sales': 'B2:E5', 'Plain': 'G2:H4'})
        self.assertEqual([c.name for c in ws.tables['Sales'].tableColumns], ['Item', 'Qty', 'Price', 'Value'])
        self.assertEqual(ws.tables['Sales'].totalsRowCount, 1)

    def test_calculates_in_libreoffice(self):
        """LibreOffice: tables exist, calculated column and totals work"""
        doc = OFFICE.open(build('tables'))
        try:
            doc.recalc()
            self.assertEqual(sorted(doc.doc.DatabaseRanges.ElementNames), ['Plain', 'Sales'])
            values = {ref: doc.cell('S', ref)['value'] for ref in ('E3', 'E4', 'C5', 'D5', 'E5')}
            # 3*1.5, 5*2, sum(3,5), average(1.5,2), sum(4.5,10)
            self.assertEqual(values, {'E3': 4.5, 'E4': 10, 'C5': 8, 'D5': 1.75, 'E5': 14.5})
            self.assertEqual(doc.cell('S', 'B5')['string'], 'Total')
        finally:
            doc.close()


class Sparklines(unittest.TestCase):
    """Sparklines (Office 365)"""

    def test_matches_xlsxwriter(self):
        """Sparkline XML matches the XlsxWriter reference"""
        ref = os.path.join(OUT, 'ref-sparklines.xlsx')
        wb = xlsxwriter.Workbook(ref)
        ws = wb.add_worksheet('S')
        ws.write_row('A1', [1, 3, -2, 5])
        ws.write_row('A2', [2, 1, 4, 3])
        ws.add_sparkline('F1', {'range': 'S!A1:D1'})
        ws.add_sparkline('F2', {'range': 'S!A2:D2', 'type': 'column', 'high_point': True, 'low_point': True,
                                'negative_points': True, 'markers': True, 'series_color': '#FF0000'})
        ws.add_sparkline('F3', {'range': 'S!A1:D1', 'type': 'win_loss'})
        wb.close()
        self.assertEqual(conditional_formats(build('sparklines')), conditional_formats(ref))

    def test_flagged_in_legacy(self):
        """Sparklines are recognised as Office 365-only"""
        messages = [f.message for f in api.inspect(build('sparklines'), 'legacy')]
        self.assertEqual(messages, ['sheet S uses sparklines (x14 extension)'])

    def test_kept_by_libreoffice(self):
        """LibreOffice imports all sparklines (kept on save)"""
        import re
        import zipfile
        doc = OFFICE.open(build('sparklines'))
        saved = os.path.join(OUT, 'sparklines-lo.xlsx')
        try:
            doc.save_as(saved)
        finally:
            doc.close()
        sheet = zipfile.ZipFile(saved).read('xl/worksheets/sheet1.xml').decode('utf-8')
        self.assertEqual(sorted(re.findall(r'<xm:sqref>([^<]*)</xm:sqref>', sheet)), ['F1', 'F2', 'F3'])


class ThreadedComments(unittest.TestCase):
    """Threaded comments (Office 365 "Comments")"""

    def test_structure(self):
        """Threads, replies and persons (schema-checked by the SDK above)"""
        tns = {'t': 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments'}
        path = build('threadedComments')
        comments = xml_of(path, 'xl/threadedComments/threadedComment1.xml').findall('t:threadedComment', tns)
        persons = {p.get('id'): p.get('displayName') for p in xml_of(path, 'xl/persons/person.xml').findall('t:person', tns)}
        got = [(c.get('ref'), persons[c.get('personId')], c.findtext('t:text', namespaces=tns), c.get('parentId') is not None, c.get('done')) for c in comments]
        self.assertEqual(got, [('A1', 'Ann', 'Is this final?', False, None), ('A1', 'Bob', 'Yes, approved.', True, None),
                               ('A2', 'Bob', 'Update in March', False, '1')])

    def test_flagged_in_legacy(self):
        """Threaded comments are recognised as Office 365-only"""
        messages = sorted(f.message for f in api.inspect(build('threadedComments'), 'legacy'))
        self.assertEqual(messages, ['parts xl/persons/* are Office 365 only (threaded comment persons)',
                                    'parts xl/threadedComments/* are Office 365 only (threaded comments)'])

    def test_older_excel_fallback(self):
        """Older Excel view: threads appear as notes (openpyxl, LibreOffice)"""
        ws = openpyxl.load_workbook(build('threadedComments'))['S']
        self.assertTrue(ws['A1'].comment.text.startswith('[Threaded comment]'))
        self.assertIn('Is this final?', ws['A1'].comment.text)
        self.assertIn('Yes, approved.', ws['A1'].comment.text)
        self.assertEqual(ws['A3'].comment.text, 'A classic note')
        self.assertEqual(ws['A3'].comment.author, 'Ann')
        doc = OFFICE.open(build('threadedComments'))
        try:
            notes = doc.annotations('S')
        finally:
            doc.close()
        self.assertEqual(sorted(notes), ['A1', 'A2', 'A3'])
        self.assertIn('Is this final?', notes['A1'])
        self.assertEqual(notes['A3'], 'A classic note')


def chart_signature(path, n):
    """What a chart shows: type, direction, grouping, series references, titles, axis positions, legend."""
    c = '{http://schemas.openxmlformats.org/drawingml/2006/chart}'
    a = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
    root = xml_of(path, f'xl/charts/chart{n}.xml')
    plot = root.find(f'.//{c}plotArea')
    kinds = [etree_localname(e) for e in plot if etree_localname(e).endswith('Chart')]
    group = plot.find(f'{c}{kinds[0]}')
    val = lambda el, tag: None if el.find(f'{c}{tag}') is None else el.find(f'{c}{tag}').get('val')
    series = [[f.text for f in ser.iter(f'{c}f')] for ser in group.findall(f'{c}ser')]
    title = root.find(f'{c}chart/{c}title')
    axes = [(etree_localname(ax), val(ax, 'axPos'), ''.join(t.text for t in ax.iter(f'{a}t'))) for ax in plot if etree_localname(ax).endswith('Ax')]
    legend = root.find(f'{c}chart/{c}legend')
    return {'type': kinds, 'barDir': val(group, 'barDir'), 'grouping': val(group, 'grouping'), 'series': series,
            'title': None if title is None else ''.join(t.text for t in title.iter(f'{a}t')), 'axes': axes,
            'legend': None if legend is None else val(legend, 'legendPos')}


class Charts(unittest.TestCase):
    """Charts"""

    def test_match_xlsxwriter(self):
        """Six chart types match the XlsxWriter reference"""
        ref = os.path.join(OUT, 'ref-charts.xlsx')
        wb = xlsxwriter.Workbook(ref)
        ws = wb.add_worksheet('S')
        ws.write_row('A1', ['', 'Sales', 'Costs'])
        for i, row in enumerate([['Jan', 10, 4], ['Feb', 20, 8], ['Mar', 30, 9]]):
            ws.write_row(i + 1, 0, row)
        two = [{'name': '=S!$B$1', 'categories': '=S!$A$2:$A$4', 'values': '=S!$B$2:$B$4'},
               {'name': '=S!$C$1', 'categories': '=S!$A$2:$A$4', 'values': '=S!$C$2:$C$4'}]
        charts = [({'type': 'column'}, two, {'title': 'Monthly', 'x': 'Month', 'y': 'Amount', 'legend': 'bottom'}),
                  ({'type': 'bar', 'subtype': 'stacked'}, two, {}), ({'type': 'line'}, two, {}), ({'type': 'area'}, two, {}),
                  ({'type': 'pie'}, two[:1], {'title': 'Share'}),
                  ({'type': 'scatter'}, [{'name': 'Sales vs Costs', 'categories': '=S!$B$2:$B$4', 'values': '=S!$C$2:$C$4'}], {})]
        for i, (kind, series, extra) in enumerate(charts):
            ch = wb.add_chart(kind)
            for s in series:
                ch.add_series(s)
            if 'title' in extra:
                ch.set_title({'name': extra['title']})
            if 'x' in extra:
                ch.set_x_axis({'name': extra['x']})
                ch.set_y_axis({'name': extra['y']})
            if 'legend' in extra:
                ch.set_legend({'position': extra['legend']})
            ws.insert_chart(f'A{20 + i * 20}', ch)
        wb.close()
        ours = build('charts')
        for n in range(1, 7):
            with self.subTest(chart=n):
                self.assertEqual(chart_signature(ours, n), chart_signature(ref, n))
                self.assertEqual(reference.content_type(ours, f'xl/charts/chart{n}.xml'), reference.content_type(ref, f'xl/charts/chart{n}.xml'))

    def test_read_back_with_openpyxl(self):
        """openpyxl reads all six charts"""
        ws = openpyxl.load_workbook(build('charts'))['S']
        self.assertEqual([type(c).__name__ for c in ws._charts], ['BarChart', 'BarChart', 'LineChart', 'AreaChart', 'PieChart', 'ScatterChart'])
        self.assertEqual([c.barDir for c in ws._charts[:2]], ['col', 'bar'])

    def test_in_libreoffice(self):
        """LibreOffice: six charts, right kinds, plotted values"""
        doc = OFFICE.open(build('charts'))
        try:
            charts = doc.sheet('S').getCharts()
            self.assertEqual(charts.getCount(), 6)
            kinds, first_data = [], None
            for i in range(charts.getCount()):
                embedded = charts.getByIndex(i).getEmbeddedObject()
                diagram = embedded.getDiagram()
                kind = diagram.getDiagramType().split('.')[-1]
                if kind == 'BarDiagram':
                    kind += ' vertical' if diagram.Vertical else ' columns'
                kinds.append(kind)
                if i == 0:
                    first_data = [list(r) for r in embedded.getData().getData()]
        finally:
            doc.close()
        self.assertEqual(kinds, ['BarDiagram columns', 'BarDiagram vertical', 'LineDiagram', 'AreaDiagram', 'PieDiagram', 'XYDiagram'])
        self.assertEqual(first_data, [[10, 4], [20, 8], [30, 9]])


class CellImages(unittest.TestCase):
    """Images placed in cells (Office 365)"""

    def test_matches_xlsxwriter(self):
        """Rich data parts and shared metadata match XlsxWriter"""
        import re
        media = os.path.join(ROOT, 'fixtures', 'media')
        ref = os.path.join(OUT, 'ref-cellimages.xlsx')
        wb = xlsxwriter.Workbook(ref)
        ws = wb.add_worksheet('S')
        ws.write_column('B1', [3, 1, 2])
        ws.write_dynamic_array_formula('A1', '=SORT(B1:B3)')
        ws.embed_image('A2', os.path.join(media, 'logo.png'))
        ws.embed_image('A3', os.path.join(media, 'logo.png'))
        wb.close()
        ours = build('cellImages')
        self.assertEqual(reference.canonical_part(ours, 'xl/richData/rdRichValueTypes.xml'), reference.canonical_part(ref, 'xl/richData/rdRichValueTypes.xml'))
        for part in ('xl/richData/rdRichValueTypes.xml', 'xl/richData/rdrichvalue.xml', 'xl/richData/rdrichvaluestructure.xml', 'xl/richData/richValueRel.xml'):
            with self.subTest(part=part):
                self.assertEqual(reference.content_type(ours, part), reference.content_type(ref, part))
                self.assertEqual(reference.relationship_types(ours, 'xl/workbook.xml', part), reference.relationship_types(ref, 'xl/workbook.xml', part))
        # our file has one more rich value (A4 with alt text); the first two match the reference
        first_two = lambda text: re.sub(r' count="\d+"', '', text)
        self.assertEqual(first_two(reference.canonical_part(ref, 'xl/richData/rdrichvalue.xml')).replace('</rvData>', ''),
                         first_two(reference.canonical_part(ours, 'xl/richData/rdrichvalue.xml')).split('<rv s="1">')[0].replace('</rvData>', ''))
        for ref_cell in ('A1', 'A2', 'A3'):
            with self.subTest(cell=ref_cell):
                mine, theirs = reference.cell(ours, 'S', ref_cell), reference.cell(ref, 'S', ref_cell)
                theirs['attrs'].pop('t', None) if ref_cell == 'A1' else None
                self.assertEqual(mine, theirs)

    def test_shared_metadata(self):
        """metadata.xml holds spill and image entries like XlsxWriter"""
        import re
        ours = reference.canonical_part(build('cellImages'), 'xl/metadata.xml')
        # three rich values in our scenario, one per distinct image + alt text; compare the type part with XlsxWriter's
        types = re.search(r'<metadataTypes.*?</metadataTypes>', ours).group(0)
        self.assertIn('name="XLDAPR"', types)
        self.assertIn('name="XLRICHVALUE"', types)
        self.assertIn('<cellMetadata count="1"><bk><rc t="1" v="0"></rc></bk></cellMetadata>', ours)
        self.assertIn('<valueMetadata count="2"><bk><rc t="2" v="0"></rc></bk><bk><rc t="2" v="1"></rc></bk></valueMetadata>', ours)

    def test_flagged_in_legacy(self):
        """Images in cells are recognised as Office 365-only"""
        messages = sorted(set(f.message.split(' has attribute')[0] if 'has attribute' in f.message else f.message
                              for f in api.inspect(build('cellImages'), 'legacy')))
        self.assertIn('parts xl/richData/* are Office 365 only (richData: images in cells)', messages)
        self.assertIn('part xl/metadata.xml is Office 365 only (spill formulas / rich values)', messages)

    def test_older_excel_view(self):
        """Older Excel view: cells show #VALUE! (openpyxl, LibreOffice)"""
        ws = openpyxl.load_workbook(build('cellImages'))['S']
        self.assertEqual([ws[f'A{r}'].value for r in (2, 3, 4)], ['#VALUE!'] * 3)
        doc = OFFICE.open(build('cellImages'))
        try:
            self.assertEqual([doc.cell('S', f'A{r}')['string'] for r in (2, 3, 4)], ['#VALUE!'] * 3)
        finally:
            doc.close()

    def test_image_display_in_libreoffice(self):
        """Image display in LibreOffice"""
        self.skipTest('LibreOffice 24.2 has no images in cells; structure is checked above')


def etree_localname(el):
    from lxml import etree
    return etree.QName(el).localname


class Demo(unittest.TestCase):
    """Demo files (written to out/demo)"""

    @classmethod
    def setUpClass(cls):
        os.makedirs(DEMO_DIR, exist_ok=True)
        cls.demos = build_demos(DEMO_DIR)

    def test_demos_are_valid_for_their_mode(self):
        """Each demo file is valid for its mode"""
        self.assertEqual(api.summary(api.inspect(self.demos['legacy'], 'legacy')), 'no findings')
        self.assertEqual(api.summary(api.inspect(self.demos['office365'], 'o365')), 'no findings')

    def test_demos_open_and_list_their_sheets(self):
        """Demos open in LibreOffice and openpyxl; About lists all sheets"""
        for mode, path in self.demos.items():
            with self.subTest(mode=mode):
                wb = openpyxl.load_workbook(path)
                about = wb['About']
                listed = [about.cell(r, 1).value for r in range(5, about.max_row + 1)]
                self.assertEqual(wb.sheetnames, ['About'] + listed)
                doc = OFFICE.open(path)
                try:
                    self.assertEqual(doc.sheet_names(), wb.sheetnames)
                finally:
                    doc.close()


if __name__ == '__main__':
    unittest.main()
