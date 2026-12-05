"""excel4node output under simulated Excel consumers.

Every scenario in producers/scenarios.js is built with the excel4node package installed from its npm
tarball (tools/prepare.sh) and then:
  1. inspected statically (package, OOXML SDK schema for the legacy profile, Excel rules),
  2. read back with openpyxl (independent parser) and compared with hand-written expectations,
  3. opened in headless LibreOffice: recalculated, edited, saved, closed and re-opened,
  4. compared with its golden snapshot (change detection; UPDATE_GOLDEN=1 re-baselines).
Expected values come from the excel4node README / ECMA-376, never from excel4node's own output.
"""
import datetime
import json
import math
import os
import shutil
import subprocess
import tempfile
import unittest
import zipfile

import openpyxl
from lxml import etree
from openpyxl.utils.protection import hash_password

from xlsxh import api
from xlsxh.normalize import golden_difference, snapshot
from xlsxh.office import Office

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
GOLDEN = os.path.join(ROOT, 'golden')
SCENARIOS = ['values', 'styles', 'themeColour', 'layout', 'features', 'sheetOptions', 'images', 'formulas', 'empty', 'large', 'writeTwice']
FORMULA_CASES = json.load(open(os.path.join(ROOT, 'producers', 'formula_cases.json')))
OUT = None
OFFICE = None


def build(name):
    path = os.path.join(OUT, f'{name}.xlsx')
    if not os.path.exists(path):
        proc = subprocess.run([os.environ.get('NODE', 'node'), os.path.join(ROOT, 'producers', 'build.js'), name, path],
                              capture_output=True, text=True, timeout=300)
        if proc.returncode != 0:
            raise RuntimeError(f'producer {name} failed: {proc.stderr}')
    return path


def setUpModule():
    global OUT, OFFICE
    OUT = tempfile.mkdtemp(prefix='xlsxh-e4n-')
    OFFICE = Office().__enter__()


def tearDownModule():
    OFFICE.__exit__(None, None, None)
    shutil.rmtree(OUT, ignore_errors=True)


NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}


def raw_xml(name, part):
    with zipfile.ZipFile(build(name)) as z:
        return etree.fromstring(z.read(part))


def load(name, **kw):
    return openpyxl.load_workbook(build(name), **kw)


class Static(unittest.TestCase):
    """excel4node: file validity

    Layers 0-2: a file Excel would open without repair, in the profile excel4node targets."""

    def test_scenarios_have_no_findings_in_legacy_profile(self):
        """Every scenario valid for Excel 2007-2013 (legacy profile)"""
        for name in SCENARIOS:
            with self.subTest(scenario=name):
                self.assertEqual(api.summary(api.inspect(build(name), 'legacy')), 'no findings')

    def test_scenarios_have_no_findings_in_o365_profile(self):
        """Every scenario valid for Microsoft 365 (o365 profile)"""
        for name in SCENARIOS:
            with self.subTest(scenario=name):
                self.assertEqual(api.summary(api.inspect(build(name), 'o365')), 'no findings')


class Golden(unittest.TestCase):
    """excel4node: output unchanged (golden snapshots)"""
    def test_snapshots_match_golden(self):
        """Every scenario matches its golden snapshot"""
        update = os.environ.get('UPDATE_GOLDEN') == '1'
        os.makedirs(GOLDEN, exist_ok=True)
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


class Values(unittest.TestCase):
    """excel4node: cell values"""
    def test_cell_values_read_back(self):
        """Strings, numbers, booleans, dates, rich text, merges, links"""
        ws = load('values', rich_text=True)['Values']
        self.assertEqual(ws['A1'].value, 'hello')
        self.assertEqual(ws['B1'].value, 42.5)
        self.assertIs(ws['C1'].value, True)
        self.assertIs(ws['D1'].value, False)
        self.assertEqual(ws['E1'].value, '=B1*2')
        self.assertTrue(ws['F1'].is_date)
        self.assertEqual(str(ws['A2'].value), 'plain bold red italic')
        bold_runs = [r for r in ws['A2'].value if not isinstance(r, str) and r.font.b]
        self.assertEqual([r.text for r in bold_runs], ['bold red'])
        self.assertEqual(bold_runs[0].font.color.rgb, 'FFFF0000')
        self.assertEqual(ws['A3'].value, '😂 Α Ω 𠁆')
        self.assertEqual(ws['A4'].value, 'ab')  # vertical tab is not a valid XML character
        self.assertIn('A5:C6', [str(r) for r in ws.merged_cells.ranges])
        self.assertEqual(ws['A5'].value, 'merged block')
        self.assertEqual([ws.cell(7, c).value for c in (1, 2, 3)], [1, 1, 1])
        self.assertEqual(ws['A8'].value, 'Example')
        self.assertEqual(ws['A8'].hyperlink.target, 'https://example.com/path?q=1')
        self.assertEqual(ws['A8'].hyperlink.tooltip, 'tip text')
        self.assertEqual(ws['A9'].value, 'x < y & z > "q"')

    def test_values_in_spreadsheet_application(self):
        """Values and formulas are correct in LibreOffice"""
        doc = OFFICE.open(build('values'))
        try:
            doc.recalc()
            self.assertEqual(doc.cell('Values', 'E1')['value'], 85)
            # 2020-03-05T15:38:00Z -> serial 43895.65138889 (ECMA-376 §18.17.4.1, 1900 date system)
            self.assertTrue(math.isclose(doc.cell('Values', 'F1')['value'], 43895 + (15 * 60 + 38) / 1440, abs_tol=1e-7))
            self.assertEqual(doc.cell('Values', 'A2')['string'], 'plain bold red italic')
            self.assertTrue(doc.is_merged('Values', 'A5:C6'))
        finally:
            doc.close()


class Styles(unittest.TestCase):
    """excel4node: styles"""
    def setUp(self):
        self.ws = load('styles')['Styles']

    def test_named_style_applied(self):
        """Font, fill, alignment and borders are applied"""
        c = self.ws['A1']
        self.assertTrue(c.font.b)
        self.assertTrue(c.font.i)
        self.assertEqual(c.font.u, 'single')
        self.assertEqual(c.font.color.rgb, 'FFFF0000')
        self.assertEqual(c.font.sz, 14)
        self.assertEqual(c.font.name, 'Arial')
        self.assertEqual(c.fill.patternType, 'solid')
        self.assertEqual(c.fill.fgColor.rgb, 'FFFFFF00')
        self.assertEqual((c.alignment.horizontal, c.alignment.vertical, c.alignment.wrap_text), ('center', 'top', True))
        self.assertEqual((c.border.left.style, c.border.right.style, c.border.top.style, c.border.bottom.style),
                         ('thin', 'medium', 'dashed', 'double'))
        self.assertEqual(c.border.left.color.rgb, 'FF0000FF')

    def test_number_formats(self):
        """Custom and built-in number formats are applied"""
        self.assertEqual(self.ws['A2'].number_format, '$#,##0.00; ($#,##0.00); -')
        self.assertEqual(self.ws['A3'].number_format, '0.00%')

    def test_style_update_keeps_existing_formatting(self):
        """Updating a style keeps the existing formatting"""
        # README: "When applied to a cell that already has style formatting, the original formatting
        # will be kept and updated with the changes sent to the style function."
        c = self.ws['A4']
        self.assertEqual(c.font.sz, 20)
        self.assertTrue(c.font.b and c.font.i)
        self.assertEqual(c.fill.fgColor.rgb, 'FFFFFF00')

    def test_outline_border_only_on_range_edges(self):
        """Outline borders are drawn on the range edges only"""
        b = lambda ref: self.ws[ref].border
        self.assertEqual((b('B6').top.style, b('B6').left.style, b('B6').right.style, b('B6').bottom.style), ('thick', 'thick', None, None))
        self.assertEqual((b('C7').top.style, b('C7').left.style, b('C7').right.style, b('C7').bottom.style), (None, None, None, None))
        self.assertEqual((b('D8').top.style, b('D8').left.style, b('D8').right.style, b('D8').bottom.style), (None, None, 'thick', 'thick'))

    def test_font_vertical_alignment(self):
        """Subscript/superscript is applied"""
        # README style options: font.vertAlign (§22.9.2.17 ST_VerticalAlignRun)
        self.assertEqual(self.ws['A10'].font.vertAlign, 'subscript')

    def test_theme_colour_fill(self):
        """Theme colours resolve to the theme (accent 1 = #4F81BD)"""
        # 'accent 1' is the 5th clrScheme entry -> theme index 4 (ECMA-376 §20.1.6.2 / §18.8.3)
        self.assertEqual(load('themeColour')['Theme']['A1'].fill.fgColor.theme, 4)
        doc = OFFICE.open(build('themeColour'))
        try:  # the theme part must resolve the index: accent 1 of the default Office theme is 4F81BD
            self.assertEqual(doc.cell_style('Theme', 'A1')['bg'], 0x4F81BD)
        finally:
            doc.close()


class Layout(unittest.TestCase):
    """excel4node: columns, rows and panes"""
    def test_dimensions_visibility_grouping_and_panes(self):
        """Widths, heights, hidden, grouping, freeze panes and zoom"""
        ws = load('layout')['Layout']
        self.assertEqual(ws.column_dimensions['A'].width, 30)
        self.assertTrue(ws.column_dimensions['C'].hidden)
        self.assertEqual(ws.row_dimensions[2].height, 40)
        self.assertTrue(ws.row_dimensions[4].hidden)
        for r in (6, 7):
            self.assertEqual(ws.row_dimensions[r].outline_level, 1)
            self.assertTrue(ws.row_dimensions[r].hidden)
        for c in ('E', 'F'):
            self.assertEqual(ws.column_dimensions[c].outline_level, 1)
        self.assertEqual(ws.freeze_panes, 'B2')
        self.assertEqual(ws.sheet_view.zoomScale, 120)

    def test_layout_in_spreadsheet_application(self):
        """Hidden rows and columns are hidden in LibreOffice"""
        doc = OFFICE.open(build('layout'))
        try:
            self.assertTrue(doc.column_hidden('Layout', 2))
            self.assertTrue(doc.row_hidden('Layout', 3))
            self.assertFalse(doc.row_hidden('Layout', 4))
        finally:
            doc.close()


class Features(unittest.TestCase):
    """excel4node: filters, validation, conditional formats, notes, print settings"""
    def test_features_read_back(self):
        """Filter, validations, cond. format, notes, print area, breaks"""
        wb = load('features')
        ws = wb['Features']
        self.assertEqual(ws.auto_filter.ref, 'A1:C4')
        dvs = {str(dv.sqref): dv for dv in ws.data_validations.dataValidation}
        self.assertEqual(dvs['C2:C10'].type, 'list')
        self.assertEqual(dvs['C2:C10'].formula1, '"ok,bad"')
        self.assertEqual((dvs['B2:B10'].type, dvs['B2:B10'].operator, dvs['B2:B10'].formula1, dvs['B2:B10'].formula2), ('whole', 'between', '0', '100'))
        self.assertEqual(dvs['B2:B10'].error, 'out of range')
        rules = ws.conditional_formatting['C2:C10']
        self.assertEqual([(r.type, r.formula) for r in rules], [('expression', ['NOT(ISERROR(SEARCH("ok", C2)))'])])
        self.assertTrue(rules[0].dxf.font.b)
        self.assertEqual(rules[0].dxf.font.color.rgb, 'FF00FF00')
        self.assertEqual(ws['A1'].comment.text, 'header note')
        self.assertEqual(ws['B2'].comment.text, 'visible note')
        self.assertEqual(ws['A1'].comment.author, 'Harness Author')
        self.assertEqual(ws.print_area, "'Features'!$A$1:$C$4")
        self.assertEqual([b.id for b in ws.row_breaks.brk], [2])
        self.assertEqual([b.id for b in ws.col_breaks.brk], [2])

    def test_features_in_spreadsheet_application(self):
        """Notes and validations are visible in LibreOffice"""
        doc = OFFICE.open(build('features'))
        try:
            self.assertEqual(doc.annotations('Features'), {'A1': 'header note', 'B2': 'visible note'})
            self.assertEqual(doc.validation_type('Features', 'C2'), 'LIST')
            self.assertEqual(doc.validation_type('Features', 'B2'), 'WHOLE')
        finally:
            doc.close()


class SheetOptions(unittest.TestCase):
    """excel4node: sheet and workbook options"""
    def test_options_read_back(self):
        """Margins, print options, header/footer, page setup, protection"""
        wb = load('sheetOptions')
        self.assertEqual(wb.sheetnames, ['First', 'Hidden', 'Third'])
        self.assertEqual(wb['Hidden'].sheet_state, 'hidden')
        ws = wb['First']
        m = ws.page_margins
        self.assertEqual((m.left, m.right, m.top, m.bottom, m.header, m.footer), (1.5, 1.5, 1, 1, 0.5, 0.5))
        self.assertTrue(ws.print_options.horizontalCentered)
        self.assertTrue(ws.print_options.gridLines)
        self.assertEqual(ws.oddHeader.left.text, 'Left')
        self.assertEqual(ws.oddHeader.center.text, 'Center')
        self.assertEqual(ws.oddHeader.right.text, 'Right')
        # README: header/footer strings are Dynamic Formatting Strings and are stored verbatim.
        self.assertEqual(raw_xml('sheetOptions', 'xl/worksheets/sheet1.xml').findtext('m:headerFooter/m:oddFooter', namespaces=NS),
                         'Page &P of &N')
        self.assertEqual((ws.page_setup.paperSize, ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight),
                         (9, 'landscape', 1, 0))
        self.assertTrue(ws.sheet_properties.pageSetUpPr.fitToPage)
        self.assertTrue(ws.protection.sheet)
        self.assertEqual(ws.protection.password, hash_password('secret'))
        self.assertFalse(ws.protection.formatCells)
        self.assertFalse(ws.sheet_view.showGridLines)

    def test_selected_tab_is_the_active_sheet(self):
        """The selected tab is the sheet that opens"""
        # README: setSelectedTab "Sets which tab will be selected when the Workbook is opened"
        wb = load('sheetOptions')
        self.assertEqual(wb.active.title, 'Third')
        self.assertEqual([ws.title for ws in wb.worksheets if ws.sheet_view.tabSelected], ['Third'])

    def test_cross_sheet_formula(self):
        """A formula referencing another sheet calculates"""
        doc = OFFICE.open(build('sheetOptions'))
        try:
            doc.recalc()
            self.assertEqual(doc.cell('Third', 'A1')['string'], 'protected')
        finally:
            doc.close()


class Images(unittest.TestCase):
    """excel4node: images"""
    def test_images_read_back(self):
        """Images with all three anchor types read back"""
        wb = load('images')
        anchors = [type(img.anchor).__name__ for img in wb['Images']._images]
        self.assertEqual(anchors, ['AbsoluteAnchor', 'OneCellAnchor', 'TwoCellAnchor'])
        self.assertEqual(len(wb['More Images']._images), 1)

    def test_images_in_spreadsheet_application_survive_save(self):
        """Images are visible in LibreOffice and survive save"""
        doc = OFFICE.open(build('images'))
        saved = os.path.join(OUT, 'images-resaved.xlsx')
        try:
            self.assertEqual((doc.image_count('Images'), doc.image_count('More Images')), (3, 1))
            doc.save_as(saved)
        finally:
            doc.close()
        doc = OFFICE.open(saved)
        try:
            self.assertEqual((doc.image_count('Images'), doc.image_count('More Images')), (3, 1))
        finally:
            doc.close()


class Formulas(unittest.TestCase):
    """excel4node: formulas"""
    def test_popular_functions_calculate(self):
        """50 popular functions calculate to hand-computed values"""
        doc = OFFICE.open(build('formulas'))
        try:
            doc.recalc()
            for ref, case in FORMULA_CASES.items():
                with self.subTest(ref=ref, formula=case['formula']):
                    cell = doc.cell('Data', ref)
                    self.assertEqual(cell['error'], 0, cell)
                    exp = case['expected']
                    if isinstance(exp, bool):
                        self.assertEqual(cell['string'], 'TRUE' if exp else 'FALSE')
                    elif isinstance(exp, str):
                        self.assertEqual(cell['string'], exp)
                    else:
                        self.assertTrue(math.isclose(cell['value'], exp, rel_tol=1e-9), f'{cell["value"]} != {exp}')
            self.assertEqual(doc.cell('Other Sheet', 'A1')['value'], 118)
        finally:
            doc.close()


class Misc(unittest.TestCase):
    """excel4node: empty and large workbooks"""
    def test_empty_workbook_gets_one_sheet(self):
        """An empty workbook is written with one sheet"""
        wb = load('empty')
        self.assertEqual(len(wb.sheetnames), 1)

    def test_large_sheet(self):
        """2,000 x 11 cells are written and totals calculate"""
        ws = load('large')['Large']
        self.assertEqual(ws.max_row, 2001)
        doc = OFFICE.open(build('large'))
        try:
            doc.recalc()
            # sum over r=1..2000 of sum over c=1..10 of (r + c/100) = 10*2000*2001/2 + 2000*0.55
            self.assertTrue(math.isclose(doc.cell('Large', 'K2001')['value'], 20011100, rel_tol=1e-12))
        finally:
            doc.close()


class EditRoundTrip(unittest.TestCase):
    """excel4node: edit, save and re-open

    Open excel4node output, edit it like a user, save, close, re-open and verify nothing is lost."""

    def test_edit_save_reopen_in_spreadsheet_application(self):
        """Insert row, edit, rename, save and re-open in LibreOffice"""
        doc = OFFICE.open(build('features'))
        saved = os.path.join(OUT, 'features-edited.xlsx')
        try:
            doc.insert_rows('Features', 0, 1)
            doc.set_string('Features', 'A1', 'inserted title')
            doc.set_number('Features', 'B3', 6)
            doc.set_formula('Features', 'D3', '=SUM(B3:B5)')
            doc.rename_sheet('Features', 'Renamed')
            doc.save_as(saved)
        finally:
            doc.close()
        doc = OFFICE.open(saved)
        try:
            doc.recalc()
            self.assertEqual(doc.cell('Renamed', 'D3')['value'], 6 + 50 + 7)
            self.assertEqual(doc.annotations('Renamed'), {'A2': 'header note', 'B3': 'visible note'})
            self.assertEqual(doc.validation_type('Renamed', 'C3'), 'LIST')
        finally:
            doc.close()

    def test_edit_save_reopen_with_openpyxl(self):
        """openpyxl edit, save, re-open keeps values, links, merges"""
        wb = load('values')
        ws = wb['Values']
        # Value edits only: openpyxl's insert_rows keeps a loaded hyperlink's stored ref, so structural
        # edits are tested with LibreOffice (test_edit_save_reopen_in_spreadsheet_application).
        ws['B1'] = 50
        ws['G1'] = '=B1+1'
        saved = os.path.join(OUT, 'values-openpyxl.xlsx')
        wb.save(saved)
        ws2 = openpyxl.load_workbook(saved)['Values']
        self.assertEqual(ws2['B1'].value, 50)
        self.assertEqual(ws2['G1'].value, '=B1+1')
        self.assertEqual(ws2['A1'].value, 'hello')
        self.assertEqual(ws2['A8'].hyperlink.target, 'https://example.com/path?q=1')
        self.assertIn('A5:C6', [str(r) for r in ws2.merged_cells.ranges])


if __name__ == '__main__':
    unittest.main()
