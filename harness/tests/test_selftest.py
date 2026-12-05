"""Harness self-tests: the harness must accept known-good files and catch every injected fault
before its verdicts on excel4node output can be trusted."""
import math
import os
import shutil
import tempfile
import time
import unittest
import zipfile

from xlsxh import api, fixtures, inject
from xlsxh.normalize import snapshot
from xlsxh.office import Office

TMP = None
BASIC = CHART = O365 = None


def setUpModule():
    global TMP, BASIC, CHART, O365
    TMP = tempfile.mkdtemp(prefix='xlsxh-selftest-')
    BASIC = fixtures.basic(os.path.join(TMP, 'basic.xlsx'), TMP)
    CHART = fixtures.chart(os.path.join(TMP, 'chart.xlsx'))
    O365 = fixtures.o365(os.path.join(TMP, 'o365.xlsx'))


def tearDownModule():
    shutil.rmtree(TMP, ignore_errors=True)


def codes(findings):
    return {f'{f.layer}:{f.code}' for f in findings}


class StaticLayers(unittest.TestCase):
    """Harness self-test: static layers (package, schema, rules)"""
    def test_reference_files_have_no_findings(self):
        """Known-good reference files (incl. charts) pass both profiles"""
        for path in (BASIC, CHART):
            for profile in ('legacy', 'o365'):
                with self.subTest(path=os.path.basename(path), profile=profile):
                    self.assertEqual(api.summary(api.inspect(path, profile)), 'no findings')
        self.assertEqual(api.summary(api.inspect(O365, 'o365')), 'no findings')

    def test_future_functions_are_rejected_in_legacy_profile(self):
        """Office 365 functions and spill formulas are flagged in the legacy profile"""
        findings = api.inspect(O365, 'legacy')
        self.assertEqual(codes(findings), {'rules:future-function-in-legacy', 'rules:office365-only-in-legacy'})
        self.assertEqual(len([f for f in findings if f.code == 'future-function-in-legacy']), 3)  # CONCAT, XLOOKUP, UNIQUE
        office365 = sorted(f.message for f in findings if f.code == 'office365-only-in-legacy')
        # XlsxWriter writes XLOOKUP (C2) and UNIQUE (D1) as spill formulas
        self.assertEqual(office365, ['cell M365!C2 has attribute cm (Office 365 cell metadata)',
                                     'cell M365!D1 has attribute cm (Office 365 cell metadata)',
                                     'part xl/metadata.xml is Office 365 only (spill formulas / rich values)'])

    def test_office365_reference_features_are_flagged_in_legacy_profile(self):
        """Sparklines, extended data bars, checkboxes and in-cell images are flagged in legacy"""
        for name, expected in [('sparkline', 'sparklines'), ('databar', 'extended conditional formatting'),
                               ('checkbox', 'featurePropertyBag'), ('embedimage', 'richData')]:
            with self.subTest(feature=name):
                path = fixtures.office365_feature(name, TMP)
                self.assertEqual(api.summary(api.inspect(path, 'o365')), 'no findings')
                messages = [f.message for f in api.inspect(path, 'legacy') if f.code == 'office365-only-in-legacy']
                self.assertTrue(any(expected in m for m in messages), messages)

    # (description, edit, expected finding code prefix, profile)
    FAULTS = [
        ('malformed xml', inject.sub('xl/workbook.xml', '</workbook>', ''), 'package:malformed-xml'),
        ('part without content type', inject.add('xl/extra.bin', b'x'), 'package:no-content-type'),
        ('orphan part', inject.add('xl/extra.xml', b'<x/>'), 'package:orphan-part'),
        ('dangling relationship', inject.sub('xl/_rels/workbook.xml.rels', 'worksheets/sheet2.xml', 'worksheets/missing.xml'), 'package:dangling-rel'),
        ('unresolved r:id', inject.sub('xl/workbook.xml', 'r:id="rId2"', 'r:id="rId99"'), 'package:unresolved-rid'),
        ('duplicate defined name', inject.sub('xl/workbook.xml', r'(<definedName [^>]*>[^<]*</definedName>)', r'\1\1'), 'rules:defined-name-duplicate'),
        ('shared string index out of range', inject.sub('xl/worksheets/sheet1.xml', r'(<c r="A1"[^>]*t="s"[^>]*><v>)0(</v>)', r'\g<1>999\2'), 'rules:sst-index'),
        ('style index out of range', inject.sub('xl/worksheets/sheet1.xml', r'(<c r="C1" )s="\d+"', r'\1s="99"'), 'rules:style-index'),
        ('invalid sheet name', inject.sub('xl/workbook.xml', 'name="Other"', 'name="Oth:er"'), 'rules:sheet-name-chars'),
        ('duplicate sheet name', inject.sub('xl/workbook.xml', 'name="Other"', 'name="DATA"'), 'rules:sheet-name-duplicate'),
        ('overlapping merge', inject.sub('xl/worksheets/sheet1.xml', r'(<mergeCell ref="G1:H2"/>)', r'\1<mergeCell ref="H2:I3"/>'), 'rules:merge-overlap'),
        ('unprefixed future function', inject.sub('xl/worksheets/sheet1.xml', r'<f>SUM\(B1:B3\)</f>', '<f>XLOOKUP(1,B1:B3,B1:B3)</f>'), 'rules:future-function-unprefixed'),
        ('unknown function', inject.sub('xl/worksheets/sheet1.xml', r'<f>SUM\(B1:B3\)</f>', '<f>SUMM(B1:B3)</f>'), 'rules:unknown-function'),
        ('rows out of order', inject.sub('xl/worksheets/sheet1.xml', r'<row r="3"', '<row r="1"'), 'rules:row-order'),
        ('duplicate cell in row', inject.sub('xl/worksheets/sheet1.xml', r'(<c r="B1"[^>]*>.*?</c>)', r'\1\1'), 'rules:cell-order'),
        ('conditional format dxf out of range', inject.sub('xl/worksheets/sheet1.xml', r'dxfId="0"', 'dxfId="9"'), 'rules:dxf-index'),
        ('theme colour not an integer', inject.sub('xl/styles.xml', r'<color theme="1"/>', '<color theme="accent 1"/>'), 'schema:Office2007:Schema:Sch_AttributeValueDataTypeDetailed'),
        ('spill cell without metadata part', inject.sub('xl/worksheets/sheet1.xml', r'<c r="E1"([^>]*)><f>SUM\(B1:B3\)</f>', r'<c r="E1"\1 cm="1"><f t="array" ref="E1">SUM(B1:B3)</f>'), 'rules:spill-metadata'),
        ('element out of schema order', inject.sub('xl/worksheets/sheet1.xml', r'(<sheetData>)', r'<pageMargins left="1" right="1" top="1" bottom="1" header="1" footer="1"/>\1'), 'schema:Office2007:Schema:Sch_UnexpectedElementContentExpectingComplex'),
    ]

    def test_injected_faults_are_detected(self):
        """Each of 18 injected faults is caught by its layer"""
        for i, (desc, edit, expected) in enumerate(self.FAULTS):
            with self.subTest(fault=desc):
                bad = inject.rewrite(BASIC, os.path.join(TMP, f'fault{i}.xlsx'), edit)
                found = codes(api.inspect(bad, 'legacy'))
                self.assertTrue(any(c.startswith(expected) for c in found), f'{expected} not in {found}')

    TABLE_FAULTS = [
        ('duplicate table name', inject.sub('xl/tables/table2.xml', 'name="Plain" displayName="Plain"', 'name="SALES" displayName="SALES"'), 'rules:table-name'),
        ('duplicate table id', inject.sub('xl/tables/table2.xml', ' id="2"', ' id="1"'), 'rules:table-id'),
        ('header cell differs from column name', inject.sub('xl/tables/table1.xml', 'name="Qty"', 'name="Quantity"'), 'rules:table-header'),
        ('column count differs from range', inject.sub('xl/tables/table2.xml', r'<tableColumn id="2"[^>]*/>', ''), 'rules:table-columns'),
        ('overlapping tables', inject.sub('xl/tables/table2.xml', 'ref="G2:H4"', 'ref="E2:F4"'), 'rules:table-overlap'),
    ]

    def test_table_faults_are_detected(self):
        """Reference tables pass; each of 5 table faults is caught"""
        good = fixtures.tables(os.path.join(TMP, 'tables.xlsx'))
        self.assertEqual(api.summary(api.inspect(good, 'legacy', layers=('package', 'rules'))), 'no findings')
        for i, (desc, edit, expected) in enumerate(self.TABLE_FAULTS):
            with self.subTest(fault=desc):
                bad = inject.rewrite(good, os.path.join(TMP, f'tfault{i}.xlsx'), edit)
                found = codes(api.inspect(bad, 'legacy', layers=('package', 'rules')))
                self.assertTrue(any(c.startswith(expected) for c in found), f'{expected} not in {found}')

    def test_threaded_comment_faults_are_detected(self):
        """Reference thread passes (SDK + rules); each of 4 thread faults is caught"""
        good = fixtures.threaded_comment(os.path.join(TMP, 'thread.xlsx'), TMP)
        self.assertEqual(api.summary(api.inspect(good, 'o365')), 'no findings')
        faults = [
            ('unknown person', inject.sub('xl/persons/person.xml', fixtures.PERSON_ID, '{99999999-2222-4333-8444-555555555555}'), 'rules:threaded-comment'),
            ('reply to a missing thread', inject.sub('xl/threadedComments/threadedComment1.xml', f'parentId="{fixtures.THREAD_ID}"', 'parentId="{00000000-0000-4000-8000-000000000000}"'), 'rules:threaded-comment'),
            ('no legacy note for the thread', inject.sub('xl/comments1.xml', 'tc=', 'somebody'), 'rules:threaded-comment'),
            ('invalid date (schema)', inject.sub('xl/threadedComments/threadedComment1.xml', 'dT="2024-01-01T10:00:00.00"', 'dT="yesterday"'), 'schema:Microsoft365'),
        ]
        for i, (desc, edit, expected) in enumerate(faults):
            with self.subTest(fault=desc):
                bad = inject.rewrite(good, os.path.join(TMP, f'thfault{i}.xlsx'), edit)
                found = codes(api.inspect(bad, 'o365'))
                self.assertTrue(any(c.startswith(expected) for c in found), f'{expected} not in {found}')

    def test_not_a_zip_is_reported(self):
        """A file that is not a zip is reported"""
        bad = os.path.join(TMP, 'notzip.xlsx')
        with open(bad, 'wb') as fh:
            fh.write(b'not a zip')
        self.assertIn('package:bad-zip', codes(api.inspect(bad, 'legacy', layers=('package', 'rules'))))


class GoldenNormalisation(unittest.TestCase):
    """Harness self-test: golden snapshots"""
    def test_snapshot_is_stable_across_regeneration_and_sensitive_to_content(self):
        """Snapshots ignore timestamps but catch content changes"""
        a = fixtures.chart(os.path.join(TMP, 'g1.xlsx'))
        time.sleep(1.1)  # core.xml timestamps have second resolution
        b = fixtures.chart(os.path.join(TMP, 'g2.xlsx'))
        with zipfile.ZipFile(a) as za, zipfile.ZipFile(b) as zb:
            self.assertNotEqual(za.read('docProps/core.xml'), zb.read('docProps/core.xml'))
        self.assertEqual(snapshot(a), snapshot(b))
        c = inject.rewrite(a, os.path.join(TMP, 'g3.xlsx'), inject.sub('xl/worksheets/sheet1.xml', r'<v>16</v>', '<v>17</v>'))
        self.assertNotEqual(snapshot(a), snapshot(c))


class LibreOfficeLayer(unittest.TestCase):
    """Harness self-test: LibreOffice application layer"""
    @classmethod
    def setUpClass(cls):
        cls.office = Office().__enter__()

    @classmethod
    def tearDownClass(cls):
        cls.office.__exit__(None, None, None)

    def assertCellEquals(self, doc, sheet, ref, expected):
        cell = doc.cell(sheet, ref)
        self.assertEqual(cell['error'], 0, f'{sheet}!{ref} has error {cell}')
        if isinstance(expected, str):
            self.assertEqual(cell['string'], expected, f'{sheet}!{ref}')
        else:
            self.assertTrue(math.isclose(cell['value'], expected, rel_tol=1e-9), f'{sheet}!{ref}: {cell["value"]} != {expected}')

    def test_formulas_calculate_to_hand_computed_values(self):
        """Formulas calculate to hand-computed values"""
        doc = self.office.open(BASIC)
        try:
            doc.recalc()
            for ref, (_, expected) in fixtures.FORMULAS.items():
                with self.subTest(ref=ref):
                    self.assertCellEquals(doc, 'Data', ref, expected)
            self.assertCellEquals(doc, 'Other', 'A1', 6)
        finally:
            doc.close()

    def test_features_are_visible_to_the_application(self):
        """Merges, notes, validation, images, styles, charts visible"""
        doc = self.office.open(BASIC)
        try:
            self.assertTrue(doc.is_merged('Data', 'G1:H2'))
            self.assertEqual(doc.annotations('Data'), {'A1': 'a note'})
            self.assertEqual(doc.validation_type('Data', 'B5'), 'LIST')
            self.assertEqual(doc.image_count('Data'), 1)
            style = doc.cell_style('Data', 'C1')
            self.assertTrue(style['bold'])
            self.assertEqual(style['bg'], 0xFFFF00)
            self.assertEqual(style['number_format'], '0.00')
        finally:
            doc.close()
        doc = self.office.open(CHART)
        try:
            self.assertEqual(doc.chart_count('Chart'), 2)
        finally:
            doc.close()

    def test_edit_save_close_reopen_round_trip(self):
        """Edit, save, close, re-open keeps data, shifts references"""
        doc = self.office.open(BASIC)
        saved = os.path.join(TMP, 'edited.xlsx')
        try:
            doc.set_number('Data', 'B1', 10)            # edit a value -> dependants recalc
            doc.recalc()
            self.assertCellEquals(doc, 'Data', 'E1', 17)
            doc.insert_rows('Data', 0, 1)               # structural edit -> references shift
            self.assertEqual(doc.cell('Data', 'E2')['formula'], '=SUM(B2:B4)')
            doc.rename_sheet('Data', 'Renamed')         # cross-sheet references follow the rename
            self.assertEqual(doc.cell('Other', 'A1')['formula'], '=$Renamed.B2*2')
            doc.add_sheet('Added')
            doc.set_formula('Added', 'A1', '=SUM(Renamed.B2:B4)')
            doc.set_bold('Renamed', 'A2')
            doc.save_as(saved)
        finally:
            doc.close()
        doc = self.office.open(saved)
        try:
            doc.recalc()
            self.assertEqual(doc.sheet_names(), ['Renamed', 'Other', 'Added'])
            self.assertCellEquals(doc, 'Renamed', 'E2', 17)
            self.assertCellEquals(doc, 'Added', 'A1', 17)
            self.assertCellEquals(doc, 'Other', 'A1', 20)
            self.assertTrue(doc.is_merged('Renamed', 'G2:H3'))
            self.assertEqual(doc.annotations('Renamed'), {'A2': 'a note'})
            self.assertTrue(doc.cell_style('Renamed', 'A2')['bold'])
        finally:
            doc.close()

    def test_chart_survives_save_and_reopen(self):
        """Charts survive save and re-open"""
        doc = self.office.open(CHART)
        saved = os.path.join(TMP, 'chart-resaved.xlsx')
        try:
            doc.save_as(saved)
        finally:
            doc.close()
        doc = self.office.open(saved)
        try:
            self.assertEqual(doc.chart_count('Chart'), 2)
        finally:
            doc.close()

    def test_unopenable_file_raises(self):
        """A corrupt file is reported as not openable"""
        bad = os.path.join(TMP, 'garbage.xlsx')
        with open(bad, 'wb') as fh:
            fh.write(b'PK\x03\x04garbage')
        with self.assertRaises(RuntimeError):
            self.office.open(bad)


if __name__ == '__main__':
    unittest.main()
