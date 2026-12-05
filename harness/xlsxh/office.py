"""Layer 4 - behavioural simulation with headless LibreOffice Calc (UNO).

Simulates what a spreadsheet application does with a file: open, recalculate, read values, edit
(values, formulas, rows, sheets), save, close and re-open.

Limitations (documented in README): LibreOffice is not Excel. It is used as an independent consumer
and calculation engine; Excel-specific repair behaviour is covered by layers 1-2 instead.
"""
import os
import shutil
import subprocess
import tempfile
import time
import uuid

import uno
from com.sun.star.beans import PropertyValue

XLSX_FILTER = 'Calc Office Open XML'


def _pv(name, value):
    p = PropertyValue()
    p.Name = name
    p.Value = value
    return p


class Office:
    """One headless soffice process. Use as a context manager; open many documents with it."""

    def __init__(self):
        self.profile = tempfile.mkdtemp(prefix='.lo-profile-')
        self.pipe = 'xlsxh_' + uuid.uuid4().hex
        self.proc = None
        self.desktop = None

    def __enter__(self):
        self.proc = subprocess.Popen(
            ['soffice', '--headless', '--invisible', '--norestore', '--nologo', '--nodefault',
             '-env:UserInstallation=' + uno.systemPathToFileUrl(self.profile),
             f'--accept=pipe,name={self.pipe};urp;'],
            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver', local)
        deadline = time.time() + 60
        while True:
            try:
                ctx = resolver.resolve(f'uno:pipe,name={self.pipe};urp;StarOffice.ComponentContext')
                break
            except Exception:
                if time.time() > deadline or self.proc.poll() is not None:
                    raise RuntimeError('could not start/connect to headless LibreOffice')
                time.sleep(0.3)
        self.desktop = ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)
        return self

    def __exit__(self, *exc):
        try:
            self.desktop.terminate()
        except Exception:
            pass
        try:
            self.proc.wait(timeout=30)
        except subprocess.TimeoutExpired:
            self.proc.kill()
        shutil.rmtree(self.profile, ignore_errors=True)

    def open(self, path):
        doc = self.desktop.loadComponentFromURL(uno.systemPathToFileUrl(os.path.abspath(path)), '_blank', 0,
                                                (_pv('Hidden', True), _pv('ReadOnly', False)))
        if doc is None:
            raise RuntimeError(f'LibreOffice could not open {path}')
        return Document(doc)


class Document:
    def __init__(self, doc):
        self.doc = doc

    # --- reading -------------------------------------------------------------------------------
    def sheet_names(self):
        return list(self.doc.Sheets.ElementNames)

    def sheet(self, name):
        return self.doc.Sheets.getByName(name)

    def cell(self, sheet, ref):
        c = self.sheet(sheet).getCellRangeByName(ref)
        kind = {'EMPTY': 'empty', 'VALUE': 'value', 'TEXT': 'text', 'FORMULA': 'formula'}[c.Type.value]
        return {
            'type': kind,
            'formula': c.getFormula() if kind == 'formula' else None,
            'value': c.getValue(),
            'string': c.getString(),
            'error': c.getError(),
        }

    def is_merged(self, sheet, rng):
        return self.sheet(sheet).getCellRangeByName(rng).getIsMerged()

    def chart_count(self, sheet):
        return self.sheet(sheet).getCharts().getCount()

    def image_count(self, sheet):
        # Count only pictures: the draw page also holds chart OLE shapes and, once a note's
        # annotation shape has been accessed, its caption shape.
        page = self.sheet(sheet).DrawPage
        return sum(1 for i in range(page.getCount())
                   if page.getByIndex(i).ShapeType == 'com.sun.star.drawing.GraphicObjectShape')

    def annotations(self, sheet):
        anns = self.sheet(sheet).getAnnotations()
        out = {}
        for i in range(anns.getCount()):
            a = anns.getByIndex(i)
            pos = a.getPosition()
            ref = self.sheet(sheet).getCellByPosition(pos.Column, pos.Row).AbsoluteName.split('.')[-1].replace('$', '')
            out[ref] = a.getAnnotationShape().getString()  # a.getString() is empty for hidden notes
        return out

    def validation_type(self, sheet, ref):
        return self.sheet(sheet).getCellRangeByName(ref).Validation.Type.value

    def cell_style(self, sheet, ref):
        c = self.sheet(sheet).getCellRangeByName(ref)
        return {
            'bold': c.CharWeight >= 150,
            'italic': c.CharPosture.value != 'NONE',
            'font': c.CharFontName,
            'size': c.CharHeight,
            'color': c.CharColor,
            'bg': c.CellBackColor,
            'number_format': self.doc.NumberFormats.getByKey(c.NumberFormat).FormatString,
            'wrap': c.IsTextWrapped,
        }

    def column_hidden(self, sheet, index0):
        return not self.sheet(sheet).Columns.getByIndex(index0).IsVisible

    def row_hidden(self, sheet, index0):
        return not self.sheet(sheet).Rows.getByIndex(index0).IsVisible

    # --- editing -------------------------------------------------------------------------------
    def recalc(self):
        self.doc.calculateAll()

    def set_number(self, sheet, ref, value):
        self.sheet(sheet).getCellRangeByName(ref).setValue(value)

    def set_string(self, sheet, ref, value):
        self.sheet(sheet).getCellRangeByName(ref).setString(value)

    def set_formula(self, sheet, ref, formula):
        self.sheet(sheet).getCellRangeByName(ref).setFormula(formula)

    def insert_rows(self, sheet, index0, count=1):
        self.sheet(sheet).Rows.insertByIndex(index0, count)

    def delete_rows(self, sheet, index0, count=1):
        self.sheet(sheet).Rows.removeByIndex(index0, count)

    def insert_columns(self, sheet, index0, count=1):
        self.sheet(sheet).Columns.insertByIndex(index0, count)

    def rename_sheet(self, old, new):
        self.sheet(old).setName(new)

    def add_sheet(self, name):
        self.doc.Sheets.insertNewByName(name, self.doc.Sheets.getCount())

    def set_bold(self, sheet, ref):
        self.sheet(sheet).getCellRangeByName(ref).CharWeight = 150.0

    # --- persistence ---------------------------------------------------------------------------
    def save_as(self, path):
        self.doc.storeToURL(uno.systemPathToFileUrl(os.path.abspath(path)), (_pv('FilterName', XLSX_FILTER),))

    def close(self):
        self.doc.close(True)
