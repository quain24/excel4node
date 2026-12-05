"""Reference ("known good") workbooks for the harness self-tests, produced by XlsxWriter, an
independent writer that targets Excel fidelity. Expected values are stated by hand next to the data.
"""
import os
import struct
import zlib

import xlsxwriter


def tiny_png(path, w=4, h=3):
    raw = b''.join(b'\x00' + b'\xff\x00\x00' * w for _ in range(h))

    def chunk(t, d):
        return struct.pack('>I', len(d)) + t + d + struct.pack('>I', zlib.crc32(t + d) & 0xffffffff)
    with open(path, 'wb') as fh:
        fh.write(b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 2, 0, 0, 0))
                 + chunk(b'IDAT', zlib.compress(raw)) + chunk(b'IEND', b''))
    return path


# Data + formulas with hand-computed expected results (used by LibreOffice self-tests).
DATA = [  # A: item, B: qty, C: price
    ('apple', 3, 1.5),
    ('pear', 5, 2.0),
    ('plum', 2, 4.25),
]
FORMULAS = {  # cell: (formula, expected value)
    'E1': ('SUM(B1:B3)', 10),
    'E2': ('AVERAGE(C1:C3)', (1.5 + 2.0 + 4.25) / 3),
    'E3': ('SUMPRODUCT(B1:B3,C1:C3)', 3 * 1.5 + 5 * 2.0 + 2 * 4.25),
    'E4': ('IF(E1>5,"big","small")', 'big'),
    'E5': ('VLOOKUP("pear",A1:C3,3,FALSE)', 2.0),
    'E6': ('INDEX(C1:C3,MATCH("plum",A1:A3,0))', 4.25),
    'E7': ('COUNTIF(B1:B3,">2")', 2),
    'E8': ('ROUND(E2,2)', 2.58),
    'E9': ('CONCATENATE(A1,"-",A2)', 'apple-pear'),
    'E10': ('MAX(B1:B3)-MIN(B1:B3)', 3),
}


def basic(path, img_dir):
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet('Data')
    bold = wb.add_format({'bold': True, 'bg_color': '#FFFF00', 'num_format': '0.00'})
    for i, (a, b, c) in enumerate(DATA):
        ws.write_string(i, 0, a)
        ws.write_number(i, 1, b)
        ws.write_number(i, 2, c, bold)
    for ref, (formula, _) in FORMULAS.items():
        ws.write_formula(ref, '=' + formula)
    ws.merge_range('G1:H2', 'merged')
    ws.write_comment('A1', 'a note')
    ws.data_validation('B5', {'validate': 'list', 'source': ['x', 'y']})
    ws.conditional_format('B1:B3', {'type': 'cell', 'criteria': '>', 'value': 2, 'format': bold})
    ws.write_url('A6', 'https://example.com', string='link')
    ws.insert_image('J1', tiny_png(os.path.join(img_dir, 'px.png')))
    ws.set_column('A:A', 20)
    ws.freeze_panes(1, 0)
    wb.define_name('Items', '=Data!$A$1:$A$3')
    wb.add_worksheet('Other').write_formula('A1', '=Data!B1*2')
    wb.close()
    return path


def chart(path):
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet('Chart')
    ws.write_column('A1', [1, 4, 9, 16])
    for kind in ('column', 'line'):
        ch = wb.add_chart({'type': kind})
        ch.add_series({'values': '=Chart!$A$1:$A$4', 'name': kind})
        ws.insert_chart('C1' if kind == 'column' else 'C20', ch)
    wb.close()
    return path


def o365(path):
    """Microsoft 365 features: future functions (prefixed by XlsxWriter) and a dynamic array formula."""
    wb = xlsxwriter.Workbook(path, {'use_future_functions': True})
    ws = wb.add_worksheet('M365')
    ws.write_column('A1', [3, 1, 2, 3])
    ws.write_formula('C1', '=CONCAT("a","b")')
    ws.write_formula('C2', '=XLOOKUP(2,A1:A4,A1:A4)')
    ws.write_dynamic_array_formula('D1', '=UNIQUE(A1:A4)')
    wb.close()
    return path


def office365_feature(name, out_dir):
    """XlsxWriter reference file for one Office 365 feature (written to out_dir/<name>.xlsx)."""
    path = os.path.join(out_dir, f'{name}.xlsx')
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet('S')
    ws.write_column('A1', [3, 1, 2, 5])
    if name == 'sparkline':
        ws.add_sparkline('B1', {'range': 'S!A1:A4'})
    elif name == 'databar':
        ws.conditional_format('A1:A4', {'type': 'data_bar', 'bar_solid': True, 'bar_negative_color': '#FF0000'})
    elif name == 'checkbox':
        ws.insert_checkbox('C1', True)
    elif name == 'embedimage':
        ws.embed_image('C1', tiny_png(os.path.join(out_dir, 'embed.png')))
    else:
        raise ValueError(name)
    wb.close()
    return path


def tables(path):
    """Two tables (XlsxWriter): Sales with totals row and a calculated column, and Plain."""
    wb = xlsxwriter.Workbook(path)
    ws = wb.add_worksheet('S')
    ws.add_table('B2:E5', {'name': 'Sales', 'data': [['apple', 3, 1.5], ['pear', 5, 2.0]], 'total_row': True,
                           'columns': [{'header': 'Item', 'total_string': 'Total'}, {'header': 'Qty', 'total_function': 'sum'},
                                       {'header': 'Price', 'total_function': 'average'},
                                       {'header': 'Value', 'formula': '=[@Qty]*[@Price]', 'total_function': 'sum'}]})
    ws.add_table('G2:H4', {'name': 'Plain', 'columns': [{'header': 'A'}, {'header': 'B'}]})
    wb.close()
    return path


THREAD_ID = '{AAAAAAAA-BBBB-4CCC-8DDD-EEEEEEEEEEEE}'
REPLY_ID = '{AAAAAAAA-BBBB-4CCC-8DDD-FFFFFFFFFFFF}'
PERSON_ID = '{11111111-2222-4333-8444-555555555555}'


def threaded_comment(path, tmp_dir):
    """Threaded comment reference built by the harness (no offline Excel file exists): an XlsxWriter note
    turned into the legacy note of a thread, plus threadedComments and persons parts. Valid per the
    Open XML SDK (Microsoft365)."""
    from . import inject
    base = os.path.join(tmp_dir, 'tc-base.xlsx')
    wb = xlsxwriter.Workbook(base)
    ws = wb.add_worksheet('S')
    ws.write('A1', 'x')
    ws.write_comment('A1', 'legacy text', {'author': f'tc={THREAD_ID}'})
    wb.close()
    ns = 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments'
    main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    tc = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><ThreadedComments xmlns="{ns}" xmlns:x="{main}">'
          f'<threadedComment ref="A1" dT="2024-01-01T10:00:00.00" personId="{PERSON_ID}" id="{THREAD_ID}"><text>Hello</text></threadedComment>'
          f'<threadedComment ref="A1" dT="2024-01-01T11:00:00.00" personId="{PERSON_ID}" id="{REPLY_ID}" parentId="{THREAD_ID}"><text>Reply</text></threadedComment>'
          '</ThreadedComments>')
    persons = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><personList xmlns="{ns}" xmlns:x="{main}">'
               f'<person displayName="Ann" id="{PERSON_ID}" userId="Ann" providerId="None"/></personList>')

    def edit(parts):
        parts['xl/threadedComments/threadedComment1.xml'] = tc.encode()
        parts['xl/persons/person.xml'] = persons.encode()
        ct = parts['[Content_Types].xml'].decode()
        parts['[Content_Types].xml'] = ct.replace('</Types>',
            '<Override PartName="/xl/threadedComments/threadedComment1.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml"/>'
            '<Override PartName="/xl/persons/person.xml" ContentType="application/vnd.ms-excel.person+xml"/></Types>').encode()
        r = parts['xl/worksheets/_rels/sheet1.xml.rels'].decode()
        parts['xl/worksheets/_rels/sheet1.xml.rels'] = r.replace('</Relationships>',
            '<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/></Relationships>').encode()
        w = parts['xl/_rels/workbook.xml.rels'].decode()
        parts['xl/_rels/workbook.xml.rels'] = w.replace('</Relationships>',
            '<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"/></Relationships>').encode()
    return inject.rewrite(base, path, edit)
