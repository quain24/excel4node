"""Generate xlsxh/function_catalog.json from two independent, installed sources.

legacy functions : openpyxl.utils.FORMULAE (functions known to the Excel 2007/2010 file format)
future functions : xlsxwriter Worksheet._prepare_formula - every function that Excel stores with the
                   _xlfn. (and for FILTER/SORT also _xlws.) prefix.
Run:  python3 tools/gen_catalog.py
"""
import inspect, json, re, os
import openpyxl, xlsxwriter
from openpyxl.utils import FORMULAE
import xlsxwriter.worksheet as w

src = inspect.getsource(w.Worksheet._prepare_formula)
pat = re.compile(r're\.sub\(r"\\b?\\?([A-Z][A-Z0-9.]*)\\\(", "(_xlfn\.(?:_xlws\.)?)[A-Z0-9.]+\(')
future = {}
for m in pat.finditer(src):
    future[m.group(1)] = m.group(2)
assert {'XLOOKUP', 'FILTER', 'CONCAT'} <= set(future), 'extraction failed'
out = {
    'provenance': {'openpyxl': openpyxl.__version__, 'xlsxwriter': xlsxwriter.__version__},
    'legacy': sorted(FORMULAE - set(future)),
    'future': dict(sorted(future.items())),
}
path = os.path.join(os.path.dirname(__file__), '..', 'xlsxh', 'function_catalog.json')
with open(path, 'w') as fh:
    json.dump(out, fh, indent=1)
print('legacy', len(out['legacy']), 'future', len(out['future']),
      'overlap openpyxl/future', sorted(FORMULAE & set(future)))
