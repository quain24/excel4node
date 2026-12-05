"""Excel profiles simulated by the harness.

legacy  - what excel4node targets today. Derived from the code (see README "Profiles"):
          ECMA-376 2nd edition transitional SpreadsheetML, with x14ac (Excel 2010) and x15 (Excel 2013)
          namespaces declared as mc:Ignorable. The file must therefore be valid for the oldest consumer
          (Office2007) and for the newest namespace it declares (Office2013).
o365    - Microsoft 365 (current Excel). Validated with the SDK's Microsoft365 file format version, and
          formulas are checked against the Microsoft 365 function catalogue (future functions must carry
          the _xlfn. prefix in the file, otherwise Excel shows #NAME?).
"""
PROFILES = {
    'legacy': {
        'validator_versions': ['Office2007', 'Office2013'],
        'allow_future_functions': False,
    },
    'o365': {
        'validator_versions': ['Microsoft365'],
        'allow_future_functions': True,
    },
}
