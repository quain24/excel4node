# Changelog

## 2.0.0

### Breaking changes
- `writeToBuffer()` and `write()` return a promise that never rejects and resolves with a result object:
  `writeToBuffer()` → `{ ok: true, buffer }` or `{ ok: false, error }`;
  `write()` → `{ ok: true, fileName, stats }` (`{ ok: true, fileName }` for HTTP responses) or `{ ok: false, error }`.
  Replace `const buffer = await wb.writeToBuffer()` with `const { ok, buffer, error } = await wb.writeToBuffer()`.
- Errors are `xl.WorkbookError` objects with `message`, `code` (`E4N_GENERATE`, `E4N_WRITE`, `E4N_HANDLER`),
  `fileName` and `cause`. The `write()` callback receives such an error instead of a stack string.
- Node.js 24 or later is required (`engines.node >= 24`).
- The package ships its source directly: `main` is `./source/index.js`. The Babel-built `distribution/` folder is gone, so deep imports from `excel4node/distribution/...` must change to `excel4node/source/...`. Only `source/` is published.
- Invalid input now fails early with a TypeError:
  - `font.vertAlign` other than `baseline`, `superscript`, `subscript`
  - data validation formulas that are not strings or numbers
  - image types without a known content type
  - measures such as `'1x5in'` or `'abc2cm'` (image offsets and `pageSetup.paperHeight`/`paperWidth`)
- `logLevel: 0` (the default) no longer prints warnings and errors to the console.

### Added
- `compatibility` workbook option: `'legacy'` (default, every Excel version) or `'office365'`. Office 365-only functions throw
  `E4N_COMPATIBILITY` in legacy workbooks. `xl.compatibility.supports()` and the README table describe every function.
- Office 365: newer functions get their `_xlfn.` prefix; spill (dynamic array) formulas; threaded comments; checkboxes in
  cells; images in cells; sparklines; extended data bars; SHA-512 protection by default.
- Every Excel version: `cell.note()` (same as `comment()`), named ranges (`wb.addDefinedName`), internal links (`#Sheet!A1`),
  theme colours for fonts, gradient fills, document properties, workbook protection, tables (`ws.addTable`),
  charts (`ws.addChart`), all conditional formatting types (cellIs, text, blanks, errors, top10, aboveAverage,
  duplicate/unique, colour scales, data bars, icon sets).

### Fixed
- Hyperlinks no longer carry an undeclared `address` attribute (invalid file; openpyxl could not open it).
- Worksheet elements are written in schema order (comments with page setup or images, page breaks with header/footer were invalid).
- Theme colours are written as indexes and the default Office theme is added (previously invalid).
- Writing a workbook twice no longer duplicates `_xlnm.Print_Area`/`_xlnm._FilterDatabase`; the filter range reflects the data at write time.
- Generation errors no longer leave `writeToBuffer()`/`write()` unsettled with a crashed process; they are returned as results.
- `write(fileName)` without a handler reports file errors to the logger instead of crashing; the HTTP error response uses status 500.
- `font.vertAlign` is written to styles.
- `border.outline` draws only the outer edges of the range and no longer changes the caller's style object.
- `setSelectedTab()` sets the active tab so the selected sheet opens.
- `xl.CellComment` export was undefined.
- Conditional formatting accepts a Style, a style options object or no style, and no longer changes the caller's options.
- `pageSetup.firstPageNumber` is validated as an integer (README), not a boolean.
- Freezing only rows or only columns sets the matching active pane.
- `workbookView` options set to `false` (e.g. `showSheetTabs`) are written.
- An image offset of `'.5mm'` is 0.5 mm (was 5 mm).
- No `fs.R_OK` deprecation warning on Node 24.
- `sample.js`: line totals and the amount due formula.

### Dependencies
- Removed: `mime`, `uuid`, `lodash.get`, `lodash.isequal`, `lodash.isundefined`, `lodash.reduce`, `lodash.uniqueid` (replaced by built-ins).
- Updated: `image-size` 2.1, `jszip` 3.10.2.
- Development: tests use `node:test` and c8; Babel, nyc, tape, tape-promise, xpath.js and source-map-support removed; ESLint 10 added.
