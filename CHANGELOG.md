# Changelog

🇬🇧 English · [🇷🇺 Русский](CHANGELOG.ru.md)

<!-- NOTE for maintainers: this file exists in two languages.
     When editing CHANGELOG.md, please update CHANGELOG.ru.md accordingly. -->

All notable changes to this project are documented in this file.

This file starts at version 3.2.0; for earlier history see the
[releases page](https://github.com/aVadim483/fast-excel-reader/releases).

## 5.1.2 — 2026-12-31

### Fixed

* XLSX column width ranges are limited to columns A–XFD, even when a file
  declares a larger range. This also applies when reading row heights.
* XLSX and XLS date formatters now handle 1 January 1970 at midnight UTC
  correctly, including custom formatters that receive timestamp `0`.
* XLSX and XLS readers preserve the original cell value when a date would
  overflow the PHP integer timestamp range.
* XLSX numeric cells containing zero in scientific notation, such as `0E+00`
  or `0e-5`, now return a number. Text cells keep their original content.

## 5.1.1 — 2026-12-31

### Fixed

* XLSX and XLS readers now keep numeric values such as `12.5` with the format
  `0.00" mm"` instead of converting them to dates. Thanks to @ScrolListry
  for [#54](https://github.com/aVadim483/fast-excel-reader/pull/54).
* Locale-prefixed dates such as `[$-409]d;0` remain dates when later sections
  contain numeric placeholders. The locale check also recognizes `General` in any case.

## 5.1.0 — 2026-12-07

### Added

* `isRowHidden()` and `isColumnHidden()` for OOXML sheets, including column ranges
  and default row visibility. `skipHiddenRows()` optionally filters rows during reads.
* `getProtection()` and `isProtected()` on OOXML sheets and workbooks.

### Fixed

* OOXML row attributes are read independently for each sheet, including rows outside
  the current read area. Column attribute lookup resolves the entire declared range.

## 5.0.0 — 2026-11-13

### Added

* Streaming ODS books/sheets with shared reading APIs, repeated rows/cells, merged
  ranges, typed values and cached formula results. Dates without a timezone use UTC;
  raw dates and durations retain ISO text. Full ODS styles/images/formula text are deferred.
* Verified reading of Excel-saved XLSM, XLTX and XLTM through the XLSX reader, including
  VBA-bearing fixtures. Macros are never executed and formulas are not calculated.
* Workbook close()/isClosed(), owned temporary-file cleanup and a reproducible
  heap/temp-disk benchmark in tools/benchmark-reader.php.

### Fixed

* ZIP-backed XML readers use the archive-stream fallback for paths containing
  `#`, `%` or `?`, avoiding ambiguous `zip://` URIs that can fail during reading.
* ODS row limits stop the iterator before converting the next row run. Invalid
  values beyond the limit no longer cause an otherwise completed read to fail;
  repeated rows obey the same limit.

### Migration verification

* An isolated Composer consumer was migrated from 4.5.0 to development snapshot
  `561abac` on Windows/PHP 8.4.19. All 51 recorded scenario results matched strictly;
  another 27 ODS/resource-ownership checks passed. See UPGRADE.md for coverage and limits.

### Breaking changes

* Excel is now an opening facade; XML workbooks are Xlsx\XlsxBook. Migrate new Excel(),
  Excel type hints and subclasses as described in UPGRADE.md.
* openCsv() returns CsvBook. Use openCsvReader() to retain the low-level engine.
* isXlsx() checks supported XML workbook parts/content types instead of any ZIP signature.
  ODS uses isOds()/openOds(); XLSB is rejected explicitly.
* Closing a book is irreversible; new reads and resuming suspended iterators throw.
  PHP >=7.4 remains supported.

## 4.5.0

### Added

* Explicit `openXlsx(): Excel`, `openCsvBook(): CsvBook` and `openCsvReader(): CsvReader`
  factories. CSV factories preserve the constructor options and accept empty CSV files.
* CI coverage for Windows and the lowest supported Composer dependencies.

### Fixed

* Workbook relationship targets are resolved relative to the workbook part without stripping
  leading x/l characters. Absolute package paths and dot segments work; external relationships
  are not opened as internal parts, and paths escaping the package are rejected.
* Both `wrapText="1"` and `wrapText="true"` are recognised.
* String/stream writes detect incomplete writes and reported copy failures, close owned output
  streams even on exceptions, and remove temporary files on unsuccessful opening. Caller-owned
  input streams stay open and are not rewound. ZIP fallback preserves XML parser properties.
* `validate()` restores the libxml error mode, collects this call's XML errors across all parts,
  supports special filenames through the ZIP fallback, and rejects missing required package parts.
  It clears the shared libxml diagnostic buffer before/after the call; it is not schema validation.

### Compatibility and migration

* `openCsv()` continues to return `CsvReader` in 4.x. A return type change to `CsvBook` is
  planned for 5.0. Use `openCsvReader()` for stable low-level access or `openCsvBook()` for
  the book/sheet API. Existing successful reads and factory signatures remain unchanged.
* `ext-dom` is now an explicit Composer requirement: XLSX parsing already uses DOM through
  XMLReader::expand(). CSV/XLS-only installations without DOM must enable it before upgrading.
* PHP remains >=7.4. Successful string/stream temporary files still live until process shutdown;
  this release does not add book-level `close()` or a disk-backed shared string cache.

## 4.4.3

### Fixed

* The cached string result of a formula is decoded like any other string. A calculated cell keeps
  its result in the sheet under the type `str`, and version 4.4.1 taught the reader to turn
  `_xHHHH_` sequences back into the characters they stand for - but only for shared and inline
  strings, so formula results kept coming back escaped. A concatenation carrying a line break,
  `=B1&C1` over cells holding one, returned the literal text `_x000D_` instead of a CR. The type
  such a cell reports is unchanged: a numeric formula result is still cast to int or float, and
  the cell metadata still says `str`.

## 4.4.2

### Fixed

* A number format the file declares itself is no longer mistaken for the builtin format its
  index stands for. The format numbers 14-22, 27-36, 45-47, 50-58 and 71-81 are reserved for
  builtin date formats, several of them localized, so a cell using one carries no format code
  of its own. But a file may register a code for such a number - XLS writers do it routinely,
  1C among them, and a workbook converted from XLS keeps doing it in XLSX - and it has then
  redefined that number. The reader typed such cells by the number alone, so an article number
  like `043`, stored as 43 under the custom pattern `000`, came back as a timestamp of
  1900-02-12 with no error raised. The declared pattern now decides, for the cell value as well
  as for `format-category` of the cell style; a number used without a declaration still means
  the builtin format it always did.

## 4.4.1

### Fixed

* Characters stored as `_xHHHH_` are decoded back to the character they stand for. XML cannot carry
  control characters (and normalizes CR), so a spreadsheet keeps them escaped — a cell holding a CR
  is stored as `_x000D_`, and Excel as well as the sibling `fast-excel-writer` writes it that way.
  The reader used to return the literal text `_x000D_`, so such a value did not survive a write/read
  round trip. Text that literally reads `_xHHHH_` is stored as `_x005F_xHHHH_` and still comes back
  unchanged; both forms are resolved in a single pass, so a decoded value is never decoded twice.
  Requires `avadim/fast-excel-helper` 1.4 or above.

## 4.4.0

### Added

* **Opening a workbook from a string or a stream.** `Excel::openString($content)` reads a workbook
  held in memory (a database BLOB, an HTTP body, an S3/Flysystem read), and `Excel::openStream($stream)`
  reads it from an open stream resource (a URL via `fopen()`, `php://memory`, a Flysystem read stream).
  Both pick the reader by signature exactly like `open()`, so a string/stream carrying XLSX, XLS or CSV
  reads back identically to the same file on disk, and both accept the same `$options` as `open()`.
  The content is copied to a temporary file (honouring `Excel::setTempDir()`), which is removed on
  script shutdown; the stream passed to `openStream()` is not closed. See
  [docs/10-getting-started.md](docs/10-getting-started.md).
* **Reading cell hyperlinks.** `Sheet::getHyperlinks()` returns a sheet's hyperlinks keyed by the
  cell (or range) they are anchored to, each as `['link' => ..., 'location' => ..., 'display' => ...,
  'tooltip' => ...]`. External targets are resolved from the sheet relationships file; internal links
  expose their in-document `location`. A sheet without hyperlinks returns an empty array. See
  [docs/16-sheet-metadata.md](docs/16-sheet-metadata.md).
* **Reading workbook document properties.** `Excel::getProperties()` returns the core
  (`docProps/core.xml`) and application (`docProps/app.xml`) properties as one associative array with
  normalised keys — `creator`, `lastModifiedBy`, `created`, `modified`, `title`, `application`,
  `company`, ... Only the properties present in the file are returned; a workbook without a `docProps`
  part returns an empty array. See [docs/12-advanced-reading.md](docs/12-advanced-reading.md).

## 4.3.0

### Changed

* An empty (zero-byte) file passed to `Excel::open()` now fails up front with a clear "File ... is
  empty" error, instead of being silently opened as a zero-row CSV — `open()` guesses the format by
  signature and an empty file matches none. `Excel::openCsv()` is unchanged and still reads an empty
  file as a valid, zero-row CSV.

## 4.2.0

### Added

* **Reading CSV through `Excel::open()`.** `open()` now opens CSV files too, returning a `Csv\CsvBook`
  — a normal one-sheet workbook that exposes the same `AbstractSheet` reading API (key modes, read
  areas, `withHeader()`, `readColumns()`, ...) as XLSX and XLS. Format is chosen by signature (OLE2 →
  XLS, ZIP → XLSX, otherwise CSV); pass `Excel::open($file, $options)` to configure the CSV reader or
  force it with `['format' => 'csv']`. Through `open()` the default column keys are Excel letters, for
  parity with XLSX. `openCsv()` is unchanged and still returns the low-level `Csv\CsvReader` engine
  (also reachable via `CsvBook::getReader()`). CSV carries no styles, number/date typing, merged cells
  or images; those accessors return empty results instead of throwing. See [docs/20-csv.md](docs/20-csv.md).
* `Excel::isXlsx()` — signature check (`PK\x03\x04`) telling a real XLSX/ZIP package apart from plain
  text, which `open()` then reads as CSV.
* CSV: binary input (a NUL byte, or a high share of control characters) is now rejected up front with a
  clear "file appears to be binary" error instead of failing deep in the parser. UTF-16/UTF-32 text is
  exempt. The new `allow_binary` option (`CsvOptions::setAllowBinary()`) turns the guard off.

### Changed

* `Excel::open(string $file, $options = [])` takes an optional second argument (BC-safe). A file that
  is neither an OLE2 nor a ZIP container is now read as CSV instead of being pushed into the XLSX
  reader (where it used to fail) — a fix in behaviour for non-spreadsheet input.
* A ZIP that is not an XLSX (a DOCX/PPTX, or a plain archive) now fails with a clear "Not an XLSX
  workbook: the ZIP archive has no xl/workbook.xml" message — with a DOCX/PPTX hint — instead of the
  cryptic "Internal file not found: xl/_rels/workbook.xml.rels".

### Fixed

* CSV: an empty file (or one whose length is an exact multiple of the read buffer) no longer emits a
  PHP warning and a phantom trailing row — it is now correctly read as zero rows.
* CSV: `CsvReader::rewind()` now fully resets the read state, so re-reading a file after a partial pass
  no longer replays a stale buffer.

## 4.1.0

### Fixed

* Built-in date formats (numFmtId 14-22, such as the "short date" code 14) are now rendered
  deterministically. Previously the reader overwrote their patterns from the ambient ICU locale
  whenever `ext-intl` was loaded, so the same file produced different strings depending on the
  server locale and on whether the extension was installed ([#53](https://github.com/aVadim483/fast-excel-reader/issues/53)).
  These codes now resolve to fixed patterns regardless of environment. Formats that a file spells
  out explicitly are unaffected.

### Added

* `useLocaleFormats(?string $locale = null)` — opt in to locale-dependent rendering of the built-in
  date codes (the previous behaviour, now explicit). Pass a locale for reproducible output, or nothing
  to use the process default locale. Requires `ext-intl`.

## 4.0.1

### Fixed

* XLS now reports formula text with the leading `=`, like XLSX always has. The `f` field of a formula
  cell has the same shape whichever format the file came from, so code no longer needs to special-case
  XLS. Formulas whose text cannot be recovered still report `null`, not `"="`.

## 4.0.0

### Added

* **Reading of legacy XLS workbooks (Excel 97-2003, BIFF8).** `Excel::open()` now chooses the reader
  from the file signature, so XLSX and XLS are opened the same way; the file extension is never
  consulted. `Excel::openXls()` opens a workbook explicitly and `Excel::isXls()` exposes the test.
  See `docs/21-xls.md`.
  * Values and types, with dates detected through number formats
  * Cell styles: fonts, fills, borders, alignment, number formats and palette colours
  * Formula text, including shared formulas
  * Embedded images
  * Multiple worksheets, hidden and very hidden sheets, merged cells, sheet dimensions
  * Encrypted workbooks and BIFF5/BIFF7 files are rejected with a message saying which
* `AbstractBook` and `AbstractSheet`, holding the format-independent half of the readers: read areas,
  key modes, result-mode flags, the row generator and every `read*` helper. XLSX and XLS share one
  implementation of the whole public reading API.
* `withHeader()` now accepts an optional list of column names: `withHeader(['name', 'birthday'])`. The
  header row is still skipped, but the names come from the list instead of from its values. Names are
  positional - the first name goes to the first column of the read area - so no column letters are
  involved and the same call works on a sheet whose data does not start at `A1`. A shorter list renames
  only the columns it covers. Supported for XLSX, XLS and CSV. Calling it with no argument is
  unchanged. This mirrors the naming of `writeHeader()` in the sibling fast-excel-writer.

### Fixed

* `Sheet::readCellsWithStylesFrom()` returned bare cell values instead of values with styles: it called
  `readCells()` rather than `readCellsWithStyles()`, and passed the style key into a bool parameter.
* `Sheet::readCellsWithStyles($styleKey)` never narrowed the result to the requested property. The key
  was looked up on the nested style, where properties sit inside their group, so `'fill-color'` - the
  example in the method's own docblock - always returned the complete style instead.
* Complete cell styles - `getCompleteStyleByIdx()`, `readCellsWithStyles()` and everything built on
  them - died with `Call to undefined method DOMText::getAttribute()` on workbooks whose `styles.xml`
  is written with indentation, which several writers do.

### Changed

* **Reading XLSX is about 1.5 times faster.** Values, types and peak memory are unchanged.
* The accessors that returned a concrete `Sheet` now return `AbstractSheet`, and the fluent setters on
  the workbook return `AbstractBook`. The objects handed back are unchanged, and a subclass may still
  narrow the return type back, so this only affects explicit type declarations in calling code.

## 3.2.0

### Fixed

Four defects, all in methods that had no test coverage.

* `Sheet::readFirstRowCellsFrom()` always threw a `TypeError`: it forwarded `$columnKeys` into
  `readFirstRowCells(?bool $styleIdxInclude)`, so even a default call failed. Because the result is
  keyed by cell address, column keys cannot apply, and the parameter was removed to match
  `readCellsFrom()`. No working call can break, since every call to the old signature threw.
* Restricting columns while requesting numeric column keys returned only `null`s. With a read area in
  place the row template was keyed by column letter while values were stored under numeric keys, and
  the values were then filtered out. Affected `setReadArea()` and `setReadAreaColumns()` combined with
  `KEYS_COL_ZERO_BASED` or `KEYS_COL_ONE_BASED`, and therefore also `KEYS_ZERO_BASED` and
  `KEYS_ONE_BASED`.
* `Sheet::rewind()` discarded its `$columnKeys` argument although it is documented as an alias of
  `reset()`: the body assigned to the parameter instead of forwarding it.
* `Sheet::firstCol()` ignored the column bounds of the read area, reporting the first cell of the row
  as stored in the file. `firstRow()` was unaffected.

### Added

* A regression suite covering the reading path: characterization snapshots over every `read*` method,
  the full `KEYS_*` matrix, result-mode flags, read areas, styles, dates, metadata and degenerate
  inputs, plus targeted tests for generator semantics, read areas, merged cells and streaming memory
  behaviour. `RESULT_MODE_ROW`, `TRIM_STRINGS`, `TREAT_EMPTY_STRING_AS_EMPTY_CELL` and `KEYS_RELATIVE`
  had no coverage at all before.

### Known limitations

* XLSX files that use namespace-prefixed tags (`<x:row>`, `<x:c>`) read back as empty.
