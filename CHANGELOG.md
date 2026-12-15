# Changelog

All notable changes to this project are documented in this file. The format
follows [Keep a Changelog](https://keepachangelog.com/en/1.0.0/), and the
project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added

- `SheetOptions` for `WriteSheet` calls (XLSX and XLSB): merged cells, freeze
  panes, tab colour, zoom, grid-line/heading/zero-value/right-to-left view
  flags, fixed column widths and multiple header rows. XLSX writes all of
  them; XLSB honours column widths and header rows and refuses the
  sheet-view options with `UnsupportedFeatureException` until the binary
  records are emitted. Options are validated before any row is written.
- Typed exception hierarchy: `SpreadSheetTasksException` (base),
  `InvalidFileException` and `UnsupportedFeatureException`.
- XLSX formulas: write `Formula` values (with cached results, legacy array
  ranges via `ArrayFormula`/`Formula.ArrayRef`, and What-If data tables via
  `DataTableFormula`); post-2007 functions are stored with the `_xlfn.`
  prefix and `LET`/`LAMBDA` parameters with `_xlpm.`. Read formula text back
  with the reader's new `ReturnFormulas` option (shared formulas expanded
  per cell; `ExcelDataType.Formula`). XLSB formula writing/reading refuses
  with `UnsupportedFeatureException` until the BIFF12 compiler lands.
- XLSX hyperlinks: `Hyperlink` cell values with external targets
  (http/https/mailto/ftp, optional tooltip) and internal `#Sheet!A1`
  locations, written with per-sheet relationships; internal targets are
  validated against the workbook's sheets at save. XLSB refuses hyperlink
  values for now.
- Writer input coercion (all opt-in, off by default): `StringsToNumbers`
  (plain decimal literals only), `StringsToFormulas`, `StringsToUrls` and
  `NaNInfToErrors` (NaN → `#NUM!`, infinities → `#DIV/0!`; without the flag
  a non-finite number now raises `ArgumentException` instead of writing an
  invalid numeric cell, in writers and through `FormattedCell`).
- Optional strict cell-text limit: `EnforceMaxCellTextLength` makes the
  writers refuse text over 32 767 UTF-16 code units (Excel's limit) with
  `ArgumentException` instead of writing it. Off by default for
  compatibility with the historical oversized-cell behaviour.
- Full document properties via `ExcelWriter.DocumentProperties`
  (`DocumentProperties`): title, subject, author, manager, company, category,
  keywords, comments, status, timestamps, application name and typed custom
  properties (`string`, `bool`, integers, floating point, dates) written to
  `docProps/core.xml`, `app.xml` and `custom.xml` in both XLSX and XLSB.
  Custom property names and value types are validated at assignment; the
  legacy `DocPropertyProgramName`-only output is byte-for-byte unchanged.
- `docs/parity.md`: a living feature-parity matrix against xlspy that tracks
  what is implemented, per format, and what is planned.

### Changed

- Path-based writers (`XlsxWriter`, `XlsbWriter`) now write to a staging file
  next to the target and publish it atomically on successful `Save()`. A
  failed write leaves any existing file at the target path unchanged, and no
  staging file is left behind.

## [2.2.0]

Byte-level XLSX worksheet and shared-string scanner with `XmlReader`
fallback, precomputed XLSB date styles, faster XLSB UTF-16LE string decoding
and NativeAOT smoke coverage. Existing public APIs unchanged. See the README
compatibility notes for fixes (inline-string `_xHHHH_` round-trip, oversized
cells, `RowCount` for single-cell dimensions, scanner re-entrancy).

## [2.1.0]

Default ZIP compression changed to zlib level 3 (constructor compression
parameters became nullable); `XlsbWriter` gained `useSharedStrings`;
`ExcelReaderAbstract.CurrentRow` was added.

## [2.0.1]

XLSB defaults to `CompressionLevel.Optimal`, and small `Int64` values are
written as 4-byte RK numbers instead of 8-byte doubles.

## [2.0.0]

Major release with updated writer defaults and compatibility fixes; see the
README compatibility notes.
