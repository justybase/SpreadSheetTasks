# Changelog

All notable changes to this project are documented in this file. The format
follows [Keep a Changelog](https://keepachangelog.com/en/1.0.0/), and the
project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Changed

- XLSB reading in the default in-memory mode now rents the decompressed
  workbook/shared-strings/sheet buffers from `ArrayPool<byte>.Shared` and
  returns them when the reader is disposed (parts up to 64 MiB; larger parts
  keep a dedicated allocation). Repeated reads reuse the large buffer instead
  of allocating it on the LOH each time. A focused 15-iteration BenchmarkDotNet
  run of the 65K-row XLSB fixture reduced `GetValues` read time from 37.28 ms to
  33.71 ms (~9.6%) and allocations from 28.96 MB to 13.79 MB, removing Gen2
  collections from that benchmark.
- XLSX shared-string escaping now checks for the literal `_x` prefix before
  running the `_xHHHH_` regex replacement, so ordinary text containing an
  underscore (for example `TXT_123`) skips the regex entirely. A focused
  15-iteration BenchmarkDotNet run of the 50K-row GENERAL write fixture
  measured 64.77 ms before and 62.28 ms (repeated at 61.43 ms) after the change.

## [2.3.0] - 2026-12-16

### Added

- Stream-based writers spool to a temporary file and publish to the
  caller's stream only on successful save, so failed writes leave the
  target stream untouched (matching the path writers' staged publish).
- Chartsheets (XLSX and XLSB): `Workbook.Chartsheets` exposes loaded
  chartsheets with their parsed chart, and `Workbook.AddChartsheet` writes
  chartsheet, drawing and chart parts on save (binary chartsheet part and
  bundle entry for XLSB, via `XlsbUpdater.AddChartsheet`).
- Chart editing on loaded workbooks: chart titles and series
  formulas/title text are written on save when changed, and
  `Worksheet.RemoveChart` removes chart parts/frames/relationships.
- Loaded charts on the Workbook model: `Worksheet.Charts` (`ChartInfo`
  with type, title, anchor and series formulas) parsed in both formats.
- Streaming sheet replacement from one-pass enumerables:
  `ReplaceSheetData(sheet, IEnumerable<object?[]>)` on both updaters,
  delegating to the staged IDataReader paths.
- Loaded hyperlinks on the Workbook model: `Worksheet.Hyperlinks`
  (`HyperlinkInfo` with ref, target, tooltip and display) parsed in both
  formats on `Load`.
- Slicer/timeline content editing on loaded workbooks: pivot slicer
  selection and captions, timeline captions and bounds are written on save
  when the model's `SlicerInfo`/`TimelineInfo` values differ from the file.
- Slicer/timeline rename and removal on loaded workbooks:
  `Worksheet.RenameSlicer`/`RemoveSlicer`/`RenameTimeline`/`RemoveTimeline`
  staged to updater methods in both formats (parts, caches, drawing frames,
  extLst/FRT references, relationships and cache defined names handled).
- Loaded slicer/timeline definitions on the Workbook model:
  `Worksheet.Slicers`/`Timelines` (`SlicerInfo`/`TimelineInfo`) parsed from
  slicer/timeline/cache parts in both formats, anchors from the drawing.
- Multi-field pivots: the feeder, renderers and both formats' layout
  builders now handle any number of row and column fields with any number
  of value fields — outline subtotal lines/columns, repeat-encoded items,
  the −2 values pseudo-field — so layout edits on multi-field pivots
  re-render fully and multi-field pivots can be created through the
  writers. Also fixes implicit cell references after explicit gaps in the
  XLSX readers (sparse rows from pivot overlays were compressed).
- Surgical value edits on multi-field pivots: with the layout unchanged,
  data-field changes are patched into the existing definition and the
  rendered cells recomputed from the loaded item lines and cache shared
  items (both formats).
- Range-sourced pivot re-rendering: definition edits on pivots built from a
  plain range (not an Excel table) are re-rendered too, preserving the
  range cache-source form in both formats.
- Pivot definition editing on loaded workbooks: mutating `PivotInfo`
  field/value layout is re-rendered on save from the current source-table
  values through the creation feeder/parts builders (cache and table parts
  replaced via the updaters, old range cleared, slicer-binding cache
  extension preserved).
- Pivot rename on loaded workbooks: `Worksheet.RenamePivot` staged to
  `XlsxUpdater.RenamePivotTable`/`XlsbUpdater.RenamePivotTable` (definition
  and slicer/timeline cache references rewritten).
- Pivot removal on loaded workbooks: `Worksheet.RemovePivot` staged to
  `XlsxUpdater.RemovePivotTable`/`XlsbUpdater.RemovePivotTable` (parts,
  relationships, content types and workbook cache entry removed, rendered
  range cleared).
- Loaded pivot definitions on the Workbook model: `Worksheet.Pivots`
  (`PivotInfo` with name, cache, location, source, field layout and data
  fields) parsed from pivot parts in both XLSX and XLSB on `Load`.
- Write-only workbook model (`WriteOnlyWorkbook.Create`,
  `WriteOnlyWorksheet.Append`) delegating to the streaming writers on save,
  plus `Worksheet.AppendRow` on the editable model.
- Full-fidelity CLI `convert` (no longer refused): same-format conversions
  go through the Workbook model/updaters preserving the package, and
  cross-format saves (model `Save` to the other format, and CLI convert)
  rewrite values, named styles and assignments through the writers.
- Named styles: `ExcelWriter.AddNamedStyle` emits cellStyleXfs/cellStyles
  definitions in both streaming writers (XLSX XML, XLSB BrtStyle records,
  "Normal" override supported); the Workbook model parses named styles on
  `Load`, registers them with `AddNamedStyle`, assigns them per cell with
  `Worksheet.SetCellStyleName`, and writes them for `Workbook.Create()`
  workbooks. xlspy and openpyxl read the results identically to xlspy's
  own named-style output. `XlsxUpdater.AddNamedStyle` and
  `XlsbUpdater.AddNamedStyle` append definitions (with component
  registration) to loaded workbooks, the model writes pending
  definitions and applies per-cell style assignments on save of a
  loaded file (through the updaters' new `UpdateCellsWithStyles`).
- Automatic column widths (default): `TextWidths` uses a lightweight simplified
  estimator that deliberately errs on the wide side - `1.25 × rune count + 2`
  per line (wide/emoji runes as two, half-width/tab as 0.5, combining/control
  ignored), scaled by point size and bold/italic, clamped to Excel's default
  9.14 stored width, with the autofilter button allowance, General-format
  number room and fixed date/date-time widths. Full xlspy-accurate GDI metrics
  for 21 families remain in `source/SpreadSheetTasks/Optional/FontMetrics.cs`
  and are opt-in with `-p:UseExactFontMetrics=true`; they are excluded from
  the default package, which keeps the NuGet package small instead of
  embedding several MB of glyph tables into every target-framework assembly.
  Exact mode includes per-size hinting, fallback fonts, margin/italic slant
  and matches xlspy widths exactly.
- Editable Workbook model (`Workbook.Load`, `Worksheet`): sheets loaded by
  absolute coordinate, A1 get/set (`sheet["B2"]`, null clears, `Formula`
  supported), `GetValues()`/`MaxRow`/`MaxColumn`, and `Save()`/`Save(path)`
  applying only changed cells through the XLSX/XLSB updaters (save-to-path
  rebinds the model). Remote (http/https) workbooks load read-only.
  Sheet management (`AddSheet`/`RemoveSheet`/`RenameSheet`/`MoveSheet`) is
  staged on the model and applied through the updaters on save (two-phase
  renames, so name swaps work), and `Workbook.Create()` creates a new
  workbook written through the streaming writers. Also fixes the XLSB
  reader throwing on a completely empty sheet.
- Table/pivot slicers and timelines in `XlsbWriter`: per-sheet binary
  slicer parts, binary slicer/pivot-slicer caches, XML timeline parts,
  sheet FRT blocks, workbook cache-list FRT blocks, cache defined names in
  the formula context, and the pivot cache slicer-binding tail. Parts are
  byte-identical to xlspy.
- Pivot slicers and timelines in `XlsxWriter` (`SheetOptions.PivotSlicers`
  and `SheetOptions.Timelines`): pivot slicer caches with every item
  selected and the deterministic cache-binding uid in the cache definition,
  timeline caches with year bounds from the feeder's date statistics,
  drawing frames, sheet/workbook extensions and cache defined names.
  Parts are byte-identical to xlspy.
- Table slicers in `XlsxWriter` (`SheetOptions.Slicers` with the `Slicer`
  model mirroring xlspy): slicer and slicer-cache parts, drawing frames
  with fallback shapes, sheet/workbook slicer extensions, cache defined
  names and rels. Parts are byte-identical to xlspy; XLSB table slicers,
  pivot slicers and timelines are implemented through `XlsbWriter` and the
  entries above.
- Deterministic corrupt-input fuzz tests for the reader (truncated archives
  and per-entry mutations for XLSX/XLSB), which fixed an infinite loop in
  the XLSB first-cell scan on truncated sheets, untyped
  `IndexOutOfRangeException`s from corrupt shared-string/style indexes
  (now typed `InvalidDataException`s / bounds-checked), a `GetValues`
  overrun on short row buffers, and a file-stream leak when package
  construction fails on corrupt input.
- Strict Open XML read support: the reader accepts `purl.oclc.org`
  namespace URIs (workbook relationship types normalized to their
  transitional spellings when resolving parts).
- Remote read support: the reader's `Open(path)` accepts `http://` and
  `https://` URIs, downloads the workbook and opens it from memory
  (read-only; update mode is refused). Verified against a local HTTP
  server for both XLSX and XLSB.
- Pivot table creation in `XlsbWriter`: the same feeder/render as XLSX
  (tracking every field for the binary cache) writing BIFF12 cache/table
  parts (`BrtBeginPCDField` type flags and shared items, `BrtBeginSXView`
  layout, workbook cache-id list) byte-identical to xlspy, with pivot rows
  appended/overlaid in the binary sheet stream.
- Pivot table creation in `XlsxWriter` (`SheetOptions.Pivots` with
  `PivotTable`/`PivotValue` models mirroring xlspy): streaming aggregation
  over a same-call table, compact-layout rendering (same-sheet below the
  data or cross-sheet overlay), and pivot cache/table parts with
  `refreshOnLoad` (XLSB creation is implemented by the binary writer entry
  above). Cache definitions are byte-identical to xlspy and table
  definitions identical modulo the custom number-format id; rendered values
  match.
- Command-line tool (`source/Cli`, `SpreadSheetTasks.Cli`): `inspect`,
  `sheets`, `validate`, `convert` (full fidelity through the Workbook model;
  see the Faza 5 entry above) and `convert --values-only`, `extract`
  (csv/jsonl/json, `--formulas`, `--limit`, `--all-sheets`, atomic writes),
  `replace` (CSV/JSONL/JSON with `--coerce` through the updaters) and
  `diff` (exit 1 on differences), mirroring xlspy's CLI surface and output.
- XLSB sheet-view options in `XlsbWriter`: merged cells (neighbouring
  records in the sheet tail), freeze panes (`BrtPane` + matching `BrtSel`),
  tab colour, zoom, and the show-gridlines / headings / zero-values /
  right-to-left view flags — all previously refused. Head bytes and
  pane/selection/merge payloads are byte-identical to xlspy; Excel COM
  confirms zoom, tab colour, view flags, freeze split and merges.
- Shapes in both writers (`SheetOptions.Shapes` with the `Shape` model
  mirroring xlspy: rect/round/ellipse/textbox presets, pixel size, fill and
  line colors, formatted multi-line text, optional custom name, and a
  `LinkCell` TxLink field with a deterministic uuid5 id). Drawing XML is
  byte-identical to xlspy in both formats; Excel COM confirms the shapes
  and the live linked text.
- Sparklines in both writers (`SheetOptions.Sparklines` with the
  `SparklineGroup` model mirroring xlspy: data/location expansion, kinds,
  colors, point markers, empty-cell modes and axis bounds; XLSX
  `x14:sparklineGroups` extLst, XLSB future-record block with `PtgArea3d`
  data references). ExtLst and XLSB record payloads are byte-identical to
  xlspy; Excel opens both formats without repair.
- Sheet management in `XlsbUpdater`: the same add/remove/rename/reorder/
  states/active API over `BrtBundleSh` records — xlspy's empty-sheet
  template byte-for-byte on add, externals XTI and local-name scope remapping
  (removed sheets become #REF!, their local names tombstoned) on
  remove/reorder, hyperlink-location and chart-formula rewrites on rename,
  and part-tree cleanup (including the sheet's binary index) on removal.
  Bundle/book-view/name/XTI payloads are byte-identical to xlspy; Excel COM
  confirms the result.
- Sheet management in `XlsxUpdater`: `AddSheet`, `RemoveSheet`,
  `RenameSheet` (formula/defined-name/hyperlink/chart references rewritten
  through a port of xlspy's sheet-reference renamer), `ReorderSheets`,
  `GetSheetStates`/`SetSheetState` and `GetActiveSheet`/`SetActiveSheet`,
  with Excel's sheet-name validation, `localSheetId`/`activeTab`/`firstSheet`
  remapping, orphan part cleanup on removal (pivot-hosting/source sheets
  refused), and recalculation invalidation. Differential output matches
  xlspy (order, states, sheetIds, defined names, rewritten references);
  Excel COM confirms the result.
- Threaded-comment editing in both updaters (`GetThreadedComments` /
  `SetThreadedComments`): per-cell conversation patches (null removes) over
  the shared XML threaded/person parts, with untouched messages preserved
  byte-for-byte, the workbook people part rebuilt from every sheet (dropped
  when no conversations remain), classic companion notes written through
  each format's notes machinery, and classic-vs-threaded cell conflicts
  refused in both directions. Threaded, persons, companion and VML parts
  are byte-identical to xlspy in both formats (one deliberate divergence:
  xlspy's XLSX setter loses the `<legacyDrawing>` sheet update, ours writes
  it); Excel COM confirms the conversations, authors and replies.
- Sheet-feature setters in both updaters: `SetMergedCells` (whole-list
  replace, overlap refused, empty clears), `SetDataValidations` (whole-list
  replace; XLSB operands compile through the BIFF12 context seeded from the
  workbook), `SetHyperlinks` and `SetComments` (per-cell patches — null
  removes, untouched links/notes/VML shapes are preserved, unused
  relationships and emptied comment parts are dropped, classic notes cannot
  replace threaded comments), plus `GetComments`, sheet/workbook protection
  setters, and XLSX defined-name CRUD (`GetDefinedNames`, `SetDefinedNames`,
  `RemoveDefinedNames`; XLSB gains the plural forms and protection setters).
  XLSB record payloads are byte-identical to xlspy; XLSX semantics match
  xlspy (Excel COM confirms merges, validations, hyperlinks, notes and
  protection state in both formats).
- Sparse point edits in both updaters (`UpdateCells`): set individual cells by
  A1 reference on `XlsxUpdater` and `XlsbUpdater`, preserving untouched rows
  and cells byte-for-byte, with optional per-cell XF style indexes (style-only
  edits keep the value, null clears the cell). Merged-range targets (other
  than the top-left cell) and edits into array/shared/data-table formula
  groups are refused; formulas encode through the format back-ends (XLSB via
  the BIFF12 compiler against the existing workbook context), shared-string
  counts and the XLSB binary index stay consistent, recalculation is
  invalidated when formulas change, and failures leave the package unchanged.
- XLSB formula reading (`ReturnFormulas`): BIFF12 parsed formulas are decoded
  back to text — plain formulas, array anchors (followers keep cached values)
  and shared formulas expanded per cell — with defined names, external-sheet
  references and structured table references resolved through a formula
  context seeded from the workbook. Output matches xlspy's reader.
- VBA project embedding in `XlsxWriter`: `AddVbaProject` (path, bytes, memory
  or stream; empty projects refused) embeds `xl/vbaProject.bin` byte-for-byte
  and switches the package to the macro-enabled workbook content type with its
  `vbaProject` relationship; `SetVbaName` sets the workbook code name and the
  deterministic `codeName` GUID xlspy writes (`uuid5` of `xlspy:vba:` + name).
  Content-type, relationship and workbook-XML semantics match xlspy.
- XLSM read/update in the XML pipeline: the reader opens `.xlsm` workbooks,
  and `XlsxUpdater` accepts `.xlsx`/`.xlsm`, preserving `xl/vbaProject.bin`
  byte-for-byte together with its content type, workbook relationship and the
  macro-enabled workbook content type. Saving a VBA-bearing package as `.xlsx`
  is refused instead of silently stripping its macros (empty macro-enabled
  workbooks without a VBA part save to either extension).
- Formulas and defined-name CRUD in the XLSB updater (`XlsbUpdater`): replacement
  rows may contain scalar and legacy array `Formula` values, compiled against a
  BIFF12 formula context seeded from the existing workbook (defined names,
  externals, table catalog); the workbook's name/external records are then
  rewritten with a recalculation request and calc-chain invalidation, and
  failures (undefined names, unknown worksheets, unsupported functions) leave
  the package unchanged. `GetDefinedNames`/`SetDefinedName`/`RemoveDefinedName`
  edit an existing workbook's names (tombstone deletes keep formula indexes
  stable), with existing names decoded from their `BrtName` payloads. Verified
  record-for-record against xlspy's updater and with Excel COM recalculation.
- Formulas, defined names and custom table totals in the XLSB writer (Faza 3):
  a BIFF12 formula compiler ported from xlspy compiles scalar and legacy array
  formulas (including `IF`/`IFERROR`/`CHOOSE` jumps, volatile functions, string/
  bool/error literals, whole-row/column and cross-sheet references, post-2007
  functions via synthetic `_xlfn.` names, `LET`/`LAMBDA` parameters and immediate
  calls, and structured table references) to token streams byte-identical to
  xlspy, with cached values of every scalar kind and a recalculation request in
  `BrtCalcProp`. `SetDefinedName`/`RemoveDefinedName` now work in XLSB:
  user, synthetic and built-in filter/print names share one ordered `BrtName`
  table and XTI externals block, removal tombstones the slot so indexes stay
  stable, and undefined names or unknown worksheets fail the save atomically.
  `StringsToFormulas` converts in XLSB, and custom table totals write
  `BrtListTrFmla`. Verified against xlspy record-for-record and with Excel COM
  recalculation (formulas, arrays, structured references, custom totals and
  defined names). Reading formula text from XLSB (`ReturnFormulas`) is
  implemented through the BIFF12 formula decoder.
- Charts in both writers via `SheetOptions.Charts`: `Chart`, `ChartSeries`,
  `ChartAxis`, `ChartLegend`, `ChartMarker`, `DataLabels`, `Trendline` and
  `ErrorBars`. Supports bar, horizontal bar, line, area, pie, doughnut,
  scatter and radar charts with combined series, secondary axes, grouping
  (stacked/percent stacked), data labels, trendlines, error bars, custom axes
  (titles, min/max, major unit, number format, gridlines, reverse, visibility),
  legends, gap width, doughnut hole size, series colours/markers/lines,
  chart/plot fills, borders, default text formatting, title size and automatic
  single-series titles; unsupported chart types and invalid options are
  rejected before rows are written. XLSX emits cache-free chart XML matching
  xlspy (and the openpyxl oracle), one-cell chart anchors, drawing XML with
  charts ordered before pictures, sheet/content-type relationships and the
  Office theme only when drawings exist. XLSB emits the same drawing parts with
  chart XML carrying captured cell caches (numbers, strings, rich text,
  formatted cells, missing points), explicit legacy colours, title sizes,
  axis attributes and `c14` style extensions, plus `BrtDrawing` and
  workbook-global chart ids. Verified against xlspy, openpyxl and Excel COM in
  both `.xlsx` and `.xlsb` (chart types, series values/categories, titles,
  anchors, sizes, gap width, hole size, fills, axes, legends, combined axes
  and markers).
- Excel 365 threaded comments in both writers: `ThreadedComment` (text,
  author, optional `Created` timestamp, `Resolved`, optional `Id`, one-level
  `Replies` via `Reply()`, `Messages`, `ParentId`) through
  `SheetOptions.ThreadedComments`, keyed by single-cell A1 references with the
  same normalization, duplicate, merged-cell and note-vs-thread validation as
  xlspy. XLSX and XLSB write `xl/threadedComments/threadedCommentN.xml` and
  `xl/persons/person.xml` (deterministic UUIDv5 ids and people entries) plus
  hidden classic companion notes in the sheet's comments/VML parts, with sheet
  relationships after comments/VML, workbook person relationships, content-type
  overrides, and `<legacyDrawing>`/`BrtLegacyDrawing` emitted even for
  threaded-only sheets. The threaded XML, people part, VML and XLSB companion
  comment binary match xlspy byte-for-byte for equivalent inputs. Verified with
  xlspy's reader in both formats and Excel COM (threaded text, authors,
  replies, resolved state, hidden companions and classic-only notes).
- Classic cell comments in both writers: `Comment` (text, author, display
  width/height in pixels) through `SheetOptions.Comments`, keyed by
  single-cell A1 references with the same normalization, duplicate,
  merged-cell and input validation as xlspy. XLSX and XLSB write
  `xl/comments/commentN.xml`/`.bin` and VML note shapes
  (`commentsDrawingN.vml`), with relationships after tables/hyperlinks/
  drawing and `<legacyDrawing>`/`BrtLegacyDrawing` before table parts. The
  XLSB comment binary (including deterministic per-part/cell UUIDs) matches
  xlspy byte-for-byte. Verified with xlspy's reader in both formats, openpyxl
  for XLSX, and Excel COM (note texts, authors and VML dimensions).
- Worksheet and workbook protection in both writers: `SheetProtection`
  (`enabled`, `selectLockedCells`, `selectUnlockedCells`, `password`,
  `hashedPassword`) through `SheetOptions.SheetProtection`, and
  `WorkbookProtection` (`lockStructure`, `password`) through
  `SetWorkbookProtection`. Passwords are validated as ASCII up to 15
  characters and hashed with Excel's legacy 16-bit XOR hash (exposed as
  `PasswordHash`). XLSX writes `<sheetProtection>` after `</sheetData>` and
  `<workbookProtection>` after `<workbookPr>`; XLSB replaces the template
  `BrtSheetProtection` record (removing it when disabled) and inserts
  `BrtBookProtection` before the book-views record. Verified with openpyxl,
  xlspy and Excel COM in `.xlsx` and `.xlsb`.
- Defined-name writer CRUD: `DefinedName` (with xlspy-compatible validation,
  sheet-title scope resolution at save, `hidden` and `comment`) and
  `ExcelWriter.SetDefinedName` / `GetDefinedNames` / `RemoveDefinedName`.
  XLSX writes global and sheet-local names after built-in filter/print names,
  replacing names case-insensitively per name+scope while preserving order;
  a missing scope sheet fails atomically on save. XLSB writes the names as
  `BrtName` records through the BIFF12 formula compiler (see the XLSB formulas
  entry above). xlspy and Excel COM confirm the names, hidden flag and comment
  in both formats.
- Pictures in both writers via `SheetOptions.Images`: `Image` accepts a path,
  `byte[]`, `ReadOnlyMemory<byte>` or `Stream`, reads pixel dimensions from
  PNG/JPEG/GIF/BMP headers, supports a single-cell A1 anchor, optional
  proportional width/height (1-16384 pixels), alternative text
  (`Description`) and a SHA-256 `Digest`. Identical image bytes share one
  `xl/media/imageN.ext` part; XLSX and XLSB write matching
  `xl/drawings/drawingN.xml` and relationship parts, with the drawing placed
  after print settings and before `<tableParts>` (XLSX) or linked through a
  `BrtDrawing` record before the table list parts (XLSB). XLSX emits the
  Office theme only when drawings exist; XLSB keeps its existing theme.
  Validated with openpyxl and Excel COM (shape positions, sizes and
  alternative text in `.xlsx` and `.xlsb`).
- Conditional formatting rules for XLSX via `SheetOptions.ConditionalFormats`:
  `CellIsRule`, `FormulaRule`, `ColorScaleRule`, `DataBarRule`, `IconSetRule`,
  `TopBottomRule`, `AboveAverageRule`, `TextRule`, `DuplicateRule`,
  `TimePeriodRule`, `BlanksRule` and `FormatObject`, with `DifferentialStyle`
  written to `xl/styles.xml` `<dxfs>` (font, number format, pattern/gradient
  fill, alignment, border, protection; deduplicated and schema-ordered).
  Rules are validated like xlspy, grouped by `sqref` in first-seen order,
  and priorities are claimed workbook-wide (explicit priorities are reserved
  before automatic ones and duplicate priorities are refused before any row
  is written). XLSX emits xlspy-identical formulas and attributes for all rule
  families, escaping text/formulas and placing `<conditionalFormatting>`
  between `<mergeCells>` and `<dataValidations>`. XLSB writes the same rules
  as `BrtBeginConditionalFormatting`/`BrtBeginCFRule` records with deduplicated
  `BrtDXF` differential styles in `xl/styles.bin`, byte-identical to xlspy
  (features it cannot encode are refused before any row is written). openpyxl
  and Excel COM confirm all rule
  families, priorities and differential styles.
- `SheetOptions` for `WriteSheet` calls (XLSX and XLSB): merged cells, freeze
  panes, tab colour, zoom, grid-line/heading/zero-value/right-to-left view
  flags, fixed column widths and multiple header rows. Both formats honour
  all of them (`XlsbWriter` writes the corresponding binary view, pane,
  selection and merge records). Options are validated before any row is
  written.
- Typed exception hierarchy: `SpreadSheetTasksException` (base),
  `InvalidFileException` and `UnsupportedFeatureException`.
- XLSX formulas: write `Formula` values (with cached results, legacy array
  ranges via `ArrayFormula`/`Formula.ArrayRef`, and What-If data tables via
  `DataTableFormula`); post-2007 functions are stored with the `_xlfn.`
  prefix and `LET`/`LAMBDA` parameters with `_xlpm.`. Read formula text back
  with the reader's `ReturnFormulas` option in both formats (shared formulas
  expanded per cell; `ExcelDataType.Formula`). XLSB formula writing and
  reading are covered by the Faza 3 entries above.
- Hyperlinks in both writers: `Hyperlink` cell values with external targets
  (http/https/mailto/ftp, optional tooltip) and internal `#Sheet!A1`
  locations, written with per-sheet relationships; internal targets are
  validated against the workbook's sheets at save. XLSB writes `BrtHLink`
  records (byte-identical to xlspy) with deduplicated external relationships
  and the hyperlink font merged under cell styles; `StringsToUrls` converts
  in XLSB too.
- Writer input coercion (all opt-in, off by default): `StringsToNumbers`
  (plain decimal literals only), `StringsToFormulas`, `StringsToUrls` and
  `NaNInfToErrors` (NaN → `#NUM!`, infinities → `#DIV/0!`; without the flag
  a non-finite number now raises `ArgumentException` instead of writing an
  invalid numeric cell, in writers and through `FormattedCell`).
- Optional strict cell-text limit: `EnforceMaxCellTextLength` makes the
  writers refuse text over 32 767 UTF-16 code units (Excel's limit) with
  `ArgumentException` instead of writing it. Off by default for
  compatibility with the historical oversized-cell behaviour.
- Structured cell styles in `CellStyle` (XLSX and XLSB): `Font` (name,
  size, bold/italic/underline/strike, vertAlign, outline/shadow/condense/
  extend, scheme/family/charset), `PatternFill`, `GradientFill` with `Stop`,
  `Border`/`Side` (including diagonal directions, vertical/horizontal/start/
  end in XLSX), `Alignment` (wrap, shrink-to-fit, indent, rotation,
  reading order), `Protection`, `Color` (rgb/indexed/theme+tint/auto) and
  quote-prefix/pivot-button flags. Structured values override the flat
  shorthands per property. XLSB now emits alignment, protection and custom
  border records too (previously threw `NotSupportedException`); the few
  records it cannot encode are refused with `UnsupportedFeatureException`.
- Open-ended style ranges (`B:D`, `B2:D`, `1:1`) and per-cell
  `StyledCell(value, style)` values, which overlay header and range styles
  property-by-property; open ranges style only the rows actually written.
- Sheet row/column layout options on `SheetOptions` (XLSX and XLSB):
  `HiddenRows`, `HiddenColumns`, `RowHeights`, nested `RowGroups` and
  `ColumnGroups` (`Group` accepts zero-based indexes or column letters; up to
  seven outline levels; collapsed groups hide their rows/columns and flag the
  summary row/column). XLSX writes `<row>`/`<col>` attributes,
  `<sheetFormatPr>` outline levels and tail rows for groups past the data;
  XLSB writes `BrtRowHdr` flags/custom heights, `BrtColInfo` hidden/outline
  flags, `BrtWsFmtInfo` maximum outline levels and trailing row headers.
  Columns/rows outside the written data get their own `<col>`/`BrtColInfo`
  records. Verified in Excel COM (hidden rows/columns, row height, outline
  state) for `.xlsx` (in-memory and streamed sheet mode) and `.xlsb`.
- Print settings in both writers: `PrintSettings` (orientation, paper size
  by name or code, `PageMargins`, print area, repeating rows/columns,
  fit-to-page width/height or scale, centering, header/footer, manual
  row/column breaks) passed in `SheetOptions.PrintSettings`. XLSX writes
  `pageSetUpPr`, `printOptions`, `pageMargins`, `pageSetup`, `headerFooter`,
  `rowBreaks`, `colBreaks` and `_xlnm.Print_Area`/`_xlnm.Print_Titles`
  defined names; XLSB writes the matching `BrtPrintOptions`/`BrtMargins`/
  `BrtPageSetup`/header-footer/break records, the fit-to-page flag in
  `BrtWsProp`, and the built-in print names with XTI formulas. AutoFilter
  defined names now quote sheet names. Excel COM confirms identical page
  setup in `.xlsx` and `.xlsb`.
- Data validation rules (`DataValidation` on `SheetOptions.DataValidations`):
  list dropdowns (literal or range/formula), whole/decimal/date/time ranges,
  text length and custom formulas, with operators, prompts, error messages
  and error styles. XLSX writes `<dataValidations>` with normalized operands
  (dates/times as Excel serials, leading `=` stripped); XLSB writes
  `BrtBeginDVals`/`BrtDVal`/`BrtEndDVals` records with the operands compiled
  by the BIFF12 formula compiler, byte-identical to xlspy. Excel COM confirms
  all rule kinds round-trip.
- Excel tables (ListObjects) in both writers: `ExcelTable` describes the
  display name, A1 range, optional explicit columns, header/totals rows,
  table style flags and totals-row functions; pass tables in
  `SheetOptions.Tables`. Header cells are validated as rows stream past
  (text required, unique names ignoring case, explicit columns must match
  ignoring case) and a failed table write publishes nothing. XLSX writes
  `xl/tables/tableN.xml`, `<tableParts>`, table relationships and content
  types; XLSB writes the BIFF12 table part (`BrtBeginList`/`BrtBeginListCol`/
  `BrtTableStyleClient` with `ACUID` wrappers), sheet `BrtBeginListParts`
  and relationships. Tables covering the sheet's AutoFilter range suppress
  the duplicate sheet-level filter. Totals rows infer sum/label/custom from
  the cells or use `TotalsRowFunctions`; XLSB writes custom totals via
  `BrtListTrFmla` (tested in Excel COM for `.xlsx` and `.xlsb`).
- Rich text cells: `CellRichText`, `TextBlock` and `InlineFont` (rich runs with
  bold/italic/underline/strike/size/color/name/vertAlign/family/charset/
  scheme/outline/shadow/condense/extend). XLSX writes `<r>` runs inline or in
  the shared-string table; XLSB writes rich shared-string (`StrRun`) records
  with fonts registered in the workbook font table (rich cells always use the
  shared-string table, even with `useSharedStrings: false`). Rich cells work
  with `StyledCell` and `FormattedCell`, and streaming readers return the
  concatenated plain text. XlsbWriter now also always writes
  `xl/theme/theme1.xml` (Calibri theme), matching the XLSX default font in
  Excel; Excel COM confirms identical per-character fonts across XLSX, shared
  XLSB and inline XLSB rich text.
- `DifferentialStyle` and `NamedStyle` model types, wired into conditional
  formatting (differential styles) and the Workbook model (named styles and
  per-cell assignments).
- XLSB custom number formats now start at id 167, avoiding a collision with
  the built-in date format id 166.
- Full document properties via `ExcelWriter.DocumentProperties`
  (`DocumentProperties`): title, subject, author, manager, company, category,
  keywords, comments, status, timestamps, application name and typed custom
  properties (`string`, `bool`, integers, floating point, dates) written to
  `docProps/core.xml`, `app.xml` and `custom.xml` in both XLSX and XLSB.
  Custom property names and value types are validated at assignment; the
  legacy `DocPropertyProgramName`-only output is byte-for-byte unchanged.
- `docs/parity.md`: a living feature-parity matrix against xlspy that tracks
  what is implemented, per format, and its verification evidence.

### Changed

- XLSX `dimension` is now the actual written range (data rows only, not
  outline tail rows) and respects `startingRow`/`startingColumn` in both
  in-memory and streamed sheet modes.
- The XLSX readers now number an implicit first row as row 1 (OOXML implicit
  row numbering) in both the fast scanner and the `XmlReader` fallback, so
  sheets mixing rows with and without `r` attributes no longer gain an empty
  row.
- Path-based writers (`XlsxWriter`, `XlsbWriter`) now write to a staging file
  next to the target and publish it atomically on successful `Save()`. A
  failed write leaves any existing file at the target path unchanged, and no
  staging file is left behind.

### Fixed

- Multi-field pivot renders no longer write value captions into the
  subtotal/grand-total columns of the value-caption header row; those
  columns carry their headings in the column-field header rows, matching
  Excel and xlspy. Also fixes an implicit-cell-reference indexing bug in the
  XLSX readers for sparse rows after explicit gaps, avoids stack growth from
  `stackalloc` inside loops in pivot/slicer record builders and shared-string
  patching, and removes an unused field from `WriteOnlyWorkbook`.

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
