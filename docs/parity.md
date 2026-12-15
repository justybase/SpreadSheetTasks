# Parity with xlspy

This document tracks feature parity with
[xlspy](https://github.com/justybase/xlspy) — the reference implementation whose
file-format behaviour SpreadSheetTasks aims to match. It is the living matrix
behind the roadmap: a feature counts as at parity only when its row says so
**and** the evidence exists (round-trip tests, Excel COM validation where
applicable).

Status levels:

| Level | Meaning |
|---|---|
| L0 | Not supported |
| L1 | Write/create only |
| L2 | Read + preserve, no editing |
| L3 | Read + edit + save |
| L4 | xlspy-equivalent behaviour, including edge cases |

## Core streaming paths

| Feature | XLSX | XLSB | Notes |
|---|---|---|---|
| Stream rows as values (`IDataReader`-style reader, `CurrentRow`) | L4 | L4 | Fast byte scanner for XLSX with `XmlReader` fallback; differential corpus in `XlsxFastReaderParityTests`. |
| Write from `DataTable` / `IDataReader` / typed lists / `object[][]` / `FormattedCell[][]` | L4 | L4 | The .NET analogue of xlspy's DataFrame path. |
| Shared strings / inline strings | L4 | L4 | XLSB `useSharedStrings: false`; XLSX always shared strings. |
| Compression levels (default zlib 3) | L4 | L4 | Built-in ZIP writer for the default; `ZipArchive` for explicit levels. |
| Number formats (`F.*`, custom strings) | L4 | L4 | Constant sets already match xlspy's. |
| 1904 date system | L4 | L4 | Honoured on read and write paths that carry dates. |
| Strict Open XML read | L0 | n/a | Planned (Faza 4): read support, edits refused. |
| XLSM read / update (preserve VBA) | L1 | n/a | Reader opens `.xlsm` through the XLSX path; `XlsxUpdater` accepts `.xlsx`/`.xlsm` and preserves `xl/vbaProject.bin` byte-for-byte with its content type, workbook relationship and the macro-enabled workbook content type untouched, refusing to save a VBA-bearing package as `.xlsx`. Creating macro-enabled workbooks by embedding a VBA project (`AddVbaProject`) remains planned. |
| Remote (`scheme://`) locations | L0 | L0 | Planned (Faza 4): handler abstraction, core stays dependency-free; `Stream` already supported. |

## Styles and sheet layout

| Feature | XLSX | XLSB | Notes |
|---|---|---|---|
| Flat style (fill / font colour / bold / italic / underline / number format) | L4 | L4 | `CellStyle`; deduplicated style records. |
| Alignment + wrap | L4 | L4 | Flat `CellStyle.Horizontal`/`Vertical`/`Wrap` and structured `Alignment` (indent, rotation, shrink, reading order) are emitted in XLSX and XLSB; XLSB refuses `relative_indent` with `UnsupportedFeatureException`. |
| Structured style (`Font`, `PatternFill`, `GradientFill`+`Stop`, `Border`/`Side`, `Alignment`, `Protection`, `Color`) | L1 | L1 | Implemented (Faza 1) alongside flat `CellStyle`: full font/fill (solid, pattern, gradient), border, alignment/indent/rotation/shrink/reading-order and protection records in XLSX and XLSB. Color supports rgb/indexed/theme+tint/auto. XLSB refuses `relative_indent`, border `vertical`/`horizontal`/`start`/`end`, `outline=false` and `QuotePrefix`/`PivotButton` with `UnsupportedFeatureException`. |
| `DifferentialStyle` | L1 | L0 | Model type added (Faza 1) and consumed by XLSX conditional formatting (Faza 2): font, fill (pattern/gradient), border, number format, alignment and protection are interned and emitted as `<dxfs>` entries referenced by `dxfId` (solid fills default their background to the start colour; dxf fonts only emit explicit properties). XLSB conditional-format styles are waiting for the BIFF12 compiler (Faza 3). |
| Named styles (`NamedStyle`) | L0 | L0 | Model type added (Faza 1); writer/model wiring planned with the Workbook model (Faza 5). |
| Header style + A1 range styles | L4 | L4 | Closed ranges and open-ended keys (`B:D`, `B2:D`, `1:1`) in both writers; open ranges style only rows actually written. |
| Per-cell `(value, Style)` (`StyledCell`) | L1 | L1 | Implemented (Faza 1) in both writers; overlays header and range styles property-by-property. `FormattedCell` remains available for `(value, format)`. |
| `SheetOptions`: merges, freeze panes, tab colour, zoom, grid lines, view flags | L1 | L0 | XLSX write implemented (Faza 1); XLSB refuses with `UnsupportedFeatureException` until the records are emitted (Faza 2/5). |
| `SheetOptions`: fixed column widths | L1 | L1 | Applied over the computed width in both writers. |
| `SheetOptions`: multiple header rows | L1 | L1 | Header style and AutoFilter start follow the last header row. |
| Automatic column widths | L2 | L2 | Heuristic today (`1.25·len + 2`, capped); Excel-AutoFit-accurate metrics planned (Faza 6). |
| Hidden rows/columns, row heights, outline groups | L1 | L1 | Implemented (Faza 1): `SheetOptions.HiddenRows`/`HiddenColumns`/`RowHeights` and nested `RowGroups`/`ColumnGroups` (`Group`, letters or zero-based indexes for columns; up to seven levels, collapsed groups hide their items and mark the summary item). XLSX writes row/col attributes, `<sheetFormatPr>` outline levels and tail rows for groups past the data; XLSB writes `BrtRowHdr` flags/height, `BrtColInfo` flags, `BrtWsFmtInfo` max levels and trailing row headers. Column/row settings past the data get their own `<col>`/`BrtColInfo` entries. |
| Print settings (margins, area, titles, breaks, header/footer) | L1 | L1 | Implemented (Faza 2): `PrintSettings` and `PageMargins` on `SheetOptions.PrintSettings`. Supports orientation, paper size (name or code), margins, print area (single or comma-separated ranges), repeating rows/columns, fit-to-page width/height or percentage scale, centering, headers/footers and manual row/column breaks. XLSX writes `<sheetPr><pageSetUpPr fitToPage="1"/>`, `<printOptions>`, `<pageMargins>`, `<pageSetup>`, `<headerFooter>`, `<rowBreaks>`/`<colBreaks>` and `_xlnm.Print_Area`/`_xlnm.Print_Titles` defined names; XLSB writes the matching `BrtPrintOptions`, `BrtMargins`, `BrtPageSetup`, header/footer and break records, `fFitToPage` in `BrtWsProp`, and built-in `Print_Area`/`Print_Titles` names with XTI formulas. Excel COM confirms identical page setup (orientation, paper, fit, area, titles, margins, headers/footers, breaks) across `.xlsx` and `.xlsb`. |

## Cell values beyond scalars

| Feature | XLSX | XLSB | Notes |
|---|---|---|---|
| Formulas: write (`Formula`, cached value) | L1 | L1 | Implemented in both writers (Faza 1 XLSX, Faza 3 XLSB): cached values of any scalar type (number/string/bool/date, missing cache, non-finite mapped to error cells with `NaNInfToErrors`), error literals. XLSB compiles formula text with a BIFF12 compiler ported from xlspy: identical token streams (operators, refs, `IF`/`IFERROR`/`CHOOSE` jumps, volatile `PtgAttrSemi` prefix, structured table references, post-2007 functions via synthetic `_xlfn.` names and `LET`/`LAMBDA` `_xlpm.` parameters), cross-sheet XTI references to later sheets, and a recalculation request in `BrtCalcProp`. Excel COM confirms recalculation in `.xlsb`. |
| Formulas: read text (`ReturnFormulas`) | L1 | L0 | XLSX implemented: plain, array and shared formulas (expanded per cell) in both the fast scanner and the `XmlReader` path. XLSB refused at open. |
| Array / spill / data-table formulas | L1 | L1 | Legacy array (`ArrayFormula`/`Formula.ArrayRef`) writes in both formats (XLSB: `PtgExp` anchor/follower records plus the `BrtFmlaGroup` record, followers for cached members and trailing rows past the data; the anchor must be the top-left cell and ranges may not overlap) and reads back at their anchor in XLSX. Data-table (`DataTableFormula`) writes in XLSX only; XLSB refuses it. Dynamic-array spill is refused in the `Formula` constructor until `xl/metadata.xml` support lands. |
| Future functions (`_xlfn.`) / `LET`/`LAMBDA` (`_xlpm.`) | L1 | L0 | XLSX writer prefixes post-2007 functions and `LET`/`LAMBDA` parameters. |
| Hyperlinks | L1 | L1 | Implemented in both writers (Faza 1 XLSX, Faza 3 XLSB): external (http/https/mailto/ftp, tooltip) and internal (`#Sheet!A1`) targets, per-sheet rels (XLSB deduplicates external targets and writes `BrtHLink` records byte-identical to xlspy), hyperlink font style merged under cell styles, internal targets validated at save. Streaming reader does not report links (as in xlspy); model read planned (Faza 5). |
| Rich text cells | L1 | L1 | Implemented (Faza 1): `CellRichText`/`TextBlock`/`InlineFont` write inline or shared `<r>` runs in XLSX and rich shared-string (`StrRun`) records in XLSB (rich always uses the SST, also with `useSharedStrings: false`). Streaming readers return the concatenated plain text; rich-model read (`rich_text=True`) comes with the Workbook model (Faza 5). Excel COM confirms per-character font parity across `.xlsx`, shared `.xlsb` and inline `.xlsb`. |
| Input coercion (`StringsToNumbers`/`StringsToFormulas`/`StringsToUrls`) | L1 | L1 | Implemented (Faza 1), opt-in properties on `ExcelWriter`. XLSX converts all three; XLSB converts numbers and formulas and refuses URLs with `UnsupportedFeatureException`. |
| NaN/Inf policy + 32 767-char cell text limit | L1 | L1 | Implemented (Faza 1): default refuses non-finite numbers; `NaNInfToErrors` writes `#NUM!`/`#DIV/0!` error cells (XLSX `t="e"`, XLSB `BrtCellError` with BIFF codes). Text-limit refusal is opt-in via `EnforceMaxCellTextLength` (xlspy always refuses; SST historically writes oversized cells, kept for compatibility). |

## Workbook objects (writer)

| Feature | XLSX | XLSB | Notes |
|---|---|---|---|
| Excel tables (ListObject) | L1 | L1 | Implemented (Faza 2): `ExcelTable` passed in `SheetOptions.Tables`. Header column names come from the header cells (or explicit `Columns`, compared ignoring case), validated against null/non-text/duplicate headers and refused before publication on mismatch; table names are unique workbook-wide ignoring case and may not read as cell references. XLSX writes `xl/tables/tableN.xml`, per-sheet `<tableParts>` and table relationships (ordered before hyperlink rels), content-type overrides and suppress the sheet AutoFilter when a table covers its exact range. XLSB writes `xl/tables/tableN.bin` (`BrtBeginList`, `BrtBeginAFilter`, `BrtBeginListCol`, `BrtTableStyleClient`, `BrtEndList` with `ACUID` wrappers), `BrtBeginListParts` in the sheet, table relationships after `binaryIndex` and content-type overrides. Totals rows are inferred from the cells (text label, number sum, formula custom) or set explicitly via `TotalsRowFunctions`; XLSX writes `totalsRowFunction`/`totalsRowLabel`/`totalsRowFormula`; XLSB writes the matching `ilta`/label metadata and `BrtListTrFmla` for `custom` totals formulas (compiled with the BIFF12 formula compiler). Excel COM confirms tables, ranges, header names, styles and totals rows open in `.xlsx` and `.xlsb`. |
| Conditional formatting (all rule families) | L1 | L1 | Implemented (Faza 2 XLSX, Faza 3 XLSB): `ConditionalFormatRule` models mirroring xlspy (`CellIsRule`, `FormulaRule`, `ColorScaleRule`, `DataBarRule`, `IconSetRule`, `TopBottomRule`, `AboveAverageRule`, `TextRule`, `DuplicateRule`, `TimePeriodRule`, `BlanksRule`, `FormatObject`) passed in `SheetOptions.ConditionalFormats`. Inputs are validated like xlspy (sqref ranges, operators, icon sets, cfvo types, text/period/kind tables, rank/standard-deviation limits, RGB requirement for scale/bar colours, positive priorities). XLSX writes `<conditionalFormatting>` groups in first-range/rule order between `mergeCells` and `dataValidations`, with priorities claimed workbook-wide (explicit priorities reserved before automatic ones, duplicates refused before rows are written), xlspy-identical formulas for expression/text/time-period/blank rules, cfvo defaults, differential styles in `xl/styles.xml` (deduplicated, schema-ordered, number formats registered globally) and `stopIfTrue`/`dxfId` attributes. XLSB writes `BrtBeginConditionalFormatting`/`BrtBeginCFRule` blocks (plus color-scale/data-bar/icon-set sub-records) with rule formulas compiled relative to each range and deduplicated `BrtDXF` differential styles in `xl/styles.bin`, byte-identical to xlspy; differential-style features XLSB cannot encode (gradient fills, some font/border/alignment properties) are refused before any row is written. openpyxl reads every rule family back from XLSX and Excel COM confirms all rule kinds, priorities and differential styles in both formats. |
| Data validation | L1 | L1 | Implemented (Faza 2 XLSX, Faza 3 XLSB): `DataValidation` passed in `SheetOptions.DataValidations`. Supports `list` (literal quoted list or range/formula), `whole`, `decimal`, `date`, `time`, `text_length` and `custom`, all operators, prompts, error messages and error styles, with validation matching xlspy (literal list quoting/limit, operand coercion to Excel serials, normalized `sqref`). XLSX writes `<dataValidations>`; XLSB writes `BrtBeginDVals`/`BrtDVal`/`BrtEndDVals` with operands compiled by the BIFF12 formula compiler (cell-relative references from each range's top-left cell, external-sheet XTI references), byte-identical to xlspy. Excel COM confirms types, operators and formulas in `.xlsb`. |
| Images | L1 | L1 | Implemented (Faza 2): `Image` accepts a file path, `byte[]`, `ReadOnlyMemory<byte>` or `Stream` and identifies PNG, JPEG, GIF and BMP from its header (no imaging library). `Anchor` is a single A1 cell; `Width`/`Height` are validated 1-16384 pixels and scale proportionally when only one side is given; `Description` is written as the drawing `descr` attribute (XML-validated). Identical bytes share one `xl/media/imageN.ext` part by SHA-256 digest, with xlspy-identical media names, content-type defaults, drawing XML (`oneCellAnchor`/`pic`, `Picture N`) and drawing relationships. XLSX writes `xl/drawings/drawingN.xml` only for sheets with pictures, links it after print settings and before `<tableParts>`, with the drawing relationship after table and hyperlink relationships, plus the Office theme part/relationship only when drawings exist. XLSB writes matching drawing parts, `BrtDrawing` records before the table list parts, drawing relationships after `binaryIndex` and table relationships, and content-type overrides. openpyxl reads the pictures and anchors back; Excel COM confirms shape names, picture positions, sizes and alternative text in both `.xlsx` and `.xlsb`. |
| Charts | L1 | L1 | Implemented (Faza 2): `Chart`, `ChartSeries`, `ChartAxis`, `ChartLegend`, `ChartMarker`, `DataLabels`, `Trendline` and `ErrorBars` through `SheetOptions.Charts`, mirroring xlspy validation for all supported types (bar, barh, line, area, pie, doughnut, scatter, radar) and refusing unsupported types (`area3d`, `bar3d`, `bubble`, `line3d`, `pie3d`, `projected_pie`, `stock`, `surface`, `surface3d`), invalid ranges/anchors, conflicting series options, label/legend/marker formats, grouping, gap width, hole size, colours, title/font sizes, trendlines and error bars. Supports combined bar/line/area series, secondary axes, grouping (stacked/percent stacked), all axis options, data labels, trendlines, error bars, chart/plot fills, borders and default text formatting. XLSX emits cache-free DrawingML chart XML matching xlspy byte-for-byte (openpyxl oracle shape), one-cell chart anchors at 360000 EMU per cm, xlspy-identical drawing XML/relationships with charts ordered before pictures, sheet drawing relationships, content-type overrides, and the Office theme only when drawings exist. XLSB emits the same drawing parts plus chart XML with explicit caches captured only for cells referenced by the sheet's charts (unwrapping formatted/styled cells, rich text and dates; missing points omitted; numeric vs string references), explicit legacy accents, 18 pt/title-size rules, explicit axis attributes and `c14` style extensions, `BrtDrawing` before the tail block, workbook-global chart ids across sheets, and its existing always-on theme. xlspy, openpyxl and Excel COM confirm chart types, series values/categories, titles, anchors, sizes, gap width, doughnut hole size, chart/plot fills, font sizes, legend positions, axis scales/titles/units, combined secondary axes and markers in both `.xlsx` and `.xlsb`. Reader/updater chart support and chartsheets remain planned (Faza 3/4/5). |
| Sparklines, shapes, table slicers | L0 | L0 | Planned (Faza 3). |
| Pivot tables (create, compact layout) | L0 | L0 | Planned (Faza 3). Updaters already retarget existing pivot caches. |
| Pivot slicers / timelines | L0 | L0 | Planned (Faza 3, after pivot creation). |
| Classic comments | L1 | L1 | Implemented (Faza 2): `Comment(text, author, width, height)` and `SheetOptions.Comments` keyed by single-cell A1 references (normalized, duplicate and invalid references refused; comments on merged cells must use the top-left cell; text limited to 32 767 UTF-16 units and XML-validated). XLSX writes xlspy-identical `xl/comments/commentN.xml` (shared authors, ST_Xstring escaping for literal `_xHHHH_` and control characters) and VML note shapes (`commentsDrawingN.vml`, 0.75 pt per pixel, `_x0000_s1025+` ids), with comments/VML relationships after tables/links/drawing, `<legacyDrawing>` after `<drawing>` and before `<tableParts>`, content-type override and VML default. XLSB writes byte-identical-to-xlspy `xl/comments/commentN.bin` (`BrtBeginComments`/authors/list/comment blocks, deterministic UUIDv5 per part+cell), the same VML part, `BrtLegacyDrawing` (0x227) after `BrtDrawing` and before LISTPARTS, comments/VML relationships after `binaryIndex`/tables/drawing, and matching content types. xlspy's reader reads notes back from both `.xlsx` and `.xlsb`; openpyxl reads the XLSX notes; Excel COM confirms three notes per format, authors, texts (including `_x0041_` and newlines), and VML dimensions. |
| Threaded comments | L1 | L1 | Implemented (Faza 2): `ThreadedComment` (text, author, optional created timestamp, resolved flag, optional id, one-level `Replies` via `Reply()`, `Messages`, `ParentId`) through `SheetOptions.ThreadedComments`, keyed by single-cell A1 references with xlspy-compatible normalization, duplicate-id, merged-cell top-left and note-vs-thread validation before rows. Both writers emit xlspy-byte-identical `xl/threadedComments/threadedCommentN.xml` (deterministic UUIDv5 ids scoped to the sheet part, `parentId`, `done`, `dT` milliseconds, ST_Xstring + `xml:space` handling) and `xl/persons/person.xml` (deduplicated authors sorted by display name, deterministic person/user ids). Each conversation also writes a classic companion note with author `tc={rootId}` and the conversation text inside the sheet's comments/VML parts (XLSX `commentN.xml`, XLSB `commentN.bin`, both matching xlspy byte-for-byte), so sheets with only threaded comments get comments/VML/legacyDrawing/BrtLegacyDrawing parts. Sheet relationships place the threaded relationship after tables/links/drawing/comments/VML; workbook relationships add the person relationship after theme; content types add threaded/person overrides and the VML default. xlspy's reader reads conversations from both `.xlsx` and `.xlsb` while excluding companions from classic notes; Excel COM confirms threaded text, author, replies, resolved state, hidden companion notes and classic-only notes in both formats. C# reader/updater APIs remain planned (Faza 3/4). |
| Defined names (writer CRUD) | L1 | L1 | Built-in `_xlnm._FilterDatabase`, `_xlnm.Print_Area` and `_xlnm.Print_Titles` names are emitted by AutoFilter and print settings (with quoted sheet names and shared XLSB XTI table). Public `DefinedName` model and writer CRUD (`SetDefinedName`, `GetDefinedNames`, `RemoveDefinedName`) added (Faza 2): validates names/duplicates/cell references/R1C1/reserved `_xlnm.` names and formulas like xlspy, strips one leading `=`, resolves sheet-title scopes at save (missing sheets fail atomically), and writes global/local names with `localSheetId`, `hidden` and escaped `comment` attributes in XLSX workbook.xml after built-in names. Replacement is case-insensitive per name+scope and preserves order. XLSB writes user-defined names as `BrtName` records compiled by the BIFF12 formula compiler (name formulas, hidden flag, comment wide string, sheet scopes via `localSheetId`); user, synthetic future-function/lambda and built-in filter/print names share one ordered name table and XTI externals block, removal tombstones the slot (`_xlspy_deleted_N_M`) so formula name indexes stay stable, and a formula referencing an undefined name or unknown worksheet fails the save atomically. xlspy's reader and openpyxl read the XLSX names back; Excel COM confirms formulas, hidden state and comments in both formats. |
| Sheet / workbook protection | L1 | L1 | Implemented (Faza 2): `SheetProtection` (enable, selection flags, legacy password or hashed password) via `SheetOptions.SheetProtection`, and `WorkbookProtection` (lock structure, password) via `SetWorkbookProtection`. Validates ASCII passwords up to 15 characters and 1-4 hex-digit hashes; computes Excel's legacy 16-bit XOR password hash. XLSX writes `<sheetProtection>` right after `</sheetData>` (before AutoFilter/merges) and `<workbookProtection>` after `<workbookPr>`; disabled protection emits no element. XLSB replaces the template `BrtSheetProtection` (0x217) record or removes it when disabled, and inserts `BrtBookProtection` (0x216) before the book-views record. openpyxl, xlspy and Excel COM confirm sheet/workbook protection state, password hashes, selection flags and workbook structure locking in `.xlsx` and `.xlsb`. |
| Document properties beyond program name | L1 | L1 | Implemented (Faza 1): `DocumentProperties` writes title, subject, author, manager, company, category, keywords, comments, status, timestamps, application override and typed custom properties (`docProps/core.xml`, `app.xml`, `custom.xml`) in XLSX and XLSB. Legacy `DocPropertyProgramName` path unchanged. |
| VBA project embed (new `.xlsm`) | L0 | n/a | Planned (Faza 3). |

## Updating existing workbooks

| Feature | XLSX | XLSB | Notes |
|---|---|---|---|
| `ReplaceSheetData` (+ pivot-cache retarget, `refreshOnLoad`) | L4 | L4 | Existing behaviour; large inputs staged to disk. XLSB replace also writes scalar/array `Formula` cells through a BIFF12 context seeded from the existing workbook (names, externals, table catalog) and rewrites the workbook name/external records with recalculation invalidation (calc chain dropped); failures leave the package unchanged. |
| Streaming replace from one-pass rows | L2 | L2 | `IDataReader` path stages internally above 4 096 rows; public `IEnumerable` streaming planned (Faza 3). |
| `UpdateCells` (sparse edits) | L0 | L0 | Planned (Faza 3). |
| Set merges / validations / hyperlinks / comments | L0 | L0 | Planned (Faza 3). |
| Defined names CRUD, protection setters | L0 | L1 | XLSB updater: `GetDefinedNames`/`SetDefinedName`/`RemoveDefinedName` over a seeded BIFF12 formula context (existing names decoded, tombstone deletes, scope resolved at call time, recalculation + calc-chain invalidation on change). XLSX updater CRUD and protection setters planned (Faza 3). |
| Sheet management (add/remove/rename/reorder/states/active) | L0 | L0 | Planned (Faza 3), incl. reference rewrites and orphan cleanup. |
| Atomic publish on save | L4 | L4 | Staged temp file + move; failed save leaves the target intact. |

## Writer failure behaviour

| Feature | Path-based | Stream-based | Notes |
|---|---|---|---|
| Failed write leaves existing target unchanged | L3 | L2 | Path writers stage to a temp file in the target directory and publish on successful `Save()` (Faza 0). Stream writers still write directly today; spooling planned. |
| Typed errors (`InvalidFileException`, `UnsupportedFeatureException`) | L1 | L1 | Hierarchy added (Faza 0); new APIs throw them, legacy throw sites migrate gradually. |

## Workbook model (`load_workbook` analogue)

| Feature | XLSX | XLSB | Notes |
|---|---|---|---|
| Load to editable model, random access by coordinate | L0 | L0 | Planned (Faza 5). |
| Read-only streaming model | L0 | L0 | The `IDataRecord` reader covers bulk extraction today. |
| Write-only append model | L0 | L0 | Planned (Faza 5), delegating to the streaming writers. |
| Edit loaded pivots / slicers / timelines | L0 | L0 | Planned (Faza 5d). |

## Tooling

| Feature | Status | Notes |
|---|---|---|
| CLI (`inspect`/`extract`/`convert`/`diff`/`replace`…) | L0 | Planned (Faza 6) as a separate tool project. |
| Excel COM conformance suite | L2 | In-repo cases exist (`ExcelComConformanceTests`, `tools/Validate-ExcelCom.ps1`); shared spec/fixtures to be vendored (Faza 0). |
| Benchmarks vs xlspy scenario (50k×50) | L1 | BenchmarkDotNet projects exist; published comparison table planned (Faza 6). |
| Fuzz differential (corrupt input, fast vs fallback path) | L1 | Scanner-vs-`XmlReader` parity corpus exists; corrupt-input fuzzer planned (Faza 6). |

## Roadmap

Faza 0 foundations (parity matrix, shared options front-end, atomic publish,
typed errors) → Faza 1 quick wins (`SheetOptions`, XLSX formulas/hyperlinks,
structured styles) → Faza 2 writer objects (tables, CF, validation, images,
print, comments, charts) → Faza 3 BIFF12 formula compiler, created pivots/
slicers/sparklines/shapes, updater parity, XLSM → Faza 4 reader parity +
remote locations → Faza 5 workbook model → Faza 6 CLI, Excel-accurate
autofit widths, benchmark/fuzz hardening. See the project plan for details.
