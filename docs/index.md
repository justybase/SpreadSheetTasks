# SpreadSheetTasks Usage Guide

## Table of Contents

1. [Installation](#installation)
2. [Writing Excel Files](#writing-excel-files)
   - [Write from DataTable](#write-from-datatable)
   - [Write from List](#write-from-list)
   - [Write from string array](#write-from-string-array)
   - [Write from object\[\]\[\]](#write-from-object)
   - [Write with per-cell formatting (FormattedCell\[\]\[\])](#write-with-per-cell-formatting-formattedcell)
   - [Cell styles](#cell-styles)
   - [Sheet options](#sheet-options)
   - [Excel tables](#excel-tables)
   - [Conditional formatting](#conditional-formatting)
   - [Data validation](#data-validation)
   - [Print settings](#print-settings)
   - [Images](#images)
   - [Defined names and protection](#defined-names-and-protection)
   - [Comments](#comments)
   - [Threaded comments](#threaded-comments)
   - [Charts](#charts)
   - [Formulas](#formulas)
   - [Rich text](#rich-text)
   - [Multi-sheet write](#multi-sheet-write)
   - [Write with Autofilter](#write-with-autofilter)
   - [Write with formatted cells](#write-with-formatted-cells)
   - [Write to Stream (MemoryStream / FileStream)](#write-to-stream)
   - [Write to Stream with custom buffer size](#write-to-stream-with-custom-buffer-size)
   - [Compression level and inline XLSB strings](#compression-level-and-inline-xlsb-strings)
   - [Hidden sheets](#hidden-sheets)
   - [Events: OnCompress / On10k](#events-oncompress--on10k)
   - [Document properties](#document-properties)
   - [SuppressYear1000Dates](#suppressyear1000dates)
3. [Reading Excel Files](#reading-excel-files)
   - [Basic read](#basic-read)
   - [Read from a stream](#read-from-a-stream)
   - [Read with typed getters](#read-with-typed-getters)
   - [GetRowsOfSheet](#getrowsofsheet)
   - [Get sheet names](#get-sheet-names)
   - [RowCount and ResultsCount](#rowcount-and-resultscount)
   - [TreatAllColumnsAsText](#treatallcolumnsastext)
   - [UseMemoryStreamInXlsb](#usememorystreaminxlsb)
   - [Read in update mode (legacy XLSX API)](#read-in-update-mode-legacy-xlsx-api)
   - [GetExcelDataType / GetNativeValue](#getexceldatatype--getnativevalue)
   - [Editable Workbook model](#editable-workbook-model)
4. [Factory method](#factory-method-excelwritercreatewriter)
5. [Update existing XLSX/XLSB workbooks](#update-existing-xlsxxlsb-workbooks)
6. [Low-level existing XLSX writing](#low-level-existing-xlsx-writing)
   - [XlsxWriter.WriteToExisting](#xlsxwriterwritetoexisting)
   - [ReplaceSheetData + ReplacePivotTableDim](#replacesheetdata--replacepivottabledim)
7. [Breaking Changes in v1.0.0](#breaking-changes-in-v100)
8. [Format constants (F class)](#format-constants-f-class)
9. [Performance and NativeAOT](performance-and-aot.md)

---

## Installation

```bash
dotnet add package SpreadSheetTasks
```

```xml
<PackageReference Include="SpreadSheetTasks" Version="2.3.0" />
```

## Performance and NativeAOT

See the dedicated [performance and NativeAOT guide](performance-and-aot.md)
for the support matrix, publish smoke test and .NET 11 versus NativeAOT
benchmark commands and results.

---

## Writing Excel Files

### Write from DataTable

```csharp
using SpreadSheetTasks;
using System.Data;

var dt = new DataTable();
dt.Columns.Add("Name", typeof(string));
dt.Columns.Add("Age", typeof(int));
dt.Columns.Add("Salary", typeof(double));
dt.Rows.Add("Alice", 30, 5000.0);
dt.Rows.Add("Bob", 25, 4500.0);

using (var writer = new XlsxWriter("employees.xlsx"))
{
    writer.AddSheet("Employees");
    writer.WriteSheet(dt.CreateDataReader());
}

using (var writer = new XlsbWriter("employees.xlsb"))
{
    writer.AddSheet("Employees");
    writer.WriteSheet(dt.CreateDataReader());
}
```

### Write from List

```csharp
using SpreadSheetTasks;

var headers = new List<string> { "Product", "Price", "Quantity" };
var types = new List<TypeCode> { TypeCode.String, TypeCode.Double, TypeCode.Int32 };
var rows = new List<object?[]>
{
    new object?[] { "Apple", 1.99, 100 },
    new object?[] { "Banana", 0.99, 250 },
    new object?[] { "Cherry", 3.49, 75 },
};

using (var writer = ExcelWriter.CreateWriter("products.xlsx"))
{
    writer.AddSheet("Products");
    writer.WriteSheet(headers, types, rows, headers: true, doAutofilter: true);
}
```

### Write from string array

```csharp
using SpreadSheetTasks;

string[] data = ["Alpha", "Beta", "Gamma"];

using (var writer = new XlsxWriter("strings.xlsx"))
{
    writer.AddSheet("Sheet1");
    writer.WriteSheet(data);
}
```

### Write from object\[\]\[\]

```csharp
using SpreadSheetTasks;

var rows = new object[][]
{
    new object[] { "Apple", 1.99, 100 },
    new object[] { "Banana", 0.99, 250 },
    new object[] { "Cherry", 3.49, 75 },
};

using (var writer = new XlsxWriter("products.xlsx"))
{
    writer.AddSheet("Products");
    writer.WriteSheet(rows, headers: new[] { "Product", "Price", "Quantity" }, headers_row: true, doAutofilter: true);
}
```

### Write with per-cell formatting (FormattedCell\[\]\[\])

```csharp
using SpreadSheetTasks;

var rows = new FormattedCell?[][]
{
    new FormattedCell?[] { new(1234567, F.THOUSANDS_SEP), new(1234.56, F.CURRENCY_PLN) },
    new FormattedCell?[] { new(0.25, F.PERCENTAGE), new(12345.67, F.SCIENTIFIC) },
};

using (var writer = new XlsxWriter("formatted.xlsx"))
{
    writer.AddSheet("Sheet1");
    writer.WriteSheet(rows, headers: new[] { "Count", "Value" });
}
```

### Cell styles

Use `CellStyle` with `headerStyle` to format the first written row, and `styles`
to style arbitrary absolute A1 cells or rectangular ranges. Both `XlsxWriter`
and `XlsbWriter` support solid fill and font colors, bold, italic, underline,
number formats, alignment and text wrapping. Structured components let you
describe the full Excel style with `Font`, `PatternFill`, `GradientFill`,
`Stop`, `Border`/`Side`, `Alignment`, `Protection` and `Color` (RGB,
indexed, theme with tint, or automatic).

```csharp
using SpreadSheetTasks;
using System.Data;

var table = new DataTable();
table.Columns.Add("Product", typeof(string));
table.Columns.Add("Quantity", typeof(int));
table.Columns.Add("Comment", typeof(string));
table.Rows.Add("Apples", 1200, "Restock soon");
table.Rows.Add("Pears", 8, "Fresh");

var header = new CellStyle { Fill = "#008000", FontColor = "#FFFFFF" };
var warning = new CellStyle { Fill = "FFF2CC", NumberFormat = F.THOUSANDS_SEP };
var note = new CellStyle { Fill = "FF0000", FontColor = "FFFFFF", Horizontal = "center", Wrap = true };

using var writer = new XlsxWriter("styled.xlsx"); // CellStyle also works with XlsbWriter
writer.AddSheet("Data");
writer.WriteSheet(table.CreateDataReader(),
    headerStyle: header,
    styles: new Dictionary<string, CellStyle>
    {
        ["B2:B3"] = warning,
        ["C2"] = note,
    });
```

`CellStyle` properties are `Fill`, `FontColor`, `Bold`, `Italic`, `Underline`,
`NumberFormat`, `Horizontal`, `Vertical` and `Wrap`. Colors are six-digit RGB
hex strings, with or without `#`. A `null` property means "leave unchanged";
overlapping ranges therefore compose, and later ranges override only the
properties they specify. A cell's `FormattedCell.Format` takes precedence over
`CellStyle.NumberFormat`. A header style is merged with the default bold header
style (set `Bold = false` to disable bold), and a range style that covers the
first written row of a headed sheet keeps that bold too. Pass `headerStyle:
null` when only range styles are needed. Range keys use absolute worksheet
coordinates, including when `startingRow` or `startingColumn` is set; `$A$1`
references are also accepted.

The same `headerStyle` and `styles` arguments are available on `WriteSheet`
overloads for `DataTable`, `IDataReader`, typed lists, `object[][]` and
`FormattedCell?[][]`.

Structured styles use the openpyxl-like value objects. Structured values
override the flat shorthands property-by-property; both XLSX and XLSB emit
them:

```csharp
var headerStyle = new CellStyle
{
    PatternFill = new PatternFill("solid", new Color(rgb: "1F4E78")),
    Font = new Font(name: "Arial", size: 12, bold: true, color: "#FFFFFF"),
    Border = new Border(bottom: new Side("thin", "808080")),
    Alignment = new Alignment(horizontal: "center", wrapText: true),
};

var late = new CellStyle
{
    PatternFill = new PatternFill("solid", "FCE4D6"),
    Font = new Font(bold: true),
};

writer.WriteSheet(new object?[][]
{
    new object?[] { "Product", "Amount", "Status" },
    new object?[] { "Apples", 1234.5, new StyledCell("Late", late) },
}, headerStyle: headerStyle, styles: new Dictionary<string, CellStyle>
{
    ["B:B"] = new CellStyle { NumberFormat = F.THOUSANDS_SEP },
});
```

`styles` keys may be closed A1 ranges, whole columns (`B:B`, `B2:D`) or whole
rows (`1:1`); open ranges style only the cells of the rows actually written.
`StyledCell(value, style)` applies a per-cell style on top of the header and
range styles (just the properties it sets), like a tuple `(value, Style)`.
`GradientFill` takes a list of `Stop(color, position)`; `Color` supports
`rgb`, `indexed`, `theme`/`tint` and `auto`. XLSB refuses the few features it
cannot encode (`relative_indent`, the vertical/horizontal/start/end border
edges, `outline=false`, quote-prefix/pivot-button flags) with
`UnsupportedFeatureException`.

### Sheet options

`SheetOptions` bundles the sheet-level settings of one `WriteSheet` call —
merges, freeze panes, tab colour, zoom, view flags, fixed column widths,
AutoFilter and the number of header rows — so a layout can be built once and
reused. Options are validated before any row is written.

```csharp
using SpreadSheetTasks;

using var writer = new XlsxWriter("report.xlsx"); // XlsbWriter: see below
writer.AddSheet("Data");
writer.WriteSheet(new object?[][]
{
    new object?[] { "Product", "Quantity" },
    new object?[] { "Apples", 1200 },
}, new SheetOptions
{
    HeaderStyle = new CellStyle { Fill = "008000", FontColor = "FFFFFF" },
    AutoFilter = true,
    Merges = ["A1:B1"],
    FreezePanes = "A2",
    TabColor = "1F4E78",
    Zoom = 90,
    ColumnWidths = new Dictionary<string, double> { ["B"] = 18 },
});
```

Both `XlsxWriter` and `XlsbWriter` honour every option above, including merged
cells, freeze panes, tab colour, zoom, view flags, hidden rows/columns, row
heights and outline groups. Two path-based writers share one behaviour: the
workbook is written to a staging file and published to the target path only
when `Save()` succeeds, so a failed write leaves any existing file intact.
See [the parity matrix](parity.md) for what is implemented per format.

Automatic column widths use a lightweight simplified estimator by default
(wide enough to avoid clipping, scaling with point size and bold/italic).
Exact xlspy GDI font metrics are opt-in: build from source with
`dotnet build -p:UseExactFontMetrics=true` (the metrics live in
`source/SpreadSheetTasks/Optional/FontMetrics.cs` and are excluded from the
default NuGet package to keep its size small).

Hide rows or columns, set row heights in points and group rows/columns with
Excel outline buttons. Group indexes are zero-based; columns can also be given
as letters. A collapsed group hides its members and sets the collapsed flag on
the summary row/column just after it (groups may nest up to seven levels).

```csharp
using SpreadSheetTasks;

using var writer = new XlsxWriter("layout.xlsx"); // XlsbWriter supports the same options
writer.AddSheet("Data");
writer.WriteSheet(new object?[][]
{
    new object?[] { "Item", "Value" },
    new object?[] { "a", 1 },
    new object?[] { "b", 2 },
    new object?[] { "c", 3 },
    new object?[] { "Total", 6 },
}, new SheetOptions
{
    HiddenRows = [0],
    HiddenColumns = ["C"],
    RowHeights = new Dictionary<int, double> { [2] = 30 },
    RowGroups = [new Group(1, 3, collapsed: true)],
    ColumnGroups = [new Group("D", "F")],
});
```

### Excel tables

Pass `ExcelTable` objects in `SheetOptions.Tables` to turn written ranges
into Excel tables (ListObjects) with filters, banded styles and optional
totals rows. Both `XlsxWriter` and `XlsbWriter` are supported. Header cells
must hold text and match the column names (ignoring case); the table name
must be unique in the workbook and may not look like a cell reference such
as `T1`. A bad header fails the write and nothing is published.

```csharp
using SpreadSheetTasks;

using var writer = new XlsxWriter("table.xlsx"); // works the same with XlsbWriter
writer.AddSheet("Data");
writer.WriteSheet(new object?[][]
{
    new object?[] { "Region", "Sales" },
    new object?[] { "North", 120 },
    new object?[] { "South", 90 },
    new object?[] { "Total", 210 },
}, new SheetOptions
{
    Tables =
    [
        new ExcelTable("Sales", "A1:B4", totalsRow: true,
            totalsRowFunctions: ["label", "sum"],
            styleName: "TableStyleMedium2"),
    ],
}, headers: false);
```

Columns are taken from the header cells unless `Columns` is supplied. A
totals row uses the last row of the range: text becomes a label, a number
becomes `sum` and a formula becomes `custom`, or give explicit
`TotalsRowFunctions` (`none`, `average`, `count`, `countNums`, `max`,
`min`, `sum`, `stdDev`, `var`, `custom`, `label`). A table covering the same
range as `AutoFilter` replaces the sheet-level filter. Headerless tables use
`headerRow: false`. Both writers emit `custom` totals (XLSB writes
`BrtListTrFmla`), and formulas may use structured references such as
`SUM(Tbl[Qty])` or `Tbl[@Qty]*2` once the table's header row has been written.

### Conditional formatting

Add conditional formatting rules with `SheetOptions.ConditionalFormats`.
All xlspy rule families are available: `CellIsRule`, `FormulaRule`,
`ColorScaleRule`, `DataBarRule`, `IconSetRule`, `TopBottomRule`,
`AboveAverageRule`, `TextRule`, `DuplicateRule`, `TimePeriodRule` and
`BlanksRule`, with thresholds described by `FormatObject`. Rules that apply a
style take a `DifferentialStyle` (`dxf`) for font, fill, border, number
format, alignment and protection.

```csharp
using SpreadSheetTasks;

var warning = new DifferentialStyle(
    font: new Font(bold: true, color: "#9C0006"),
    fill: new PatternFill("solid", startColor: "#FFC7CE"));

using var writer = new XlsxWriter("formatted.xlsx");
writer.AddSheet("Data");
writer.WriteSheet(rows, new SheetOptions
{
    ConditionalFormats =
    [
        new CellIsRule("B2:B50", "greaterThan", ["100"], dxf: warning, stopIfTrue: true),
        new FormulaRule("C2:C50", "MOD(C2,2)=0", dxf: warning),
        new ColorScaleRule("D2:D50", new FormatObject("min"), new FormatObject("percentile", 50),
            new FormatObject("max"), ["FFF8696B", "FFFFEB84", "FF63BE7B"]),
        new DataBarRule("E2:E50", null, null, "638EC6", showValue: false),
        new IconSetRule("F2:F50", "3Arrows", [0, 33, 67], reverse: true),
        new TextRule("G2:G50", "contains", "urgent", dxf: warning),
        new TopBottomRule("B2:B50", rank: 10, dxf: warning),
    ],
}, headers: false);
```

Rules are grouped by `sqref` in first-seen order and get sequential
priorities; an explicit `priority:` is reserved while automatic priorities
skip it (duplicate priorities are rejected before rows are written). XLSX
writes conditional formatting rules with their differential styles. XLSB
writes the matching `BrtBeginConditionalFormatting`/`BrtBeginCFRule` records
with `BrtDXF` differential styles in `xl/styles.bin` and rule formulas compiled
relative to each range; differential-style features it cannot encode (gradient
fills, some font/border/alignment properties) are refused before any row is
written.

### Data validation

Add dropdown lists, numeric/date limits and custom checks with
`DataValidation` rules in `SheetOptions.DataValidations`. Dates become Excel
serials, a leading `=` on formula text is stripped, and a literal list must
be wrapped in double quotes (`"\"New,Active,Closed\""`). Both writers emit
the rules; XLSB compiles the operands to BIFF12 tokens relative to each
range's first cell.

```csharp
using SpreadSheetTasks;

using var writer = new XlsxWriter("validated.xlsx");
writer.AddSheet("Data");
writer.WriteSheet(new object?[][]
{
    new object?[] { "Status", "Qty", "Date" },
    new object?[] { "New", 5, new DateTime(2026, 1, 5) },
}, new SheetOptions
{
    DataValidations =
    [
        new DataValidation("list", "A2:A50", "\"New,Active,Closed\"",
            promptTitle: "Status", prompt: "Choose one", showInputMessage: true,
            errorTitle: "Error", error: "Only values from the list"),
        new DataValidation("whole", "B2:B50", 1, 100, errorStyle: "warning"),
        new DataValidation("date", "C2:C50", new DateTime(2026, 1, 1),
            operatorName: "greater_than"),
        new DataValidation("custom", "B2:B50", "MOD(B2,2)=0"),
    ],
}, headers: false);
```

Types are `list`, `whole`, `decimal`, `date`, `time`, `text_length` and
`custom`; operators are `between` (default for range types), `not_between`,
`equal`, `not_equal`, `greater_than`, `less_than`, `greater_than_or_equal`
and `less_than_or_equal`. Use `showDropDown: false` to hide the list arrow,
`allowBlank` to accept empty cells, and `promptTitle`/`prompt` with
`showInputMessage: true` (or `errorTitle`/`error` with
`showErrorMessage: true`).

### Print settings

`PrintSettings` (passed in `SheetOptions.PrintSettings`) controls page setup
for one worksheet in both `XlsxWriter` and `XlsbWriter`: orientation, paper
size (a name such as `"A4"`/`"letter"` or an OOXML code), margins, print
area, repeating title rows/columns, fit-to-page width/height or a percentage
scale, centering, raw Excel header/footer codes and manual page breaks.

```csharp
using SpreadSheetTasks;

var settings = new PrintSettings(
    orientation: "landscape",
    paperSize: "A4",
    margins: new PageMargins(left: 0.5, right: 0.5, top: 0.75, bottom: 0.75),
    printArea: "A1:D50",
    repeatRows: "1:2",
    repeatColumns: "A:A",
    fitToWidth: 1,
    fitToHeight: 0,
    centerHorizontally: true,
    header: "&LReport&RPage &P of &N",
    footer: "&CDraft",
    rowBreaks: [20],
    colBreaks: [3]);

// Works the same with XlsbWriter.
using var writer = new XlsxWriter("print.xlsx");
writer.AddSheet("Report");
writer.WriteSheet(rows, new SheetOptions { PrintSettings = settings }, headers: false);
```

Print areas accept comma-separated ranges (`"A1:B2,D4:E5"`); repeating rows
look like `"1:2"` and columns like `"A:B"`. Fit-to-page (`fitToWidth` /
`fitToHeight`) cannot be combined with `scale` (10-400). Headers and footers
may hold up to 255 characters and use Excel's `&L`/`&C`/`&R` codes. Leaving
`PrintSettings` unset keeps the default margins and emits no page setup.
Print area and titles become built-in `Print_Area`/`Print_Titles` workbook
names, so Excel applies them when printing.

### Images

Place PNG, JPEG, GIF or BMP pictures on a sheet through
`SheetOptions.Images`. `Image` can be created from a file path, `byte[]`,
`ReadOnlyMemory<byte>` or a readable `Stream`; its format and natural pixel
size are read from the image header, so no imaging library is needed.
Both `XlsxWriter` and `XlsbWriter` write the same drawing parts and media.

```csharp
using SpreadSheetTasks;

using var writer = new XlsxWriter("report.xlsx"); // works the same with XlsbWriter
writer.AddSheet("Brand");
writer.WriteSheet(
    new object?[][] { ["Metric", "Value"], ["A", 1], ["B", 2] },
    new SheetOptions
    {
        Images =
        [
            new Image("logo.png", anchor: "D1", width: 180, height: 60, description: "Company logo"),
            new Image(photoBytes, anchor: "D10"),
        ],
    });
```

`Anchor` is a single A1 cell (range anchors are refused). When only `width`
or only `height` is given, the other side keeps the image's aspect ratio;
both must be between 1 and 16 384 pixels. `Description` is the alternative
text saved in the drawing part. Identical bytes are stored once in
`xl/media/imageN.ext` (the lowercase SHA-256 `Digest` identifies the part).
Unsupported formats, empty or truncated headers and non-XML-safe description
text are rejected when the `Image` is created; an `Images` list containing
`null` is refused before rows are written. Excel COM and openpyxl confirm
picture positions, sizes and alternative text in `.xlsx` and `.xlsb`.

### Defined names and protection

`DefinedName` adds a global or sheet-local workbook name through
`SetDefinedName`; `GetDefinedNames` lists the names set on the writer and
`RemoveDefinedName(name, scope)` removes one. Names are validated like xlspy
(letters/digits/underscore/dot, no cell or R1C1 references, no reserved
`_xlnm.` names, non-empty XML-safe formula). A leading `=` is stripped, a name
scoped by sheet title is resolved against the workbook's sheets on save, and
replacing a name (ignoring case, with the same scope) keeps its position.

```csharp
using SpreadSheetTasks;

using var writer = new XlsxWriter("report.xlsx");
writer.SetDefinedName(new DefinedName("Rates", "'Data'!$A$1"));
writer.SetDefinedName(new DefinedName("Rates", "42", scope: "Data"));
writer.SetDefinedName(new DefinedName("Rate", "Data!$A$1", hidden: true, comment: "the agreed rate"));
writer.SetWorkbookProtection(new WorkbookProtection(password: "abc"));

writer.AddSheet("Data");
writer.WriteSheet(new object?[][] { ["Amount"], [1200] }, new SheetOptions
{
    SheetProtection = new SheetProtection(password: "abc", selectLockedCells: false),
});
```

`SheetProtection` and `WorkbookProtection` work in both `XlsxWriter` and
`XlsbWriter`. Passwords must be ASCII and at most 15 characters; the legacy
16-bit Excel hash is exposed as `PasswordHash` (a precomputed hash can be
passed as `hashedPassword`). `selectLockedCells`/`selectUnlockedCells` mean
"allow selection"; `new SheetProtection(enabled: false)` or
`new WorkbookProtection(lockStructure: false)` turns protection off.
Both writers emit user-defined names. XLSB compiles them to `BrtName` records
sharing one ordered name table and XTI externals block with formulas and the
built-in filter/print names; removing a name leaves a tombstone slot so formula
name indexes stay stable, and a formula referencing an undefined name (or an
unknown worksheet) fails the save without touching the target file.

To create a macro-enabled workbook, embed a VBA project with
`XlsxWriter.AddVbaProject` (a path, `byte[]`, `ReadOnlyMemory<byte>` or binary
`Stream`; empty projects are refused) and optionally name it with
`SetVbaName`. The package becomes macro-enabled — `xl/vbaProject.bin` is copied
byte-for-byte, the workbook content type switches to
`application/vnd.ms-excel.sheet.macroEnabled.main+xml`, and the workbook carries
the deterministic `codeName` GUID and project name — so save it with an
`.xlsm` extension:

### Comments

Classic cell notes are written by both `XlsxWriter` and `XlsbWriter` through
`SheetOptions.Comments`, a mapping from single-cell A1 addresses to `Comment`
values. Width and height are the note's VML display size in pixels at 96 DPI
(default 144 x 79).

```csharp
using SpreadSheetTasks;

using var writer = new XlsxWriter("notes.xlsx"); // works the same with XlsbWriter
writer.AddSheet("Data");
writer.WriteSheet(
    new object?[][] { ["Amount"], [1200] },
    new SheetOptions
    {
        Comments = new Dictionary<string, Comment>
        {
            ["A2"] = new Comment("Confirm this amount", "Jan", 240, 100),
            ["C8"] = new Comment("Empty cell notes are allowed too", "Ola"),
        },
    });
```

References are normalized (`a1` and `$A$1` are duplicates and rejected);
comments on merged cells must be anchored at the merge's top-left cell.
Text is limited to Excel's 32 767 UTF-16 code units and supports newlines,
Polish/Unicode characters and literal `_xHHHH_` sequences (escaped so Excel
shows them literally). XLSX writes `xl/comments/commentN.xml` plus
`xl/drawings/commentsDrawingN.vml`; XLSB writes `xl/comments/commentN.bin`
plus the same VML, linked from the sheet with `BrtLegacyDrawing`. Only
sheets with comments get these parts; relationships follow tables, hyperlinks
and drawing relationships. The updaters patch notes per cell through
`GetComments`/`SetComments` in both formats.

### Threaded comments

Excel 365 threaded conversations are written by both writers through
`SheetOptions.ThreadedComments`. Each `ThreadedComment` has a text, an author,
an optional creation timestamp and resolved flag; `Reply()` appends one level
of replies. A cell cannot carry both a classic note and a threaded comment in
the same call.

```csharp
using SpreadSheetTasks;

using var writer = new XlsxWriter("review.xlsx"); // works the same with XlsbWriter
writer.AddSheet("Data");
var thread = new ThreadedComment("Confirm the amount", "Jan", resolved: true);
thread.Reply("Confirmed", "Ola");
writer.WriteSheet(
    new object?[][] { ["Amount"], [1200] },
    new SheetOptions
    {
        ThreadedComments = new Dictionary<string, ThreadedComment>
        {
            ["A2"] = thread,
            ["C4"] = new ThreadedComment("Added by Ola", "Ola"),
        },
    });
```

References are normalized and validated before rows are written (duplicates,
invalid addresses, merged-cell top-left rule and duplicate message ids are
rejected). The writers generate deterministic message GUIDs when `Id` is null
and record them back on the objects; timestamps are stored as ISO 8601 with
milliseconds. XLSX and XLSB write `xl/threadedComments/threadedCommentN.xml`
and the shared `xl/persons/person.xml`, with the sheet's threaded relationship
after comments/VML and the workbook person relationship after theme.

Excel links each conversation to a hidden classic companion note carrying the
same text, so older Excel versions can still display it. The writers generate
those companions automatically inside the sheet's comments and VML parts;
Excel shows the threaded conversation on the cell and hides the companion, while
a normal `Comment` on another cell stays a classic note. xlspy's reader reads
both kinds separately; the updaters expose `GetThreadedComments`/
`SetThreadedComments` for per-cell conversation patches in both formats.

### Charts

Charts are written by both `XlsxWriter` and `XlsbWriter` through
`SheetOptions.Charts`. A `Chart` has a type (`bar`, `barh`, `line`, `area`,
`pie`, `doughnut`, `scatter` or `radar`), one or more `ChartSeries` reading A1
ranges, and optional title, anchor cell, size in centimetres and formatting.
Data series can be combined (`chartType`), placed on a secondary axis
(`secondaryAxis` plus `y2Axis`), or grouped with `grouping: "stacked"` /
`"percent_stacked"`. `ChartAxis`, `ChartLegend`, `ChartMarker`, `DataLabels`,
`Trendline` and `ErrorBars` cover axes, legends, markers, data labels,
trendlines and error bars.

```csharp
using SpreadSheetTasks;

using var writer = new XlsxWriter("charts.xlsx"); // works the same with XlsbWriter
writer.AddSheet("Data");
writer.WriteSheet(
    new object?[][]
    {
        ["Quarter", "Sales", "Costs"],
        ["Q1", 10, 4],
        ["Q2", 30, 12],
        ["Q3", 20, 9],
    },
    new SheetOptions
    {
        Charts =
        [
            new Chart(
                "bar",
                [
                    new ChartSeries("B2:B4", titleCell: "B1", categories: "A2:A4"),
                    new ChartSeries("C2:C4", titleCell: "C1", categories: "A2:A4"),
                ],
                title: "Sales & costs",
                anchor: "E2",
                grouping: "stacked",
                gapWidth: 40,
                legend: new ChartLegend("bottom")),
            new Chart(
                "line",
                [new ChartSeries("B2:B4", title: "Trend", categories: "A2:A4")],
                title: "Trend",
                anchor: "E18",
                yAxis: new ChartAxis(title: "Units", minimum: 0, numberFormat: "0"),
                dataLabels: new DataLabels(position: "above")),
        ],
    },
    headers: false);
```

Chart references may name another sheet (`"Data!B2:B4"` or
`"'My Data'!B2:B4"`); sheet names are quoted and XML-escaped. XLSX chart XML
is cache-free like xlspy/openpyxl. XLSB chart XML carries cached values and
text categories for the cells the charts read, so Excel displays series
without recalculating, and uses explicit legacy colours, titles, axis
attributes and style extensions to render like the XLSX version. Both formats
share drawing XML with chart frames first and pictures after them; sheets can
combine charts with tables, comments, threaded comments, hyperlinks and
images. Loaded workbooks expose charts on `Worksheet.Charts` (`ChartInfo` with
title, anchor, type and series formulas) and chartsheets on
`Workbook.Chartsheets`; chart titles, series formulas/title text and removal
are edited through the model or the updaters (`SetChartTitle`,
`SetChartSeriesFormula`, `SetChartSeriesTitle`, `RemoveChart` in both
formats), and `Workbook.AddChartsheet` writes new chartsheets in XLSX and
XLSB.

### Sparklines

Small line, column or win/loss charts inside cells are written by both
writers through `SheetOptions.Sparklines`. A `SparklineGroup` pairs a data
range with the cells that show it: one location cell draws one sparkline from
all of the data, a column of location cells takes one data row each, and a
row of location cells takes one data column each. `Data` may name another
sheet (`"'Sales data'!B2:M2"`).

```csharp
writer.WriteSheet(rows, new SheetOptions
{
    Sparklines =
    [
        new SparklineGroup("B2:B4", "C2:C4", kind: "line", markers: true, lastPoint: true),
        new SparklineGroup("B5:E5", "B6:E6", kind: "win_loss", emptyCells: "zero"),
    ],
});
```

Colors (series, negative, axis, markers, first/last/high/low points),
`LineWidth`, point markers, empty-cell handling (`gap`/`zero`/`connect`),
hidden-data and right-to-left flags, and axis bounds (a number, `"group"` or
`"individual"`) mirror xlspy's `SparklineGroup`. XLSX writes the
`x14:sparklineGroups` extension list; XLSB writes the equivalent
future-record block after the table parts.

### Shapes

Drawn shapes and text boxes over the sheet are written by both writers
through `SheetOptions.Shapes`. A `Shape` anchors at a top-left cell with a
pixel width/height; `Kind` is `rect`, `round`, `ellipse` or `textbox`;
`Fill`/`Line` are `#RRGGBB` colors (or null for none); `Text` may span lines
and takes `FontSize`, `FontColor`, `Bold`, `Align` and `Valign`. Setting
`LinkCell` makes the first line a live field Excel keeps filled from that
cell (give the current formatted value in `Text`).

```csharp
writer.WriteSheet(rows, new SheetOptions
{
    Shapes =
    [
        new Shape("A4", width: 240, height: 60, kind: "round",
            text: "Sales overview", fill: "#183C52",
            fontColor: "#FFFFFF", bold: true, valign: "center"),
    ],
});
```

### Pivot tables

Both `XlsxWriter` and `XlsbWriter` create compact-layout pivot tables over an
`ExcelTable` written by the same `WriteSheet` call, through
`SheetOptions.Pivots`. The pivot aggregates the table's rows as they stream
past, renders its own cells, and writes a pivot cache with `saveData="0"` and
`refreshOnLoad="1"`, so Excel rebuilds the report from the source table on
open. Any number of row fields and column fields, page (filter) fields above
the pivot, and any number of value fields (`sum`, `count`, `average`, `min`,
`max`, with captions and number formats) are supported; multi-field and
multi-value layouts use Excel's outline subtotal lines/columns and encoded
items. Without `Sheet` the pivot lands on the source sheet below the data;
with `Sheet` (or a sheet-qualified `location`) it lands on that sheet, which
must be written after the source sheet.

```csharp
var sales = new ExcelTable("SalesTable", "A1:C4");
writer.WriteSheet(rows, new SheetOptions
{
    Tables = [sales],
    Pivots =
    [
        new PivotTable(sales, rows: "Region", columns: "Quarter",
            values:
            [
                new PivotValue("Sales", numberFormat: "#,##0"),
                new PivotValue("Sales", "count", name: "Orders"),
            ],
            location: "Summary!B3", sheet: "Summary"),
    ],
});
```

### Slicers

Both `XlsxWriter` and `XlsbWriter` write table slicers through
`SheetOptions.Slicers`. A `Slicer` names the table (written by the same call)
and one of its columns; `Anchor`, pixel `Width`/`Height`, `Caption`, `Name`
and the button `Columns` count mirror xlspy's model. Each slicer gets its
cache part, a drawing frame with an old-Excel fallback shape, the sheet's
slicer-list extension and the `Slicer_<column>` defined name Excel uses to
link them. Pivot slicers (`SheetOptions.PivotSlicers` with `PivotSlicer`) and
timelines (`SheetOptions.Timelines` with `Timeline`) are also supported by
both writers: pivot slicers select every item initially, timeline caches
carry the date field's year bounds, and cache names/relationships follow
xlspy.

```csharp
writer.WriteSheet(rows, new SheetOptions
{
    Tables = [new ExcelTable("SalesTable", "A1:B4")],
    Slicers = [new Slicer("SalesTable", "Region", anchor: "D2", width: 160, height: 200)],
});
```

### Formulas

Wrap formula text in `Formula`; a plain string is always text, so a leading
`=` in exported data never becomes a formula. `Value` is the cached result
readers see until Excel recalculates. Post-2007 functions (`XLOOKUP`, `LET`,
…) are stored with the `_xlfn.` prefix Excel requires — write them plain.

```csharp
using SpreadSheetTasks;

using var writer = new XlsxWriter("report.xlsx");
writer.AddSheet("Report");
writer.WriteSheet(new object?[][]
{
    new object?[] { "A", "B", new Formula("A1*B1", value: 1200) },
    new object?[] { 10, 20, new Formula("SUM(A1:A2)", value: 30) },
}, headers: false);
```

Legacy CSE array formulas use `ArrayFormula("C2:C5", "A2:A5*B2:B5")` (or
`Formula(..., arrayRef: "C2:C5")`) placed in the range's top-left cell;
What-If data tables use `DataTableFormula` (XLSX only; XLSB refuses them).
Dynamic-array spill ranges are not supported yet and are refused.

Read formula text back with `ReturnFormulas` in both formats (shared formulas
are expanded to each cell):

```csharp
using var reader = new XlsxOrXlsbReadOrEdit { ReturnFormulas = true };
reader.Open("report.xlsx");
reader.ActualSheetName = "Report";
while (reader.Read())
{
    if (reader.GetExcelDataType(2) == ExcelDataType.Formula)
        Console.WriteLine(reader.GetString(2)); // "=A1*B1"
}
```

Both writers write formulas: XLSX stores the formula text, while XLSB compiles
it to BIFF12 tokens — including `IF`/`IFERROR`/`CHOOSE` jumps, volatile
functions, post-2007 functions and `LET`/`LAMBDA` parameters, cross-sheet and
structured table references, and legacy array groups — byte-identical to xlspy,
and asks Excel to recalculate on open. Reading formula text back works in
both formats with `ReturnFormulas`: XLSB tokens are decoded (array anchors
carry the text, followers keep cached values, shared formulas expand per
cell); see [the parity matrix](parity.md).

### Rich text

`CellRichText` combines plain strings with `TextBlock` runs, each carrying an
`InlineFont` (name, size, bold, italic, underline, strike, color, vertAlign,
family, charset, scheme and the outline/shadow/condense/extend flags). Both
`XlsxWriter` and `XlsbWriter` write the formatting runs, including inside
`StyledCell` and `FormattedCell` values; streaming readers return the plain
text. XLSB stores rich text in its shared-string table even when
`useSharedStrings: false`.

```csharp
using SpreadSheetTasks;

using var writer = new XlsxWriter("rich.xlsx"); // works the same with XlsbWriter
writer.AddSheet("Text");
writer.WriteSheet(new object?[][]
{
    new object?[]
    {
        new CellRichText(
            "Total: ",
            new TextBlock(new InlineFont(bold: true, color: "C00000", size: 14), "1 234"),
            " EUR"),
    },
}, headers: false);
```

`RunsXml(prefix)` returns the SpreadsheetML `<r>` runs (empty text renders
`<t/>`); `ToString()` and `AsList()` give the plain text. Streaming readers
return the concatenated plain text; see [the parity matrix](parity.md) for
the current rich-text model status.

### Hyperlinks

A `Hyperlink` value displays its text (or the target) and links the cell.
External targets must be `http`, `https`, `mailto` or `ftp` URLs; a target
starting with `#` links inside the workbook. Internal targets are checked
against the workbook's sheet names when the file is saved.

```csharp
writer.WriteSheet(new object?[][]
{
    new object?[] { "Report", new Hyperlink("https://example.com/report", text: "Open report", tooltip: "Q3") },
    new object?[] { "Sales", new Hyperlink("#'Sales Data'!B2", text: "Go to sales") },
}, headers: false);
```

Both writers emit hyperlinks: XLSX writes `<hyperlinks>` elements, and XLSB
writes `BrtHLink` records with per-target external relationships (internal
targets carry their location instead of a relationship).

### Writer input coercion

Writers can convert ambiguous strings on the way in. All flags are opt-in
properties on the writer (default off); a converted cell keeps its style,
including a `FormattedCell`'s number format. XLSB converts numbers and
formulas and refuses URL coercion.

```csharp
using var writer = new XlsxWriter("report.xlsx")
{
    StringsToNumbers = true,   // "42" -> 42 (plain decimal literals only)
    StringsToFormulas = true,  // "=SUM(A1:A2)" -> formula
    StringsToUrls = true,      // "https://..." -> hyperlink cell
    NaNInfToErrors = true,     // NaN -> #NUM!, Infinity -> #DIV/0!
};
```

Without `NaNInfToErrors`, a non-finite number raises `ArgumentException`
instead of producing an invalid file. Set `EnforceMaxCellTextLength = true`
to also refuse cell text over Excel's 32 767 character limit (off by
default for compatibility with the historical oversized-cell behaviour).

### Multi-sheet write

```csharp
using SpreadSheetTasks;
using System.Data;

var dt = new DataTable();
dt.Columns.Add("Value", typeof(int));
dt.Rows.Add(1);
dt.Rows.Add(2);

using (var writer = ExcelWriter.CreateWriter("multi.xlsx"))
{
    writer.AddSheet("Sheet1");
    writer.WriteSheet(dt.CreateDataReader());

    writer.AddSheet("Sheet2");
    writer.WriteSheet(dt.CreateDataReader());

    writer.AddSheet("HiddenSheet", hidden: true);
    writer.WriteSheet(dt.CreateDataReader());
}
```

### Write with Autofilter

```csharp
using SpreadSheetTasks;
using System.Data;

var dt = new DataTable();
dt.Columns.Add("City", typeof(string));
dt.Columns.Add("Population", typeof(int));
dt.Rows.Add("New York", 8_400_000);
dt.Rows.Add("Los Angeles", 3_800_000);
dt.Rows.Add("Chicago", 2_700_000);

using (var writer = ExcelWriter.CreateWriter("cities.xlsx"))
{
    writer.AddSheet("Cities");
    writer.WriteSheet(dt.CreateDataReader(), doAutofilter: true);
}
```

### Write with formatted cells

```csharp
using SpreadSheetTasks;
using System.Data;

var dt = new DataTable();
dt.Columns.Add("Description", typeof(string));
dt.Columns.Add("Value", typeof(object));

dt.Rows.Add("Thousands", new FormattedCell(1234567, F.THOUSANDS_SEP));
dt.Rows.Add("Currency PLN", new FormattedCell(1234.56, F.CURRENCY_PLN));
dt.Rows.Add("Date", new FormattedCell(new DateTime(2026, 6, 1), F.DATE_SHORT));
dt.Rows.Add("DateTime ISO", new FormattedCell(new DateTime(2026, 6, 1, 14, 30, 0), F.DATETIME_ISO));
dt.Rows.Add("Percentage", new FormattedCell(0.25, F.PERCENTAGE));
dt.Rows.Add("Scientific", new FormattedCell(12345.67, F.SCIENTIFIC));
dt.Rows.Add("Time", new FormattedCell(new DateTime(2026, 6, 1, 8, 15, 0), F.TIME_HH_MM_SS));

using (var writer = ExcelWriter.CreateWriter("formatted.xlsx"))
{
    writer.AddSheet("Formatted");
    writer.WriteSheet(dt.CreateDataReader());
}
```

You can also use custom format strings directly:

```csharp
dt.Rows.Add("Custom", new FormattedCell(1234.56, "#,##0.00 \"USD\""));
dt.Rows.Add("ZIP", new FormattedCell(12345, "00000"));
```

### Write to Stream

```csharp
using SpreadSheetTasks;
using System.Data;

// FileStream
using (var fs = File.Open("stream_output.xlsx", FileMode.Create))
using (var writer = new XlsxWriter(fs))
{
    writer.AddSheet("Sheet1");
    var dt = new DataTable();
    dt.Columns.Add("Col1", typeof(string));
    dt.Rows.Add("Hello");
    writer.WriteSheet(dt.CreateDataReader());
}

// MemoryStream
byte[] excelBytes;
using (var ms = new MemoryStream())
using (var writer = new XlsxWriter(ms))
{
    writer.AddSheet("Sheet1");
    var dt = new DataTable();
    dt.Columns.Add("Col1", typeof(string));
    dt.Rows.Add("World");
    writer.WriteSheet(dt.CreateDataReader());

    // leaveExcelArchiveOpen: true (default for stream)
    // data is available after Dispose
}
```

### Write to Stream with custom buffer size

```csharp
using SpreadSheetTasks;
using System.Data;

// Larger buffer improves write throughput on large files
using (var writer = new XlsxWriter("large.xlsx", bufferSize: 65536))
{
    writer.AddSheet("Data");
    var dt = new DataTable();
    dt.Columns.Add("Index", typeof(int));
    for (int i = 0; i < 100_000; i++) dt.Rows.Add(i);
    writer.WriteSheet(dt.CreateDataReader());
}
```

Both `XlsxWriter` and `XlsbWriter` accept `bufferSize` in their constructors (default: 4096).

### Compression level and inline XLSB strings

The default ZIP compression is **zlib level 3**, which balances write speed and
file size (the same default as the JavaScript and Python libraries in
`comparison/`). Seekable outputs use the library's own ZIP writer for that
level; explicit `CompressionLevel` values and non-seekable streams use
`System.IO.Compression.ZipArchive`:

```csharp
using System.IO.Compression;
using SpreadSheetTasks;

// Default: zlib level 3
using (var writer = new XlsxWriter("default.xlsx")) { /* ... */ }

// Explicit enum level: previous ZipArchive behaviour
using (var writer = new XlsxWriter("fast.xlsx", _clvl: CompressionLevel.Fastest)) { /* ... */ }

// XLSB: write strings inline instead of building a shared-string table
using (var writer = new XlsbWriter("inline.xlsb", useSharedStrings: false)) { /* ... */ }
```

`useSharedStrings: false` avoids the per-workbook string dictionary and the
final shared-string pass. It is usually the best choice when most text values
are unique; repeated text produces a smaller file with the default
`useSharedStrings: true`. On .NET 8 and on non-seekable streams, level 3 maps
to the closest `CompressionLevel` enum value (typically `Optimal`).

### Hidden sheets

```csharp
using SpreadSheetTasks;
using System.Data;

var dt = new DataTable();
dt.Columns.Add("Data", typeof(string));
dt.Rows.Add("visible");
dt.Rows.Add("hidden data");

using (var writer = ExcelWriter.CreateWriter("hidden.xlsx"))
{
    writer.AddSheet("Visible");
    writer.WriteSheet(dt.CreateDataReader());

    writer.AddSheet("Hidden", hidden: true);
    writer.WriteSheet(dt.CreateDataReader());
}
```

### Events: OnCompress / On10k

```csharp
using SpreadSheetTasks;
using System.Data;

var dt = new DataTable();
dt.Columns.Add("Index", typeof(int));
for (int i = 0; i < 25_000; i++)
    dt.Rows.Add(i);

using (var writer = new XlsxWriter("events_demo.xlsx"))
{
    writer.OnCompress += () => Console.WriteLine("Starting compression...");
    writer.On10k += (row) => Console.WriteLine($"Written {row} rows...");

    writer.AddSheet("LargeData");
    writer.WriteSheet(dt.CreateDataReader());
}
```

### Document properties

For full metadata (File → Info and Advanced Properties → Custom in Excel),
assign `DocumentProperties` in XLSX or XLSB. Text fields, `Created`/`Modified`
timestamps and custom properties (string, bool, integer, floating point,
`DateTime`/`DateTimeOffset`) are written to `docProps/core.xml`, `app.xml` and
`custom.xml`. Names and value types are validated at assignment.

```csharp
using SpreadSheetTasks;
using System.Data;

var dt = new DataTable();
dt.Columns.Add("Col1", typeof(string));
dt.Rows.Add("Data");

using (var writer = ExcelWriter.CreateWriter("docprop.xlsx"))
{
    writer.DocPropertyProgramName = "MyApplication";
    writer.DocumentProperties = new DocumentProperties
    {
        Title = "Quarterly report",
        Author = "Finance team",
        Manager = "CFO",
        Company = "ACME",
        Created = new DateTime(2024, 10, 1, 12, 0, 0, DateTimeKind.Utc),
        Custom = new Dictionary<string, object?>
        {
            ["Project"] = "Alpha",
            ["Revision"] = 3,
            ["Approved"] = true,
        },
    };
    writer.AddSheet("Sheet1");
    writer.WriteSheet(dt.CreateDataReader());
}
```

`DocumentProperties.Application` overrides `DocPropertyProgramName` as the
`app.xml` application name (and defaults to `"Microsoft Excel"` when only
`DocumentProperties` is set). For the minimal legacy metadata, keep setting
just `DocPropertyProgramName`:

```csharp
using (var writer = ExcelWriter.CreateWriter("docprop.xlsx"))
{
    writer.DocPropertyProgramName = "MyApplication";
    writer.AddSheet("Sheet1");
    writer.WriteSheet(dt.CreateDataReader());
}
```

> **Note:** The old name `DocPopertyProgramName` is still available with an `[Obsolete]` warning.

### SuppressYear1000Dates

Suppresses DateTime values where the year is 1000 (Excel serial date 0):

```csharp
using SpreadSheetTasks;
using System.Data;

var dt = new DataTable();
dt.Columns.Add("Date", typeof(DateTime));
dt.Rows.Add(new DateTime(1000, 1, 1)); // will be suppressed
dt.Rows.Add(new DateTime(2026, 6, 1)); // normal

using (var writer = ExcelWriter.CreateWriter("suppress.xlsx"))
{
    writer.SuppressYear1000Dates = true;
    writer.AddSheet("Sheet1");
    writer.WriteSheet(dt.CreateDataReader());
}
```

> **Note:** The old name `SuppressSomeDate` is still available with an `[Obsolete]` warning.

---

## Reading Excel Files

### Basic read

```csharp
using SpreadSheetTasks;

using (var reader = new XlsxOrXlsbReadOrEdit())
{
    reader.Open("file.xlsx"); // auto-detects xlsx/xlsb by extension
    reader.ActualSheetName = "Sheet1";

    object[]? row = null;
    while (reader.Read())
    {
        row ??= new object[reader.FieldCount];
        reader.GetValues(row);
        // process row...
    }
}
```

`Open` uses read-only, shared access (`FileAccess.Read`, `FileShare.Read`), so
read-only files can be opened and several readers in the same process can read
the same workbook concurrently. Pass `updateMode: true` only when the file must
be modified; that mode requires write access and exclusive sharing.

### Read from a stream

`Open(Stream)` accepts any seekable stream and detects XLSX/XLSB from the
package entries. The reader takes ownership of the stream and disposes it with
the reader. This is useful for in-memory data, cloud downloads or benchmarks
that should not measure disk I/O:

```csharp
using SpreadSheetTasks;

byte[] bytes = File.ReadAllBytes("data.xlsx");
using var input = new MemoryStream(bytes, writable: false);
using var reader = new XlsxOrXlsbReadOrEdit();
reader.Open(input); // format detected from xl/workbook.xml or xl/workbook.bin
reader.ActualSheetName = "Sheet1";

while (reader.Read())
{
    string name = reader.GetString(0);
}
```

### Read with typed getters

```csharp
using SpreadSheetTasks;

using (var reader = new XlsxOrXlsbReadOrEdit())
{
    reader.Open("data.xlsx");
    reader.ActualSheetName = "Sheet1";

    while (reader.Read())
    {
        string name = reader.GetString(0);
        int age = reader.GetInt32(1);
        double salary = reader.GetDouble(2);
        DateTime? hireDate = null;

        // GetDateTime throws InvalidCastException if cell is not a DateTime
        try { hireDate = reader.GetDateTime(3); }
        catch (InvalidCastException) { }
    }
}
```

### GetRowsOfSheet

```csharp
using SpreadSheetTasks;

using (var reader = new XlsxOrXlsbReadOrEdit())
{
    reader.Open("data.xlsx");
    int totalRows = reader.GetRowsOfSheet("Sheet1").Count();
}
```

`GetRowsOfSheet` (and `GetRowsOfXlsx` / `GetRowsOfXlsb`) returns a new `object[]` for every row, so rows can be stored or materialized safely.

For large sheets where each row is consumed before the next one is read, use `GetRowsOfSheetReadOnly`. It reuses a single array for all rows; a row is valid only until the next iteration, so copy the values you need inside the loop.

```csharp
foreach (var row in reader.GetRowsOfSheetReadOnly("Sheet1"))
{
    // Consume row[] here; do not keep a reference to it.
}
```

> **Breaking change:** earlier versions returned a shared buffer from `GetRowsOfSheet`. Code that relied on that buffer for speed should switch to `GetRowsOfSheetReadOnly`.

### Get sheet names

```csharp
using SpreadSheetTasks;

using (var reader = new XlsxOrXlsbReadOrEdit())
{
    reader.Open("multi.xlsx");
    string[] sheetNames = reader.GetSheetNames();

    foreach (string name in sheetNames)
    {
        reader.ActualSheetName = name;
        Console.WriteLine($"Sheet: {name}");
    }
}
```

> **Note:** The old name `GetScheetNames()` is still available with an `[Obsolete]` warning.

### RowCount and ResultsCount

```csharp
using SpreadSheetTasks;

using (var reader = new XlsxOrXlsbReadOrEdit())
{
    reader.Open("data.xlsx");
    reader.ActualSheetName = "Sheet1";

    int rowCount = reader.RowCount;        // estimated row count
    int sheetCount = reader.ResultsCount;  // number of sheets
}
```

### TreatAllColumnsAsText

```csharp
using SpreadSheetTasks;

using (var reader = new XlsxOrXlsbReadOrEdit())
{
    reader.Open("data.xlsx");
    reader.TreatAllColumnsAsText = true; // all values returned as strings
    reader.ActualSheetName = "Sheet1";

    while (reader.Read())
    {
        string val = reader.GetString(0);
    }
}
```

### UseMemoryStreamInXlsb

```csharp
using SpreadSheetTasks;

using (var reader = new XlsxOrXlsbReadOrEdit())
{
    reader.UseMemoryStreamInXlsb = false; // lower RAM usage, slightly slower
    reader.Open("data.xlsb");
    reader.ActualSheetName = "Sheet1";

    while (reader.Read()) { /* ... */ }
}
```

### Read in update mode (legacy XLSX API)

```csharp
using SpreadSheetTasks;
using System.Data;

// Open existing file in update mode and replace sheet data
using (var reader = new XlsxOrXlsbReadOrEdit())
{
    reader.Open("existing.xlsx", updateMode: true);

    var newData = new DataTable();
    newData.Columns.Add("Name", typeof(string));
    newData.Columns.Add("Score", typeof(int));
    newData.Rows.Add("Alice", 95);
    newData.Rows.Add("Bob", 87);

    string range = reader.ReplaceSheetData("Sheet1", newData.CreateDataReader());
    Console.WriteLine($"Replaced range: {range}");
}
```

For replacement of existing workbooks, prefer `XlsxUpdater`/`XlsbUpdater`
below. They preserve worksheet metadata and support both formats.

### GetExcelDataType / GetNativeValue

For advanced scenarios where you need raw cell type information or minimal overhead:

```csharp
using SpreadSheetTasks;

using (var reader = new XlsxOrXlsbReadOrEdit())
{
    reader.Open("data.xlsx");
    reader.ActualSheetName = "Sheet1";

    while (reader.Read())
    {
        // Recommended: use typed getters
        string name = reader.GetString(0);

        // Inspect cell type at column 1
        ExcelDataType type = reader.GetExcelDataType(1);

        // High‑performance escape hatch (check type first!)
        if (type == ExcelDataType.Double)
        {
            ref FieldInfo field = ref reader.GetNativeValue(1);
            double val = field.doubleValue;
        }

        // Or get the entire row as a ref to the internal buffer
        ref FieldInfo[] row = ref reader.GetNativeValues();

        // Non-boxing span over the current row (valid until the next Read())
        ReadOnlySpan<FieldInfo> current = reader.CurrentRow;
    }
}
```

`CurrentRow` is the preferred low-allocation API: it returns a
`ReadOnlySpan<FieldInfo>` over the same per-instance buffer, with no
`object[]` allocation and no boxing. Check `FieldInfo.type` before reading a
union field.

| `ExcelDataType` | Meaning | `FieldInfo` union field |
|---|---|---|
| `Null` | Empty cell | — |
| `Int32` | 32‑bit integer | `int32Value` |
| `Int64` | 64‑bit integer | `int64Value` |
| `Double` | Floating‑point number | `doubleValue` |
| `DateTime` | Date/time | `dtValue` |
| `Boolean` | True/false | `boolValue` |
| `String` | Text | `strValue` |

> **`GetNativeValue` / `GetNativeValues` are marked `[Obsolete]` and `[EditorBrowsable(Never)]`.** Use typed getters (`GetString`, `GetInt32`, etc.) for general code. Only use `GetNativeValue` in hot paths where every allocation counts. Always call `GetExcelDataType()` first to check the discriminator.

### Editable Workbook model

For random access by cell coordinate (the `load_workbook` analogue), load the
workbook into the in-memory model, edit cells by A1 reference, and save.
Saving applies only the changed cells through the format updater, so styles,
objects and untouched sheets are preserved:

```csharp
using SpreadSheetTasks;

using var workbook = Workbook.Load("data.xlsx"); // .xlsx, .xlsm or .xlsb
Worksheet data = workbook["Data"];              // or workbook[0]
data["B2"] = 999;
data["D2"] = "new";
data["A3"] = null;                              // clears the cell
data["C4"] = new Formula("B2*2", value: 1998);
workbook.Save();                    // overwrite the source file
workbook.Save("copy.xlsx");         // …or save to a new path (rebinds the model)
```

`Worksheet` also offers `GetCell`/`SetCell`, `MaxRow`/`MaxColumn` (one-based)
and `GetValues()` (the sheet as a null-padded jagged array from A1).
Workbooks loaded from an `http://`/`https://` URI are read-only:
`Save` throws `NotSupportedException`. Saving a loaded workbook to the other
format (`.xlsx`/`.xlsm` ↔ `.xlsb`) rewrites it through the streaming writers
with values, named styles and style assignments; formulas, file cell styles
and package objects are not carried over, and the model rebinds to the new
file.

Sheet structure is managed on the model and staged on save through the
updaters (formulas referencing a renamed sheet are rewritten):

```csharp
workbook.AddSheet("Summary", index: 0);
workbook.RenameSheet("Lists", "Items");
workbook.RemoveSheet("Extra");
workbook.MoveSheet(workbook["Items"], 0);
workbook.Save();
```

`Workbook.Create()` builds a brand-new workbook in memory;
`Save(path)` writes it (.xlsx/.xlsm/.xlsb) and rebinds the model to the file:

```csharp
using var created = Workbook.Create();
created.AddSheet("Data")["A1"] = "Region";
created.Save("new.xlsx");
```

Named cell styles work the same way in the streaming writers and in
created workbooks: register the style, then assign it to cells
(`StyledCell` in writers, `SetCellStyleName` in the model):

```csharp
using var writer = new XlsxWriter("styled.xlsx"); // or XlsbWriter
var title = new NamedStyle("Title",
    new Font(bold: true),
    new PatternFill("solid", new Color(rgb: "008000")),
    null, null, null, null);
writer.AddNamedStyle(title);
writer.AddSheet("Data");
writer.WriteSheet(new object?[][] { [new StyledCell("Hello", title.ToCellStyle())] }, headers: false);
```

`Workbook.NamedStyles` lists the styles found on load, and
`Workbook.AddNamedStyle` registers new ones (written through the
writers for `Workbook.Create()` workbooks and through
`XlsxUpdater.AddNamedStyle`/`XlsbUpdater.AddNamedStyle` for loaded
files; per-cell assignments on loaded workbooks are applied on save
through the updaters' `UpdateCellsWithStyles`). `Worksheet.AppendRow`
adds a row after the last used row.

Loaded workbooks also expose their objects: `Worksheet.Pivots` exposes
`PivotInfo` (mutable `RowFieldIndexes`/`ColumnFieldIndexes`/`PageFieldIndexes`
and `Values`), `Worksheet.Slicers`/`Timelines` expose `SlicerInfo`/`TimelineInfo`
(mutable captions, pivot-slicer `SelectedIndexes` and timeline `Start`/`End`),
`Worksheet.Hyperlinks` exposes `HyperlinkInfo`, `Worksheet.Charts` exposes
`ChartInfo` (mutable `Title` and series formulas/title text), and
`Workbook.Chartsheets` exposes chartsheets with their `LoadedChart`.
`RenamePivot`/`RemovePivot`, `RenameSlicer`/`RemoveSlicer`,
`RenameTimeline`/`RemoveTimeline` and `RemoveChart` stage object cleanup;
property edits are detected against the loaded snapshot on `Save`. Pivot
definition edits re-render the pivot from the current source table values
(or patch only the changed data fields when the layout is unchanged), and
slicer/timeline caption, selection and bounds edits are written in place:

```csharp
using var workbook = Workbook.Load("report.xlsx"); // or .xlsb / .xlsm
PivotInfo pivot = workbook["Data"].Pivots[0];
pivot.ColumnFieldIndexes = [2, 1];
pivot.Values =
[
    new PivotValueInfo(3, "sum", "SumSales"),
    new PivotValueInfo(3, "count", "CountSales"),
];
if (workbook["Data"].Slicers.Count > 0 && workbook["Data"].Slicers[0].IsPivotSlicer)
    workbook["Data"].Slicers[0].SelectedIndexes = [0];
if (workbook["Data"].Charts.Count > 0)
    workbook["Data"].Charts[0].Title = "Updated chart";
workbook.Save();
```

New chartsheets are added with
`workbook.AddChartsheet("Chart1", chart, sourceSheet: "Data")`; the chart,
drawing and chartsheet parts are written on save in both formats.

For append-only building without loading anything back, use the
write-only workbook (rows are buffered and streamed through the writers
on save; disposing without saving writes no file):

```csharp
using var wob = WriteOnlyWorkbook.Create("rows.xlsx");
WriteOnlyWorksheet sheet = wob.AddSheet("Data");
sheet.Append(["Region", "Sales"]);
sheet.Append(["North", 120]);
wob.Save();
```

---

## Factory method (ExcelWriter.CreateWriter)

```csharp
using SpreadSheetTasks;
using System.Data;

// Automatically selects XlsxWriter or XlsbWriter based on file extension
using (var writer = ExcelWriter.CreateWriter("data.xlsx"))
{
    writer.AddSheet("Sheet1");
    var dt = new DataTable();
    dt.Columns.Add("Col1", typeof(string));
    dt.Rows.Add("Hello");
    writer.WriteSheet(dt.CreateDataReader());
}
```

---

## Update existing XLSX/XLSB workbooks

`XlsxUpdater` and `XlsbUpdater` replace the contents of one existing worksheet
without rebuilding the workbook. Other worksheets and package parts remain
untouched. The API is intentionally limited to `.xlsx`, `.xlsm` and `.xlsb`.
`XlsxUpdater` also opens macro-enabled `.xlsm` workbooks: `xl/vbaProject.bin`
and its content type/relationship are preserved byte-for-byte, and saving a
VBA-bearing package as `.xlsx` is refused (it would strip the macros in Excel).

```csharp
using SpreadSheetTasks;
using System.Data;

var table = new DataTable();
table.Columns.Add("Category", typeof(string));
table.Columns.Add("Amount", typeof(decimal));
table.Rows.Add("A", 100m);
table.Rows.Add("B", 200m);

using var updater = new XlsxUpdater("report.xlsx");
updater.ReplaceSheetData("Data", table,
    new ReplaceSheetDataOptions { Headers = ["Category", "Amount"] });
updater.Save("report-updated.xlsx");
```

For a binary workbook use the same calls with `XlsbUpdater` and `.xlsb` paths:

```csharp
using var updater = new XlsbUpdater("report.xlsb");
updater.ReplaceSheetData("Data", new object?[][]
{
    ["A", 100],
    ["B", 200]
}, new ReplaceSheetDataOptions { Headers = ["Category", "Amount"] });
updater.Save("report-updated.xlsb");
```

The overloads accept `IDataReader`, `DataTable`, `object?[][]` and
`IReadOnlyList<object?[]>`. `Headers` is optional; when supplied it becomes
row 1 and the data starts at row 2. Without it, the supplied rows start at
row 1. Trailing completely empty rows are omitted, while empty rows in the
middle are retained. Existing column styles are reused where possible;
`ReplaceSheetDataStyleFallback.General` selects the workbook's General style.

With `XlsbUpdater`, replacement rows may also contain `Formula` and
`ArrayFormula` values: they are compiled with the BIFF12 compiler against the
workbook's existing defined names, external-sheet references and tables, and
the workbook's name/external records are rewritten with a recalculation
request (the calculation chain is dropped). A formula referencing an undefined
name or unknown worksheet fails the replacement without changing the package.
Both updaters expose defined-name CRUD over the existing workbook —
`GetDefinedNames()`, `SetDefinedName(...)`/`SetDefinedNames(...)` and
`RemoveDefinedName(name, scope)`/`RemoveDefinedNames(...)`. On XLSB, removal
tombstones the name slot so stored formula indexes stay valid; on XLSX the
names are edited in `workbook.xml` directly and recalculation is requested on
load. Both updaters also set protection with
`SetSheetProtection(sheet, protection)` and
`SetWorkbookProtection(protection)`.

Both updaters also offer sparse point edits through
`UpdateCells(sheet, cells, styles)`:

```csharp
updater.UpdateCells("Data", new Dictionary<string, object?>
{
    ["B2"] = new Formula("A1+B1", value: 30),
    ["A2"] = 99,
    ["B1"] = null, // clears the cell
}, new Dictionary<string, int> { ["A1"] = 2 }); // style-only: keeps the value
```

Untouched rows and cells are preserved byte-for-byte, new rows are inserted in
order, and edits into merged ranges (other than the top-left cell) or into
array/shared/data-table formula groups are refused before anything is staged.
A failed edit leaves the package unchanged; editing or writing formulas
requests recalculation on load (and drops the calculation chain).

Both updaters also patch sheet features in place, mirroring xlspy:

```csharp
updater.SetMergedCells("Data", ["A3:B3"]); // replaces the list; [] clears
updater.SetDataValidations("Data", [new DataValidation("whole", "A1:A2", 1, 10)]);
updater.SetHyperlinks("Data", new Dictionary<string, Hyperlink?>
{
    ["B1"] = new Hyperlink("https://example.com/report", tooltip: "tip"),
    ["A2"] = null, // removes that cell's link; other links are kept
});
updater.SetComments("Data", new Dictionary<string, Comment?>
{
    ["A1"] = new Comment("first", "Jan"),
    ["B2"] = null, // removes that note; untouched notes and shapes are preserved
});
var notes = updater.GetComments("Data"); // classic notes, keyed by cell reference
```

Hyperlink and comment edits touch only the targeted cells' links/notes
(relationships no longer used are dropped; a comment edit that leaves no
notes removes the comments/VML parts and the legacy-drawing link). Comments
on merged cells must use the top-left cell, and a classic note cannot replace
a threaded comment's cell.

Excel 365 conversations patch the same way through
`GetThreadedComments(sheet)` / `SetThreadedComments(sheet, changes)` on both
updaters (null removes a conversation). The setter writes the threaded and
people parts plus the hidden classic companion note Excel uses to link a
conversation to its cell, refuses to replace a classic note's cell, and drops
the people part when the last conversation goes:

```csharp
var thread = new ThreadedComment("hello thread", "Jan", resolved: true);
thread.Reply("reply text", "Bob");
updater.SetThreadedComments("Data", new Dictionary<string, ThreadedComment?>
{
    ["A1"] = thread,
    ["B2"] = null,
});
```

Both updaters also manage the workbook's sheets (`XlsbUpdater` over the
binary bundle records, remapping formula sheet indexes and local defined
names on reorder/remove):
`AddSheet(name, index, state)` inserts an empty worksheet (returning its part
path), `RemoveSheet(name)` drops the sheet and the parts only it used (local
defined names go with it and later `localSheetId`s shift; sheets hosting or
feeding pivot tables are refused), `RenameSheet(old, new)` rewrites sheet
references in formulas, defined names, hyperlinks and charts,
`ReorderSheets(order)` reorders the tabs (remapping local defined names and
the active tab), and `GetSheetStates()`/`SetSheetState(name, state)` plus
`GetActiveSheet()`/`SetActiveSheet(index)` cover visibility and the opening
sheet. Sheet names are validated like Excel's (1–31 chars, no `: \ / ? * [ ]`,
no surrounding apostrophes, not `History`, no case-insensitive duplicates).

When a pivot cache uses the replaced worksheet as its source, the updater also
changes the source range and record count and marks the cache and dependent
pivot table for refresh on opening in Excel. It does not require Excel or COM
for normal operation. To validate generated files on Windows with Microsoft
Excel installed, run:

```powershell
.\tools\Validate-ExcelCom.ps1 -Path .\report-updated.xlsx -RequireExcel
```

`Save()` with no path overwrites the source safely; `ToArray()` returns the
complete updated package for callers that need byte-oriented output.

## Command line

The `SpreadSheetTasks.Cli` project (`source/Cli`) builds a command-line tool
mirroring xlspy's CLI, over the same reader/writer/updater APIs:

```powershell
dotnet run --project source\Cli -- sheets report.xlsx
SpreadSheetTasks.Cli inspect report.xlsb --json
SpreadSheetTasks.Cli extract report.xlsx --sheet Data --format json -o data.json
SpreadSheetTasks.Cli extract report.xlsx --all-sheets -o ./out
SpreadSheetTasks.Cli replace report.xlsx --sheet Data --from data.csv --coerce --in-place
SpreadSheetTasks.Cli convert report.xlsx report.xlsb --values-only
SpreadSheetTasks.Cli diff left.xlsx right.xlsx   # exit 1 when cells differ
```

Commands: `inspect` (sheets, sizes, states, object counts and defined-name
count, text or `--json`), `sheets`, `validate` (`--quick` skips reading
rows), `convert` (full fidelity through the Workbook model: same-format
conversions preserve the package via the updaters, cross-format
conversions rewrite values, named styles and assignments through the
writers) and `convert --values-only` (streams cell values),
`extract` (CSV/JSONL/JSON to stdout or an atomically written file, with
`--header/--no-header`, `--formulas`, `--limit` and `--all-sheets` into a
directory), `replace` (CSV/JSONL/JSON input with optional `--coerce` typing
through the updaters' `ReplaceSheetData`), and `diff` (cell-by-cell with
`--max-diffs`, `--json`, exit code 1 on differences). Extract trims trailing
empty cells per row like xlspy's reader.

---

## Low-level existing XLSX writing

### XlsxWriter.WriteToExisting

Write data directly into an existing sheet's XML stream inside a `.xlsx` Zip archive:

```csharp
using SpreadSheetTasks;
using System.Data;
using System.IO;
using System.IO.Compression;

using (var archive = ZipFile.Open("existing.xlsx", ZipArchiveMode.Update))
{
    var entry = archive.GetEntry("xl/worksheets/sheet1.xml");
    using var sheetWriter = new StreamWriter(entry.Open());

    var dt = new DataTable();
    dt.Columns.Add("Name", typeof(string));
    dt.Columns.Add("Value", typeof(int));
    dt.Rows.Add("Alice", 100);

    XlsxWriter.WriteToExisting(sheetWriter, dt.CreateDataReader());
}
```

### ReplaceSheetData + ReplacePivotTableDim

For the built‑in update mode (handles full sheet replacement and pivot table references):

```csharp
using SpreadSheetTasks;
using System.Data;

using (var reader = new XlsxOrXlsbReadOrEdit())
{
    reader.Open("report.xlsx", updateMode: true);

    var newData = new DataTable();
    newData.Columns.Add("Product", typeof(string));
    newData.Columns.Add("Revenue", typeof(decimal));
    newData.Rows.Add("Widget", 50000m);
    newData.Rows.Add("Gadget", 75000m);

    // Replace sheet data and get the new cell range
    string range = reader.ReplaceSheetData("Sheet1", newData.CreateDataReader());

    // Point the pivot table to the new range
    reader.ReplacePivotTableDim("PivotTable1", range, doRefreshOnLoad: true);
}
```

---

## Breaking Changes in v1.0.0

When upgrading from v0.6.x to v1.0.0, the following renames may require updates:

| Old (v0.6.1) | New (v1.0.0) | Notes |
|---|---|---|
| `GetScheetNames()` | `GetSheetNames()` | Typo fix |
| `DocPopertyProgramName` | `DocPropertyProgramName` | Typo fix |
| `SuppressSomeDate` | `SuppressYear1000Dates` | Clarifies intent |
| `overLimit` parameter | `maxRows` parameter | Affects `WriteSheet` calls |
| `RowCount` returns `123123123` for unknown | `RowCount` returns `-1` for unknown | Sentinel value fix |
| `FormattingStreamWriter` (public) | `FormattingStreamWriter` (internal) | Was never intended for public use |
| `UseMemoryStreamInXlsb` (field) | `UseMemoryStreamInXlsb` (property) | Follows .NET conventions |
| Duplicate `F.SHORT_DATE` etc. | Marked `[Obsolete]` | Use canonical name |

All old names remain available with `[Obsolete]` warnings — code compiles but produces warnings.

---

## Format constants (F class)

| Constant | Format String | Description |
|----------|---------------|-------------|
| `F.THOUSANDS_SEP` | `#,##0` | Number with thousands separator |
| `F.CURRENCY_PLN` | `#,##0.00 "zł"` | Polish currency |
| `F.CURRENCY_EUR` | `#,##0.00 €` | Euro currency |
| `F.PERCENTAGE` | `0%` | Percentage |
| `F.SCIENTIFIC` | `0.00E+00` | Scientific notation |
| `F.TWO_DECIMALS` | `#,##0.00` | Number with 2 decimals |
| `F.TEXT` | `@` | Text format |
| `F.LEADING_ZEROS` | `000000000` | Leading zeros (9 digits) |
| `F.DATE_SHORT` | `dd.mm.yyyy` | Short date |
| `F.DATE_LONG` | `d mmmm yyyy` | Long date |
| `F.DATE_ISO` | `yyyy-mm-dd` | ISO date |
| `F.DATETIME_SHORT` | `dd.mm.yyyy hh:mm` | Short date/time |
| `F.DATETIME_LONG` | `d mmmm yyyy hh:mm:ss` | Long date/time |
| `F.DATETIME_ISO` | `yyyy-mm-dd"T"hh:mm:ss` | ISO date/time |
| `F.TIME_HH_MM` | `hh:mm` | Time (hours:minutes) |
| `F.TIME_HH_MM_SS` | `hh:mm:ss` | Time (hours:minutes:seconds) |
| `F.TIME_12H` | `h:mm AM/PM` | 12-hour time |
| `F.TIME_MS` | `hh:mm:ss.000` | Time with milliseconds |

> **Duplicate constants:** `F.SHORT_DATE`, `F.LONG_DATE`, `F.SHORT_DATE_TIME`, `F.LONG_DATE_TIME`, `F.ISO_DATE`, `F.ISO_DATE_TIME` are `[Obsolete]` — use `F.DATE_SHORT`, `F.DATE_LONG`, `F.DATETIME_SHORT`, `F.DATETIME_LONG`, `F.DATE_ISO`, `F.DATETIME_ISO` instead.
