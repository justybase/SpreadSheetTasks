using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;

namespace SpreadSheetTasks;

/// <summary>
/// A rectangle, rounded rectangle, ellipse or text box over the sheet,
/// mirroring xlspy's <c>Shape</c>. <see cref="Anchor"/> is the top-left cell;
/// <see cref="Width"/> and <see cref="Height"/> are pixels. <see cref="Fill"/>
/// and <see cref="Line"/> are <c>#RRGGBB</c> colours or null for no fill /
/// no outline. <see cref="Text"/> may hold several lines separated by
/// <c>"\n"</c>; with <see cref="LinkCell"/> set, Excel fills the text from
/// that cell and keeps it up to date.
/// </summary>
public sealed class Shape
{
    private static readonly HashSet<string> Kinds = new(StringComparer.Ordinal)
    {
        "rect", "round", "ellipse", "textbox",
    };
    private static readonly HashSet<string> Alignments = new(StringComparer.Ordinal) { "left", "center", "right" };
    private static readonly HashSet<string> VerticalAlignments = new(StringComparer.Ordinal) { "top", "center", "bottom" };
    private static readonly Regex ColorPattern = new(@"\A#([0-9A-Fa-f]{6})\z", RegexOptions.CultureInvariant);

    public Shape(
        string anchor,
        int width = 200,
        int height = 80,
        string kind = "rect",
        string? text = null,
        string? fill = null,
        string? line = null,
        double fontSize = 11,
        string fontColor = "#000000",
        bool bold = false,
        string align = "left",
        string valign = "top",
        string? linkCell = null,
        string? name = null)
    {
        ArgumentNullException.ThrowIfNull(anchor);
        var bounds = A1Reference.ParseRangeBounds(anchor);
        if (bounds.FirstColumn != bounds.LastColumn || bounds.FirstRow != bounds.LastRow)
            throw new ArgumentException($"shape anchor must be a single cell, got '{anchor}'", nameof(anchor));
        if (width <= 0)
            throw new ArgumentException("shape width must be a positive integer of pixels", nameof(width));
        if (height <= 0)
            throw new ArgumentException("shape height must be a positive integer of pixels", nameof(height));
        if (!Kinds.Contains(kind))
            throw new ArgumentException($"shape kind must be one of rect, round, ellipse, textbox, got '{kind}'", nameof(kind));
        if (!Alignments.Contains(align))
            throw new ArgumentException($"shape align must be one of left, center, right, got '{align}'", nameof(align));
        if (!VerticalAlignments.Contains(valign))
            throw new ArgumentException($"shape valign must be one of top, center, bottom, got '{valign}'", nameof(valign));
        if (text is not null)
            XmlTextRules.CheckXmlText(text, "shape text", nameof(text));
        if (fill is not null)
            ValidateColor(fill, "fill", nameof(fill));
        if (line is not null)
            ValidateColor(line, "line", nameof(line));
        ValidateColor(fontColor, "font_color", nameof(fontColor));
        if (!double.IsFinite(fontSize) || fontSize < 1 || fontSize > 409)
            throw new ArgumentException("shape font_size must be between 1 and 409 points", nameof(fontSize));
        if (linkCell is not null)
        {
            var linkBounds = A1Reference.ParseRangeBounds(linkCell);
            if (linkBounds.FirstColumn != linkBounds.LastColumn || linkBounds.FirstRow != linkBounds.LastRow)
                throw new ArgumentException($"link_cell must be a single cell, got '{linkCell}'", nameof(linkCell));
        }
        if (name is not null)
        {
            ArgumentException.ThrowIfNullOrEmpty(name, nameof(name));
            XmlTextRules.CheckXmlText(name, "shape name", nameof(name));
        }

        Anchor = anchor;
        Width = width;
        Height = height;
        Kind = kind;
        Text = text;
        Fill = fill;
        Line = line;
        FontSize = fontSize;
        FontColor = fontColor;
        Bold = bold;
        Align = align;
        Valign = valign;
        LinkCell = linkCell;
        Name = name;
    }

    private static void ValidateColor(string value, string name, string paramName)
    {
        if (!ColorPattern.IsMatch(value))
            throw new ArgumentException($"{name} must be an RGB hex colour such as '#1F4E79', got '{value}'", paramName);
    }

    internal static string ColorHex(string value)
        => value[1..].ToUpperInvariant();

    public string Anchor { get; }
    public int Width { get; }
    public int Height { get; }
    public string Kind { get; }
    public string? Text { get; }
    public string? Fill { get; }
    public string? Line { get; }
    public double FontSize { get; }
    public string FontColor { get; }
    public bool Bold { get; }
    public string Align { get; }
    public string Valign { get; }
    public string? LinkCell { get; }
    public string? Name { get; }
}

/// <summary>Shape drawing frames (<c>oneCellAnchor</c>/<c>sp</c>), ported from xlspy's shapes module.</summary>
internal static class ShapeParts
{
    private const int EmuPerPixel = 9525;

    private static readonly byte[] FieldNamespace =
        Convert.FromHexString("6f1d8c2a3b7e4f0a9d4c2e8a5b1c7f30");

    internal static Shape[] Normalize(IEnumerable<Shape>? shapes)
    {
        if (shapes is null)
            return [];
        Shape[] result = shapes.ToArray();
        if (result.Any(shape => shape is null))
            throw new ArgumentException("shapes must be Shape instances");
        return result;
    }

    private static string EscapeText(string value) => value
        .Replace("&", "&amp;", StringComparison.Ordinal)
        .Replace("<", "&lt;", StringComparison.Ordinal)
        .Replace(">", "&gt;", StringComparison.Ordinal);

    private static string EscapeAttribute(string value) => EscapeText(value)
        .Replace("\"", "&quot;", StringComparison.Ordinal);

    private static string Uuid5(string name)
    {
        byte[] nameBytes = Encoding.UTF8.GetBytes(name);
        byte[] input = new byte[FieldNamespace.Length + nameBytes.Length];
        FieldNamespace.CopyTo(input, 0);
        nameBytes.CopyTo(input, FieldNamespace.Length);
        byte[] hash = SHA1.HashData(input);
        Span<byte> uuid = hash.AsSpan(0, 16);
        uuid[6] = (byte)((uuid[6] & 0x0F) | 0x50);
        uuid[8] = (byte)((uuid[8] & 0x3F) | 0x80);
        string hex = Convert.ToHexString(uuid);
        return $"{hex[..8]}-{hex[8..12]}-{hex[12..16]}-{hex[16..20]}-{hex[20..32]}";
    }

    private static string RunProperties(Shape shape, string tag)
    {
        string bold = shape.Bold ? " b=\"1\"" : string.Empty;
        long size = (long)Math.Round(shape.FontSize * 100);
        return $"<a:{tag} lang=\"en-US\" sz=\"{size}\"{bold} dirty=\"0\">"
            + $"<a:solidFill><a:srgbClr val=\"{Shape.ColorHex(shape.FontColor)}\"/></a:solidFill></a:{tag}>";
    }

    private static string Paragraphs(Shape shape, int position)
    {
        string text = shape.Text ?? string.Empty;
        string align = shape.Align switch { "center" => "ctr", "right" => "r", _ => "l" };
        string[] lines = text.Length > 0 ? text.Split('\n') : [string.Empty];
        var paragraphs = new StringBuilder();
        for (int index = 0; index < lines.Length; index++)
        {
            string line = lines[index];
            string escaped = EscapeText(line);
            string body;
            if (shape.LinkCell is not null && index == 0)
            {
                string fieldId = "{" + Uuid5($"{position}:{shape.Anchor}").ToUpperInvariant() + "}";
                body = $"<a:fld id=\"{fieldId}\" type=\"TxLink\">{RunProperties(shape, "rPr")}"
                    + $"<a:pPr algn=\"{align}\"/><a:t>{escaped}</a:t></a:fld>";
            }
            else if (line.Length > 0)
            {
                body = $"<a:r>{RunProperties(shape, "rPr")}<a:t>{escaped}</a:t></a:r>";
            }
            else
            {
                body = string.Empty;
            }
            paragraphs.Append($"<a:p><a:pPr algn=\"{align}\"/>{body}{RunProperties(shape, "endParaRPr")}</a:p>");
        }
        return paragraphs.ToString();
    }

    internal static string BuildFrameXml(Shape shape, int objectId)
    {
        var bounds = A1Reference.ParseRangeBounds(shape.Anchor);
        long cx = (long)shape.Width * EmuPerPixel;
        long cy = (long)shape.Height * EmuPerPixel;
        string name = shape.Name ?? $"Shape {objectId.ToString(CultureInfo.InvariantCulture)}";
        string textLink = shape.LinkCell is not null
            ? $" textlink=\"{LinkReference(shape.LinkCell)}\""
            : string.Empty;
        string box = shape.Kind == "textbox" ? " txBox=\"1\"" : string.Empty;
        string preset = shape.Kind switch
        {
            "round" => "roundRect",
            "ellipse" => "ellipse",
            _ => "rect",
        };
        string fill = shape.Fill is not null
            ? $"<a:solidFill><a:srgbClr val=\"{Shape.ColorHex(shape.Fill)}\"/></a:solidFill>"
            : "<a:noFill/>";
        string outline = shape.Line is not null
            ? $"<a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"{Shape.ColorHex(shape.Line)}\"/></a:solidFill></a:ln>"
            : "<a:ln><a:noFill/></a:ln>";
        string valign = shape.Valign switch { "center" => "ctr", "bottom" => "b", _ => "t" };
        var builder = new StringBuilder();
        builder.Append("<oneCellAnchor><from><col>")
            .Append(bounds.FirstColumn.ToString(CultureInfo.InvariantCulture))
            .Append("</col><colOff>0</colOff><row>")
            .Append(bounds.FirstRow.ToString(CultureInfo.InvariantCulture))
            .Append("</row><rowOff>0</rowOff></from>")
            .Append($"<ext cx=\"{cx.ToString(CultureInfo.InvariantCulture)}\" cy=\"{cy.ToString(CultureInfo.InvariantCulture)}\"/>")
            .Append($"<sp macro=\"\"{textLink}>")
            .Append("<nvSpPr><cNvPr id=\"")
            .Append(objectId.ToString(CultureInfo.InvariantCulture))
            .Append("\" name=\"").Append(EscapeAttribute(name)).Append("\"/><cNvSpPr")
            .Append(box).Append("/></nvSpPr>")
            .Append("<spPr><a:xfrm><a:off x=\"0\" y=\"0\"/>")
            .Append($"<a:ext cx=\"{cx.ToString(CultureInfo.InvariantCulture)}\" cy=\"{cy.ToString(CultureInfo.InvariantCulture)}\"/></a:xfrm>")
            .Append($"<a:prstGeom prst=\"{preset}\"><a:avLst/></a:prstGeom>")
            .Append(fill).Append(outline).Append("</spPr>")
            .Append($"<txBody><a:bodyPr wrap=\"square\" rtlCol=\"0\" anchor=\"{valign}\"/>")
            .Append("<a:lstStyle/>").Append(Paragraphs(shape, objectId)).Append("</txBody>")
            .Append("</sp><clientData/></oneCellAnchor>");
        return builder.ToString();
    }

    private static string LinkReference(string cell)
    {
        var bounds = A1Reference.ParseRangeBounds(cell);
        return "$" + UpdaterXmlUtils.ColumnToLetters(bounds.FirstColumn)
            + "$" + (bounds.FirstRow + 1).ToString(CultureInfo.InvariantCulture);
    }
}
