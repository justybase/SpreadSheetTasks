using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace SpreadSheetTasks;

/// <summary>
/// Shared chart-part editing for both updaters: chart and drawing parts are
/// XML in XLSX and XLSB packages alike, so title text, series formulas and
/// frame removal share one implementation over the staged package.
/// </summary>
internal static class ChartEditing
{
    /// <summary>The drawing part template for a chartsheet: one absolute-anchored chart frame filling the sheet.</summary>
    internal const string ChartsheetDrawingXml = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n"
        + "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
        + "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">"
        + "<xdr:absoluteAnchor><xdr:pos x=\"0\" y=\"0\"/><xdr:ext cx=\"9293679\" cy=\"6068786\"/>"
        + "<xdr:graphicFrame macro=\"\"><xdr:nvGraphicFramePr><xdr:cNvPr id=\"2\" name=\"Chart 1\"/>"
        + "<xdr:cNvGraphicFramePr><a:graphicFrameLocks noGrp=\"1\"/></xdr:cNvGraphicFramePr>"
        + "</xdr:nvGraphicFramePr><xdr:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/></xdr:xfrm>"
        + "<a:graphic><a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\">"
        + "<c:chart xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" "
        + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rId1\"/>"
        + "</a:graphicData></a:graphic></xdr:graphicFrame>"
        + "<xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>";

    internal sealed record LocatedChart(string ChartPart, string DrawingPart, string HostSheet, string SheetPath, string DrawingRelId);

    internal static LocatedChart FindChart(UpdaterPackage package, IReadOnlyDictionary<string, string> sheetNameToPath, string chartName)
    {
        foreach (var (sheetName, sheetPath) in sheetNameToPath)
        {
            string relsPath = CommentPartEditing.RelationshipsPathFor(sheetPath);
            byte[]? relsBytes = package.TryGetPart(relsPath);
            if (relsBytes is null)
                continue;
            XDocument relsDoc = CommentPartEditing.LoadRelationships(relsBytes);
            XElement relsRoot = relsDoc.Root!;
            XNamespace relsNs = relsRoot.Name.Namespace;
            string directory = sheetPath[..sheetPath.LastIndexOf('/')];
            string? drawingPart = null;
            string? drawingRelId = null;
            foreach (XElement rel in relsRoot.Elements(relsNs + "Relationship"))
            {
                string type = rel.Attribute("Type")?.Value ?? string.Empty;
                if (type.EndsWith("/drawing", StringComparison.Ordinal))
                {
                    drawingPart = XlsxUpdater.NormalizePartTarget(directory, rel.Attribute("Target")?.Value ?? string.Empty);
                    drawingRelId = rel.Attribute("Id")?.Value;
                }
            }
            if (drawingPart is null || drawingRelId is null || !package.Contains(drawingPart))
                continue;
            var drawingDoc = UpdaterXmlUtils.LoadDocument(package.GetPart(drawingPart));
            string drawingDirectory = drawingPart[..drawingPart.LastIndexOf('/')];
            string drawingFile = drawingPart[(drawingPart.LastIndexOf('/') + 1)..];
            Dictionary<string, string> drawingRels = ReadRelationships(package, $"{drawingDirectory}/_rels/{drawingFile}.rels");
            foreach (XmlElement anchor in UpdaterXmlUtils.Descendants(drawingDoc, "oneCellAnchor")
                .Concat(UpdaterXmlUtils.Descendants(drawingDoc, "twoCellAnchor")))
            {
                XmlElement? cNvPr = UpdaterXmlUtils.Descendants(anchor, "cNvPr").FirstOrDefault();
                if (cNvPr is null || !string.Equals(UpdaterXmlUtils.GetAttribute(cNvPr, "name"), chartName, StringComparison.Ordinal))
                    continue;
                XmlElement? chartElement = UpdaterXmlUtils.Descendants(anchor, "chart").FirstOrDefault();
                string? relId = chartElement?.Attributes.Cast<XmlAttribute>().FirstOrDefault(a => a.LocalName == "id")?.Value;
                if (relId is null || !drawingRels.TryGetValue(relId, out string? chartTarget))
                    continue;
                string chartPart = XlsxUpdater.NormalizePartTarget(drawingDirectory, chartTarget);
                return new LocatedChart(chartPart, drawingPart, sheetName, sheetPath, drawingRelId);
            }
        }
        throw new KeyNotFoundException($"chart '{chartName}' was not found.");
    }

    private static Dictionary<string, string> ReadRelationships(UpdaterPackage package, string relsPath)
    {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        byte[]? bytes = package.TryGetPart(relsPath);
        if (bytes is null)
            return result;
        using var stream = new MemoryStream(bytes, writable: false);
        XDocument document = XDocument.Load(stream);
        XNamespace ns = document.Root!.Name.Namespace;
        foreach (XElement rel in document.Root.Elements(ns + "Relationship"))
            result[rel.Attribute("Id")?.Value ?? string.Empty] = rel.Attribute("Target")?.Value ?? string.Empty;
        return result;
    }

    internal static void SetChartTitle(UpdaterPackage package, IReadOnlyDictionary<string, string> sheets, string chartName, string? title)
    {
        LocatedChart located = FindChart(package, sheets, chartName);
        var doc = UpdaterXmlUtils.LoadDocument(package.GetPart(located.ChartPart));
        XmlElement? chart = UpdaterXmlUtils.FirstDescendant(doc, "chart");
        XmlElement? titleElement = chart?.ChildNodes.Cast<XmlNode>().OfType<XmlElement>()
            .FirstOrDefault(e => e.LocalName == "title");
        List<XmlElement> textNodes = titleElement is null
            ? []
            : UpdaterXmlUtils.Descendants(titleElement, "t").ToList();
        if (title is null)
        {
            foreach (XmlElement node in textNodes)
                node.InnerText = string.Empty;
        }
        else if (textNodes.Count > 0)
        {
            textNodes[0].InnerText = title;
            foreach (XmlElement node in textNodes.Skip(1))
                node.InnerText = string.Empty;
        }
        else if (titleElement is not null)
        {
            // Title element without rich text paragraphs: leave a plain text run.
            const string drawingNs = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XmlElement rich = doc.CreateElement("rich", titleElement.NamespaceURI);
            XmlElement t = doc.CreateElement("a", "t", drawingNs);
            t.InnerText = title;
            XmlElement r = doc.CreateElement("a", "r", drawingNs);
            r.AppendChild(t);
            XmlElement p = doc.CreateElement("a", "p", drawingNs);
            p.AppendChild(r);
            XmlElement lst = doc.CreateElement("a", "lstStyle", drawingNs);
            XmlElement bodyPr = doc.CreateElement("a", "bodyPr", drawingNs);
            rich.AppendChild(bodyPr);
            rich.AppendChild(lst);
            rich.AppendChild(p);
            XmlElement tx = doc.CreateElement("tx", titleElement.NamespaceURI);
            tx.AppendChild(rich);
            titleElement.PrependChild(tx);
        }
        package.SetPart(located.ChartPart, UpdaterXmlUtils.SaveDocument(doc));
    }

    internal static void SetSeriesFormula(UpdaterPackage package, IReadOnlyDictionary<string, string> sheets,
        string chartName, int seriesIndex, string kind, string formula)
    {
        LocatedChart located = FindChart(package, sheets, chartName);
        var doc = UpdaterXmlUtils.LoadDocument(package.GetPart(located.ChartPart));
        XmlElement? plotArea = UpdaterXmlUtils.Descendants(doc, "plotArea").FirstOrDefault();
        List<XmlElement> series = plotArea is null
            ? []
            : UpdaterXmlUtils.Descendants(plotArea, "ser").ToList();
        if (seriesIndex < 0 || seriesIndex >= series.Count)
            throw new ArgumentOutOfRangeException(nameof(seriesIndex), $"chart '{chartName}' has {series.Count} series.");
        XmlElement ser = series[seriesIndex];
        string tag = kind switch
        {
            "values" => "val",
            "categories" => "cat",
            "xvalues" => "xVal",
            "yvalues" => "yVal",
            "title" => "tx",
            _ => throw new ArgumentException($"unknown series formula kind '{kind}'", nameof(kind)),
        };
        XmlElement? holder = ser.ChildNodes.Cast<XmlNode>().OfType<XmlElement>()
            .FirstOrDefault(e => e.LocalName == tag);
        if (holder is null)
            throw new InvalidDataException($"chart '{chartName}' series {seriesIndex} has no <{tag}> element.");
        XmlElement? formulaElement = UpdaterXmlUtils.Descendants(holder, "f").FirstOrDefault();
        if (formulaElement is null)
            throw new InvalidDataException($"chart '{chartName}' series {seriesIndex} <{tag}> has no formula reference.");
        formulaElement.InnerText = formula;
        package.SetPart(located.ChartPart, UpdaterXmlUtils.SaveDocument(doc));
    }

    internal static void SetSeriesTitleText(UpdaterPackage package, IReadOnlyDictionary<string, string> sheets,
        string chartName, int seriesIndex, string text)
    {
        LocatedChart located = FindChart(package, sheets, chartName);
        var doc = UpdaterXmlUtils.LoadDocument(package.GetPart(located.ChartPart));
        XmlElement? plotArea = UpdaterXmlUtils.Descendants(doc, "plotArea").FirstOrDefault();
        List<XmlElement> series = plotArea is null
            ? []
            : UpdaterXmlUtils.Descendants(plotArea, "ser").ToList();
        if (seriesIndex < 0 || seriesIndex >= series.Count)
            throw new ArgumentOutOfRangeException(nameof(seriesIndex), $"chart '{chartName}' has {series.Count} series.");
        XmlElement ser = series[seriesIndex];
        XmlElement? tx = ser.ChildNodes.Cast<XmlNode>().OfType<XmlElement>()
            .FirstOrDefault(e => e.LocalName == "tx");
        if (tx is null)
        {
            tx = doc.CreateElement("tx", ser.NamespaceURI);
            XmlElement v = doc.CreateElement("v", ser.NamespaceURI);
            v.InnerText = text;
            tx.AppendChild(v);
            XmlElement? order = ser.ChildNodes.Cast<XmlNode>().OfType<XmlElement>()
                .FirstOrDefault(e => e.LocalName == "order");
            if (order is not null)
                ser.InsertAfter(tx, order);
            else
                ser.PrependChild(tx);
        }
        else
        {
            XmlElement? v = UpdaterXmlUtils.Descendants(tx, "v").FirstOrDefault();
            if (v is not null)
            {
                v.InnerText = text;
            }
            else
            {
                // Formula title: replace the whole tx with a literal title.
                tx.InnerXml = string.Empty;
                XmlElement created = doc.CreateElement("v", tx.NamespaceURI);
                created.InnerText = text;
                tx.AppendChild(created);
            }
        }
        package.SetPart(located.ChartPart, UpdaterXmlUtils.SaveDocument(doc));
    }

    internal static void RemoveChartFrame(UpdaterPackage package, LocatedChart located, string chartName)
    {
        var doc = UpdaterXmlUtils.LoadDocument(package.GetPart(located.DrawingPart));
        foreach (XmlElement anchor in UpdaterXmlUtils.Descendants(doc, "oneCellAnchor")
            .Concat(UpdaterXmlUtils.Descendants(doc, "twoCellAnchor")).ToList())
        {
            XmlElement? cNvPr = UpdaterXmlUtils.Descendants(anchor, "cNvPr").FirstOrDefault();
            if (cNvPr is not null && string.Equals(UpdaterXmlUtils.GetAttribute(cNvPr, "name"), chartName, StringComparison.Ordinal))
                anchor.ParentNode?.RemoveChild(anchor);
        }
        package.SetPart(located.DrawingPart, UpdaterXmlUtils.SaveDocument(doc));
    }
}
