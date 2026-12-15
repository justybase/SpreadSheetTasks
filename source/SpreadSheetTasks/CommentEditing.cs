using System.Text;
using System.Xml.Linq;

namespace SpreadSheetTasks;

/// <summary>A comments/VML part referenced by a worksheet, with its relationship id.</summary>
internal sealed record CommentPartInfo(string Part, string RelationshipId);

/// <summary>The relationship layout needed to edit a sheet's classic notes.</summary>
internal sealed class CommentPartsLayout
{
    internal required string RelationshipsPath { get; init; }
    internal required XDocument Relationships { get; init; }
    internal Dictionary<string, CommentPartInfo> Parts { get; } = [];
}

/// <summary>
/// Shared helpers for editing classic-note parts (comments + VML) on both
/// wire formats: locating the parts through the sheet relationships, keeping
/// part names/relationship ids unique, and dropping parts cleanly.
/// </summary>
internal static class CommentPartEditing
{
    internal const string RelationshipsNamespaceUri = "http://schemas.openxmlformats.org/package/2006/relationships";
    internal const string OfficeRelationshipsNamespaceUri = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    internal const string ContentTypesNamespaceUri = "http://schemas.openxmlformats.org/package/2006/content-types";
    internal const string CommentsContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
    internal const string XlsbCommentsContentType = "application/vnd.ms-excel.comments";
    internal const string VmlContentType = "application/vnd.openxmlformats-officedocument.vmlDrawing";

    internal static string RelationshipsPathFor(string part)
    {
        string directory = UpdaterXmlUtils.GetDirectoryName(part);
        string name = part[(directory.Length == 0 ? 0 : directory.Length + 1)..];
        return directory.Length == 0 ? $"_rels/{name}.rels" : $"{directory}/_rels/{name}.rels";
    }

    internal static XDocument LoadRelationships(byte[]? bytes)
    {
        if (bytes is null)
        {
            return new XDocument(new XElement(
                XName.Get("Relationships", RelationshipsNamespaceUri)));
        }
        using var stream = new MemoryStream(bytes, writable: false);
        return XDocument.Load(stream);
    }

    internal static XDocument LoadContentTypes(byte[] bytes)
    {
        using var stream = new MemoryStream(bytes, writable: false);
        return XDocument.Load(stream);
    }

    /// <summary>
    /// Finds the sheet's comments and note-VML parts. With
    /// <paramref name="legacyRelationshipId"/> given (the sheet's
    /// legacy-drawing reference), only the matching vmlDrawing relationship
    /// is selected; without <paramref name="anyVml"/>, no VML part is
    /// selected unless it matches; with it, a sole vmlDrawing relationship is.
    /// </summary>
    internal static CommentPartsLayout FindCommentParts(
        Func<string, byte[]?> getPart,
        string sheetPath,
        string? legacyRelationshipId,
        bool anyVml)
    {
        string relationshipsPath = RelationshipsPathFor(sheetPath);
        XDocument relationships = LoadRelationships(getPart(relationshipsPath));
        var layout = new CommentPartsLayout
        {
            RelationshipsPath = relationshipsPath,
            Relationships = relationships,
        };
        XElement root = relationships.Root!;
        XNamespace ns = root.Name.Namespace;
        var drawings = new List<XElement>();
        foreach (XElement relationship in root.Elements(ns + "Relationship"))
        {
            string type = relationship.Attribute("Type")?.Value ?? string.Empty;
            string kind = type[(type.LastIndexOf('/') + 1)..];
            if (kind == "vmlDrawing")
            {
                drawings.Add(relationship);
                if (anyVml || !string.Equals(relationship.Attribute("Id")?.Value, legacyRelationshipId, StringComparison.Ordinal))
                    continue;
            }
            else if (kind != "comments")
            {
                continue;
            }
            if (layout.Parts.ContainsKey(kind)
                || string.Equals(relationship.Attribute("TargetMode")?.Value, "External", StringComparison.Ordinal))
            {
                throw new InvalidDataException("unsupported comments/VML relationships");
            }
            string target = relationship.Attribute("Target")?.Value
                ?? throw new InvalidDataException("A comments/VML relationship has no target.");
            string id = relationship.Attribute("Id")?.Value
                ?? throw new InvalidDataException("A comments/VML relationship has no id.");
            layout.Parts[kind] = new CommentPartInfo(ResolveSheetTarget(sheetPath, target), id);
        }
        if (anyVml && drawings.Count == 1
            && !string.Equals(drawings[0].Attribute("TargetMode")?.Value, "External", StringComparison.Ordinal))
        {
            XElement drawing = drawings[0];
            layout.Parts["vmlDrawing"] = new CommentPartInfo(
                ResolveSheetTarget(sheetPath,
                    drawing.Attribute("Target")?.Value
                    ?? throw new InvalidDataException("A vmlDrawing relationship has no target.")),
                drawing.Attribute("Id")?.Value
                ?? throw new InvalidDataException("A vmlDrawing relationship has no id."));
        }
        return layout;
    }

    internal static string ResolveSheetTarget(string sheetPath, string target)
    {
        string directory = UpdaterXmlUtils.GetDirectoryName(sheetPath);
        return UpdaterXmlUtils.ResolvePartPath(directory, target);
    }

    /// <summary>All comments/VML parts a worksheet refers to (for the shared-parts guard).</summary>
    internal static HashSet<string> CommentPartTargets(Func<string, byte[]?> getPart, string sheetPath)
    {
        var result = new HashSet<string>(StringComparer.Ordinal);
        XDocument relationships = LoadRelationships(getPart(RelationshipsPathFor(sheetPath)));
        XElement root = relationships.Root!;
        XNamespace ns = root.Name.Namespace;
        foreach (XElement relationship in root.Elements(ns + "Relationship"))
        {
            string type = relationship.Attribute("Type")?.Value ?? string.Empty;
            string kind = type[(type.LastIndexOf('/') + 1)..];
            if (kind is not ("comments" or "vmlDrawing"))
                continue;
            if (string.Equals(relationship.Attribute("TargetMode")?.Value, "External", StringComparison.Ordinal))
                continue;
            string? target = relationship.Attribute("Target")?.Value;
            if (target is not null)
                result.Add(ResolveSheetTarget(sheetPath, target));
        }
        return result;
    }

    internal static void EnsureCommentPartsNotShared(
        Func<string, byte[]?> getPart,
        IEnumerable<string> sheetPaths,
        string currentSheetPath,
        CommentPartsLayout layout,
        string message)
    {
        var own = new HashSet<string>(layout.Parts.Values.Select(part => part.Part), StringComparer.Ordinal);
        if (own.Count == 0)
            return;
        foreach (string otherPath in sheetPaths)
        {
            if (string.Equals(otherPath, currentSheetPath, StringComparison.Ordinal))
                continue;
            HashSet<string> other = CommentPartTargets(getPart, otherPath);
            if (own.Overlaps(other))
                throw new InvalidDataException(message);
        }
    }

    /// <summary>Cell references occupied by threaded conversations on the sheet.</summary>
    internal static HashSet<string> ThreadedOccupiedReferences(
        Func<string, byte[]?> getPart, string sheetPath, XDocument relationships)
    {
        var result = new HashSet<string>(StringComparer.Ordinal);
        XElement root = relationships.Root!;
        XNamespace ns = root.Name.Namespace;
        foreach (XElement relationship in root.Elements(ns + "Relationship"))
        {
            string type = relationship.Attribute("Type")?.Value ?? string.Empty;
            string kind = type[(type.LastIndexOf('/') + 1)..];
            if (kind is not ("threadedComment" or "threadedComments"))
                continue;
            string target = relationship.Attribute("Target")?.Value
                ?? throw new InvalidDataException("A threaded comment relationship has no target.");
            byte[] bytes = getPart(ResolveSheetTarget(sheetPath, target))
                ?? throw new InvalidDataException("A threaded comments part is missing.");
            using var stream = new MemoryStream(bytes, writable: false);
            XDocument threaded = XDocument.Load(stream);
            foreach (XElement node in threaded.Root!.Elements())
            {
                string? reference = node.Attribute("ref")?.Value;
                if (reference is not null)
                    result.Add(CommentParts.NormalizeReference(reference));
            }
        }
        return result;
    }

    internal static bool HasContentTypeOverride(XDocument types, string part)
    {
        XElement root = types.Root!;
        XNamespace ns = root.Name.Namespace;
        return root.Elements(ns + "Override")
            .Any(element => string.Equals(element.Attribute("PartName")?.Value, "/" + part, StringComparison.Ordinal));
    }

    internal static bool HasDefaultForExtension(XDocument types, string extension)
    {
        XElement root = types.Root!;
        XNamespace ns = root.Name.Namespace;
        return root.Elements(ns + "Default")
            .Any(element => string.Equals(element.Attribute("Extension")?.Value, extension, StringComparison.Ordinal));
    }

    /// <summary>Adds a content-type override for <paramref name="part"/> when missing.</summary>
    internal static bool AddContentTypeOverride(XDocument types, string part, string contentType)
    {
        if (HasContentTypeOverride(types, part))
            return false;
        XElement root = types.Root!;
        root.Add(new XElement(root.Name.Namespace + "Override",
            new XAttribute("PartName", "/" + part),
            new XAttribute("ContentType", contentType)));
        return true;
    }

    internal static bool RemoveContentTypeOverride(XDocument types, string part)
    {
        XElement root = types.Root!;
        XNamespace ns = root.Name.Namespace;
        bool changed = false;
        foreach (XElement element in root.Elements(ns + "Override").ToList())
        {
            if (string.Equals(element.Attribute("PartName")?.Value, "/" + part, StringComparison.Ordinal))
            {
                element.Remove();
                changed = true;
            }
        }
        return changed;
    }

    internal static string RelativeTarget(string sheetPath, string part)
    {
        string directory = UpdaterXmlUtils.GetDirectoryName(sheetPath);
        string[] directorySegments = directory.Length == 0
            ? []
            : directory.Split('/');
        string[] partSegments = part.Split('/');
        int common = 0;
        while (common < directorySegments.Length && common < partSegments.Length
            && string.Equals(directorySegments[common], partSegments[common], StringComparison.Ordinal))
        {
            common++;
        }
        var segments = new List<string>();
        for (int i = common; i < directorySegments.Length; i++)
            segments.Add("..");
        segments.AddRange(partSegments[common..]);
        return string.Join("/", segments);
    }
}

/// <summary>
/// Creates or drops a sheet's comments/VML parts during a note edit,
/// allocating free part names and relationship ids and updating the
/// relationships/content-types documents in memory only.
/// </summary>
internal sealed class NotePartsEdit
{
    private readonly string _sheetPath;
    private readonly CommentPartsLayout _layout;
    private readonly HashSet<string> _occupied;
    private readonly HashSet<string> _usedIds;

    internal NotePartsEdit(string sheetPath, CommentPartsLayout layout, IEnumerable<string> packagePartNames)
    {
        _sheetPath = sheetPath;
        _layout = layout;
        _occupied = new HashSet<string>(packagePartNames, StringComparer.Ordinal);
        _usedIds = new HashSet<string>(StringComparer.Ordinal);
        XElement root = layout.Relationships.Root!;
        XNamespace ns = root.Name.Namespace;
        foreach (XElement relationship in root.Elements(ns + "Relationship"))
        {
            string? id = relationship.Attribute("Id")?.Value;
            if (id is not null)
                _usedIds.Add(id);
        }
    }

    internal Dictionary<string, CommentPartInfo> Parts => _layout.Parts;

    internal string Ensure(string kind, string directory, string stem, string extension)
    {
        if (_layout.Parts.TryGetValue(kind, out CommentPartInfo? existing))
            return existing.Part;
        int index = 1;
        string part;
        do
        {
            part = $"{directory}/{stem}{index}.{extension}";
            index++;
        }
        while (!_occupied.Add(part));
        index = 1;
        string rid;
        do
        {
            rid = $"rId{index}";
            index++;
        }
        while (!_usedIds.Add(rid));
        XElement root = _layout.Relationships.Root!;
        root.Add(new XElement(root.Name.Namespace + "Relationship",
            new XAttribute("Id", rid),
            new XAttribute("Type", CommentPartEditing.OfficeRelationshipsNamespaceUri + "/" + kind),
            new XAttribute("Target", CommentPartEditing.RelativeTarget(_sheetPath, part))));
        _layout.Parts[kind] = new CommentPartInfo(part, rid);
        return part;
    }

    internal bool Drop(
        string part,
        string kind,
        XDocument types,
        Dictionary<string, byte[]> updates,
        List<string> removed)
    {
        updates.Remove(part);
        if (!removed.Contains(part))
            removed.Add(part);
        bool typesChanged = false;
        if (_layout.Parts.TryGetValue(kind, out CommentPartInfo? info))
        {
            XElement root = _layout.Relationships.Root!;
            XNamespace ns = root.Name.Namespace;
            XElement? relationship = root.Elements(ns + "Relationship")
                .FirstOrDefault(element => string.Equals(
                    element.Attribute("Id")?.Value, info.RelationshipId, StringComparison.Ordinal));
            relationship?.Remove();
            _layout.Parts.Remove(kind);
        }
        XElement typesRoot = types.Root!;
        XNamespace typesNs = typesRoot.Name.Namespace;
        foreach (XElement element in typesRoot.Elements(typesNs + "Override").ToList())
        {
            if (string.Equals(element.Attribute("PartName")?.Value, "/" + part, StringComparison.Ordinal))
            {
                element.Remove();
                typesChanged = true;
            }
        }
        return typesChanged;
    }
}
