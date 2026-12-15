using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

namespace SpreadSheetTasks
{
    /// <summary>
    /// A PNG, JPEG, GIF or BMP picture anchored to a cell, mirroring xlspy's
    /// <c>Image</c>. The image bytes are embedded unchanged; pixel dimensions are
    /// read from the image header (no external imaging library is needed).
    /// </summary>
    /// <remarks>
    /// <see cref="Anchor"/> is the top-left cell (<c>"A1"</c>). <see cref="Width"/>
    /// and <see cref="Height"/> are the requested pixel sizes; when only one is
    /// given the other keeps the image's aspect ratio, and when neither is given
    /// the image's own size is used. <see cref="Description"/> is the alternative
    /// text written to the drawing part.
    /// </remarks>
    public sealed class Image
    {
        private const int MaxPixels = 16384;
        private static readonly byte[] PngSignature = { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A };
        private static readonly HashSet<byte> JpegStartOfFrame = new()
        {
            0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF,
        };

        internal byte[] DataBytes { get; }

        /// <summary>Image bytes (PNG, JPEG, GIF or BMP). A fresh copy is returned on each read.</summary>
        public byte[] Data => (byte[])DataBytes.Clone();

        /// <summary>File extension of the identified image format: <c>png</c>, <c>jpeg</c>, <c>gif</c> or <c>bmp</c>.</summary>
        public string Extension { get; }

        /// <summary>Single-cell anchor in A1 notation.</summary>
        public string Anchor { get; }

        /// <summary>Requested width in pixels, or <c>null</c> when not specified.</summary>
        public int? Width { get; }

        /// <summary>Requested height in pixels, or <c>null</c> when not specified.</summary>
        public int? Height { get; }

        /// <summary>Pixel width actually written to the drawing (natural size or proportional to a requested side).</summary>
        public int PixelWidth { get; }

        /// <summary>Pixel height actually written to the drawing.</summary>
        public int PixelHeight { get; }

        /// <summary>Alternative text (drawing <c>descr</c> attribute), or <c>null</c>.</summary>
        public string? Description { get; }

        /// <summary>Lowercase SHA-256 hex digest of the image bytes; identical pictures share one media part.</summary>
        public string Digest { get; }

        public Image(string path, string anchor = "A1", int? width = null, int? height = null,
            string? description = null)
            : this(ReadFile(path), anchor, width, height, description, label: FormatLabel(path))
        {
        }

        public Image(byte[] data, string anchor = "A1", int? width = null, int? height = null,
            string? description = null)
            : this(CloneData(data, nameof(data)), anchor, width, height, description, label: "image data")
        {
        }

        public Image(ReadOnlyMemory<byte> data, string anchor = "A1", int? width = null, int? height = null,
            string? description = null)
            : this(data.ToArray(), anchor, width, height, description, label: "image data")
        {
        }

        public Image(Stream stream, string anchor = "A1", int? width = null, int? height = null,
            string? description = null)
            : this(ReadStream(stream), anchor, width, height, description, label: "image data")
        {
        }

        private Image(byte[] data, string anchor, int? width, int? height, string? description, string label)
        {
            if (anchor is null)
            {
                throw new ArgumentException("image anchor must be an A1 cell such as 'A1'.", nameof(anchor));
            }
            var bounds = A1Reference.ParseRangeBounds(anchor);
            if (bounds.FirstRow != bounds.LastRow || bounds.FirstColumn != bounds.LastColumn)
            {
                throw new ArgumentException($"image anchor must be a single cell, got '{anchor}'.", nameof(anchor));
            }

            (string extension, int naturalWidth, int naturalHeight) = Identify(data, label);
            ValidatePixelSize(width, nameof(width));
            ValidatePixelSize(height, nameof(height));
            int pixelWidth;
            int pixelHeight;
            if (width is null && height is null)
            {
                pixelWidth = naturalWidth;
                pixelHeight = naturalHeight;
            }
            else if (width is null)
            {
                pixelWidth = Math.Max(1, (int)Math.Round(naturalWidth * (double)height!.Value / naturalHeight));
                pixelHeight = height.Value;
            }
            else if (height is null)
            {
                pixelWidth = width.Value;
                pixelHeight = Math.Max(1, (int)Math.Round(naturalHeight * (double)width.Value / naturalWidth));
            }
            else
            {
                pixelWidth = width.Value;
                pixelHeight = height.Value;
            }

            if (description is not null)
            {
                XmlTextRules.CheckXmlText(description, "image description", nameof(description));
            }

            DataBytes = data;
            Extension = extension;
            Anchor = anchor;
            Width = width;
            Height = height;
            PixelWidth = pixelWidth;
            PixelHeight = pixelHeight;
            Description = description;
            Digest = Convert.ToHexString(SHA256.HashData(data)).ToLowerInvariant();
        }

        private static byte[] CloneData(byte[] data, string parameterName)
        {
            if (data is null)
            {
                throw new ArgumentNullException(parameterName);
            }
            return (byte[])data.Clone();
        }

        private static byte[] ReadFile(string path)
        {
            if (path is null)
            {
                throw new ArgumentNullException(nameof(path));
            }
            return File.ReadAllBytes(path);
        }

        private static byte[] ReadStream(Stream stream)
        {
            if (stream is null)
            {
                throw new ArgumentNullException(nameof(stream));
            }
            if (!stream.CanRead)
            {
                throw new ArgumentException("an image stream must be readable.", nameof(stream));
            }
            using var memory = new MemoryStream();
            stream.CopyTo(memory);
            return memory.ToArray();
        }

        private static string FormatLabel(string? path) => path is null ? "image data" : $"'{path}'";

        private static void ValidatePixelSize(int? value, string parameterName)
        {
            if (value is null)
            {
                return;
            }
            if (value < 1 || value > MaxPixels)
            {
                throw new ArgumentException($"image {parameterName} must be between 1 and {MaxPixels} pixels.", parameterName);
            }
        }

        private static (string Extension, int Width, int Height) Identify(byte[] data, string label)
        {
            string extension;
            long width;
            long height;
            if (data.Length >= PngSignature.Length && data.AsSpan(0, PngSignature.Length).SequenceEqual(PngSignature))
            {
                if (data.Length < 24 || data[12] != (byte)'I' || data[13] != (byte)'H' || data[14] != (byte)'D' || data[15] != (byte)'R')
                {
                    throw new ArgumentException("PNG file has no IHDR header");
                }
                width = BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(16, 4));
                height = BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(20, 4));
                extension = "png";
            }
            else if (data.Length >= 2 && data[0] == 0xFF && data[1] == 0xD8)
            {
                (width, height) = JpegSize(data);
                extension = "jpeg";
            }
            else if (data.Length >= 6
                && ((data[0] == (byte)'G' && data[1] == (byte)'I' && data[2] == (byte)'F' && data[3] == (byte)'8'
                        && (data[4] == (byte)'7' || data[4] == (byte)'9') && data[5] == (byte)'a')))
            {
                if (data.Length < 10)
                {
                    throw new ArgumentException($"{label} has a truncated image header");
                }
                width = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(6, 2));
                height = BinaryPrimitives.ReadUInt16LittleEndian(data.AsSpan(8, 2));
                extension = "gif";
            }
            else if (data.Length >= 2 && data[0] == (byte)'B' && data[1] == (byte)'M')
            {
                if (data.Length < 26)
                {
                    throw new ArgumentException($"{label} has a truncated image header");
                }
                width = BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(18, 4));
                height = Math.Abs((long)BinaryPrimitives.ReadInt32LittleEndian(data.AsSpan(22, 4)));
                extension = "bmp";
            }
            else
            {
                throw new ArgumentException(
                    $"{label} is not a PNG, JPEG, GIF or BMP image; other image formats are not supported");
            }

            if (width < 1 || height < 1)
            {
                throw new ArgumentException($"{label} reports an empty image size");
            }
            if (width > int.MaxValue || height > int.MaxValue)
            {
                throw new ArgumentException($"{label} reports an invalid image size");
            }
            return (extension, (int)width, (int)height);
        }

        private static (int Width, int Height) JpegSize(byte[] data)
        {
            int index = 2;
            while (index + 9 <= data.Length)
            {
                if (data[index] != 0xFF)
                {
                    break;
                }
                byte marker = data[index + 1];
                if (marker == 0xFF)
                {
                    index++;
                    continue;
                }
                if (JpegStartOfFrame.Contains(marker))
                {
                    int height = (data[index + 5] << 8) | data[index + 6];
                    int width = (data[index + 7] << 8) | data[index + 8];
                    return (width, height);
                }
                int segmentLength = (data[index + 2] << 8) | data[index + 3];
                if (segmentLength < 2)
                {
                    break;
                }
                index += 2 + segmentLength;
            }
            throw new ArgumentException("JPEG file has no frame header with its dimensions");
        }
    }

    /// <summary>Workbook media parts shared by the writers; identical pictures are stored once.</summary>
    internal sealed class MediaParts
    {
        private readonly Dictionary<string, string> _names = new(StringComparer.Ordinal);
        private readonly List<(string Name, byte[] Data)> _parts = new();

        internal IReadOnlyList<(string Name, byte[] Data)> Parts => _parts;

        internal string Name(Image image)
        {
            if (_names.TryGetValue(image.Digest, out string? existing))
            {
                return existing;
            }
            string name = string.Create(CultureInfo.InvariantCulture,
                $"image{_names.Count + 1}.{image.Extension}");
            _names[image.Digest] = name;
            _parts.Add((name, image.DataBytes));
            return name;
        }

        internal string ContentTypeDefaults()
        {
            var extensions = new SortedSet<string>(StringComparer.Ordinal);
            foreach (var (name, _) in _parts)
            {
                int dot = name.LastIndexOf('.');
                if (dot >= 0)
                {
                    extensions.Add(name[(dot + 1)..]);
                }
            }
            var builder = new StringBuilder();
            foreach (string extension in extensions)
            {
                builder.Append("<Default Extension=\"").Append(extension)
                    .Append("\" ContentType=\"image/").Append(extension).Append("\"/>");
            }
            return builder.ToString();
        }
    }

    /// <summary>Shared DrawingML XML builders used by the XLSX and XLSB writers.</summary>
    internal static class DrawingParts
    {
        internal const long EmuPerPixel = 9525;

        internal static string BuildDrawingXml(
            IReadOnlyList<Chart> charts, IReadOnlyList<int> chartIds, IReadOnlyList<Image> images,
            IReadOnlyList<Shape>? shapes = null, IReadOnlyList<Slicer>? slicers = null,
            IReadOnlyList<PivotSlicer>? pivotSlicers = null, IReadOnlyList<Timeline>? timelines = null)
        {
            var builder = new StringBuilder();
            builder.Append("<wsDr ")
                .Append("xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" ")
                .Append("xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" ")
                .Append("xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" ")
                .Append("xmlns=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\">");
            for (int i = 0; i < charts.Count; i++)
            {
                int position = i + 1;
                builder.Append(ChartParts.BuildChartFrameXml(charts[i], position));
            }
            int offset = charts.Count;
            for (int i = 0; i < images.Count; i++)
            {
                int position = offset + i + 1;
                builder.Append(BuildPictureFrameXml(images[i], position));
            }
            offset += images.Count;
            if (shapes is not null)
            {
                for (int i = 0; i < shapes.Count; i++)
                    builder.Append(ShapeParts.BuildFrameXml(shapes[i], offset + i + 1));
                offset += shapes.Count;
            }
            if (slicers is not null)
            {
                for (int i = 0; i < slicers.Count; i++)
                    builder.Append(SlicerParts.BuildFrameXml(slicers[i], offset + i + 1));
                offset += slicers.Count;
            }
            if (pivotSlicers is not null)
            {
                for (int i = 0; i < pivotSlicers.Count; i++)
                    builder.Append(SlicerParts.BuildPivotSlicerFrameXml(pivotSlicers[i], offset + i + 1));
                offset += pivotSlicers.Count;
            }
            if (timelines is not null)
            {
                for (int i = 0; i < timelines.Count; i++)
                    builder.Append(SlicerParts.BuildTimelineFrameXml(timelines[i], offset + i + 1));
            }
            builder.Append("</wsDr>");
            return builder.ToString();
        }

        private static string BuildPictureFrameXml(Image image, int position)
        {
            var bounds = A1Reference.ParseRangeBounds(image.Anchor);
            long cx = image.PixelWidth * EmuPerPixel;
            long cy = image.PixelHeight * EmuPerPixel;
            string description = image.Description is not null
                ? $" descr=\"{EscapeAttribute(image.Description)}\""
                : string.Empty;
            var builder = new StringBuilder();
            builder.Append("<oneCellAnchor><from><col>")
                .Append(bounds.FirstColumn.ToString(CultureInfo.InvariantCulture))
                .Append("</col><colOff>0</colOff><row>")
                .Append(bounds.FirstRow.ToString(CultureInfo.InvariantCulture))
                .Append("</row><rowOff>0</rowOff></from><ext cx=\"")
                .Append(cx.ToString(CultureInfo.InvariantCulture))
                .Append("\" cy=\"")
                .Append(cy.ToString(CultureInfo.InvariantCulture))
                .Append("\"/><pic><nvPicPr><cNvPr id=\"")
                .Append(position.ToString(CultureInfo.InvariantCulture))
                .Append("\" name=\"Picture ")
                .Append(position.ToString(CultureInfo.InvariantCulture))
                .Append('"')
                .Append(description)
                .Append("/><cNvPicPr><a:picLocks noChangeAspect=\"1\"/></cNvPicPr></nvPicPr>")
                .Append("<blipFill><a:blip r:embed=\"rId")
                .Append(position.ToString(CultureInfo.InvariantCulture))
                .Append("\"/><a:stretch><a:fillRect/></a:stretch></blipFill>")
                .Append("<spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"")
                .Append(cx.ToString(CultureInfo.InvariantCulture))
                .Append("\" cy=\"")
                .Append(cy.ToString(CultureInfo.InvariantCulture))
                .Append("\"/></a:xfrm><a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></spPr>")
                .Append("</pic><clientData/></oneCellAnchor>");
            return builder.ToString();
        }

        internal static string BuildDrawingRelsXml(IReadOnlyList<int> chartIds, IReadOnlyList<string> imageNames)
        {
            var builder = new StringBuilder();
            builder.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n")
                .Append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">\n");
            for (int i = 0; i < chartIds.Count; i++)
            {
                int position = i + 1;
                builder.Append("<Relationship Id=\"rId")
                    .Append(position.ToString(CultureInfo.InvariantCulture))
                    .Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart\" Target=\"../charts/chart")
                    .Append(chartIds[i].ToString(CultureInfo.InvariantCulture))
                    .Append(".xml\"/>");
            }
            int offset = chartIds.Count;
            for (int i = 0; i < imageNames.Count; i++)
            {
                int position = offset + i + 1;
                builder.Append("<Relationship Id=\"rId")
                    .Append(position.ToString(CultureInfo.InvariantCulture))
                    .Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/")
                    .Append(imageNames[i]).Append("\"/>");
            }
            builder.Append("\n</Relationships>");
            return builder.ToString();
        }

        internal static string EscapeAttribute(string value) => value
            .Replace("&", "&amp;")
            .Replace("<", "&lt;")
            .Replace(">", "&gt;")
            .Replace("\"", "&quot;")
            .Replace("\n", "&#10;");
    }

    internal static class XmlTextRules
    {
        /// <summary>Rejects text XML 1.0 cannot hold (control characters, U+FFFE/U+FFFF, unpaired surrogates).</summary>
        internal static void CheckXmlText(string value, string what, string? paramName = null)
        {
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                if (char.IsHighSurrogate(c))
                {
                    if (i + 1 < value.Length && char.IsLowSurrogate(value[i + 1]))
                    {
                        i++;
                        continue;
                    }
                    throw new ArgumentException($"{what} contains a control character, which XML cannot hold", paramName);
                }
                if (char.IsLowSurrogate(c)
                    || (c < 0x20 && c is not ('\t' or '\n' or '\r'))
                    || c is '\uFFFE' or '\uFFFF')
                {
                    throw new ArgumentException($"{what} contains a control character, which XML cannot hold", paramName);
                }
            }
        }
    }
}
