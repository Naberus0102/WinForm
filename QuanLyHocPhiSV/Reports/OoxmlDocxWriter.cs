using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;

namespace QuanLyHocPhiSV.Reports
{
    public class DocxRun
    {
        public string Text { get; set; }
        public double FontSizePt { get; set; }
        public bool Bold { get; set; }
        public bool Italic { get; set; }
        public bool Underline { get; set; }
        public string ColorHex { get; set; }

        public DocxRun(string text, double fontSizePt = 11.0, bool bold = false, bool italic = false, string colorHex = "000000", bool underline = false)
        {
            Text = text ?? "";
            FontSizePt = fontSizePt;
            Bold = bold;
            Italic = italic;
            ColorHex = colorHex;
            Underline = underline;
        }
    }

    public class DocxParagraph
    {
        public string Align { get; set; } // left, center, right, both
        public int SpaceBeforeTwips { get; set; }
        public int SpaceAfterTwips { get; set; }
        public string ShadingHex { get; set; }
        public bool BottomBorder { get; set; }
        public string BottomBorderColor { get; set; }
        public bool KeepWithNext { get; set; }
        public List<DocxRun> Runs { get; private set; }
        public DocxInlineImage Image { get; set; }

        public DocxParagraph(string align = "left", int spaceBeforeTwips = 0, int spaceAfterTwips = 60)
        {
            Align = align;
            SpaceBeforeTwips = spaceBeforeTwips;
            SpaceAfterTwips = spaceAfterTwips;
            Runs = new List<DocxRun>();
        }

        public DocxParagraph AddRun(string text, double fontSizePt = 11.0, bool bold = false, bool italic = false, string colorHex = "000000", bool underline = false)
        {
            Runs.Add(new DocxRun(text, fontSizePt, bold, italic, colorHex, underline));
            return this;
        }
    }

    public class DocxInlineImage
    {
        public string RelId { get; set; }
        public long WidthEmu { get; set; }
        public long HeightEmu { get; set; }
        public int DocPrId { get; set; }
        public string Name { get; set; }
    }

    public class DocxCell
    {
        public int WidthTwips { get; set; }
        public int GridSpan { get; set; }
        public string ShadingHex { get; set; }
        public string VerticalAlign { get; set; } // top, center, bottom
        public bool HasCustomBorder { get; set; }
        public string CustomBorderColor { get; set; }
        public int CustomBorderSize { get; set; } // 1/8 pt
        public List<DocxParagraph> Paragraphs { get; private set; }

        public DocxCell(int widthTwips, string shadingHex = null, string vAlign = "center", int gridSpan = 1)
        {
            WidthTwips = widthTwips;
            ShadingHex = shadingHex;
            VerticalAlign = vAlign;
            GridSpan = gridSpan < 1 ? 1 : gridSpan;
            Paragraphs = new List<DocxParagraph>();
        }

        public DocxParagraph AddParagraph(string align = "left", int spaceBefore = 20, int spaceAfter = 20)
        {
            DocxParagraph p = new DocxParagraph(align, spaceBefore, spaceAfter);
            Paragraphs.Add(p);
            return p;
        }
    }

    public class DocxRow
    {
        public bool IsHeader { get; set; }
        public bool CantSplit { get; set; }
        public List<DocxCell> Cells { get; private set; }

        public DocxRow(bool isHeader = false)
        {
            IsHeader = isHeader;
            CantSplit = true;
            Cells = new List<DocxCell>();
        }
    }

    public class DocxTable
    {
        public int TotalWidthTwips { get; set; }
        public int[] GridColWidths { get; set; }
        public bool ShowBorders { get; set; }
        public string BorderColorHex { get; set; }
        public int BorderSize { get; set; } // 1/8 pt, e.g., 4 = 0.5pt
        public int CellPaddingTopBottom { get; set; }
        public int CellPaddingLeftRight { get; set; }
        public List<DocxRow> Rows { get; private set; }

        public DocxTable(int[] gridColWidths, bool showBorders = true, string borderColorHex = "9BA8BA", int borderSize = 4)
        {
            GridColWidths = gridColWidths;
            int sum = 0;
            for (int i = 0; i < gridColWidths.Length; i++)
            {
                sum += gridColWidths[i];
            }
            TotalWidthTwips = sum;
            ShowBorders = showBorders;
            BorderColorHex = borderColorHex;
            BorderSize = borderSize;
            CellPaddingTopBottom = 60;
            CellPaddingLeftRight = 90;
            Rows = new List<DocxRow>();
        }
    }

    /// <summary>
    /// Ghi trực tiếp tệp Microsoft Word định dạng chuẩn OOXML (.docx) thuần .NET (không cần NuGet hay COM Word).
    /// Hỗ trợ đầy đủ tiếng Việt UTF-8, khổ A4 dọc/ngang, bảng có khung/màu nền, gộp cột và nhúng ảnh biểu đồ PNG.
    /// </summary>
    public class OoxmlDocxBuilder
    {
        private const string WNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private const string RNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string WpNs = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        private const string ANs = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private const string PicNs = "http://schemas.openxmlformats.org/drawingml/2006/picture";
        private const string PkgRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string ContentTypesNs = "http://schemas.openxmlformats.org/package/2006/content-types";

        private class EmbeddedImageItem
        {
            public string RelId { get; set; }
            public string MediaPath { get; set; }
            public byte[] PngBytes { get; set; }
        }

        private class WatermarkImageItem
        {
            public byte[] PngBytes { get; set; }
            public long WidthEmu { get; set; }
            public long HeightEmu { get; set; }
            public int DocPrId { get; set; }
        }

        private readonly bool _landscape;
        private readonly int _marginTwips;
        private readonly List<object> _blocks = new List<object>(); // DocxParagraph or DocxTable
        private readonly List<EmbeddedImageItem> _images = new List<EmbeddedImageItem>();
        private WatermarkImageItem _watermark;
        private int _nextDocPrId = 1;

        public int ContentWidthTwips
        {
            get
            {
                int pageW = _landscape ? 16838 : 11906;
                return pageW - _marginTwips * 2;
            }
        }

        public OoxmlDocxBuilder(bool landscape, int marginTwips = 720)
        {
            _landscape = landscape;
            _marginTwips = marginTwips;
        }

        public DocxParagraph AddParagraph(string align = "left", int spaceBeforeTwips = 0, int spaceAfterTwips = 60)
        {
            DocxParagraph p = new DocxParagraph(align, spaceBeforeTwips, spaceAfterTwips);
            _blocks.Add(p);
            return p;
        }

        public void AddHorizontalRule(string colorHex = "2B3A4A")
        {
            DocxParagraph p = new DocxParagraph("left", 40, 100)
            {
                BottomBorder = true,
                BottomBorderColor = colorHex
            };
            _blocks.Add(p);
        }

        public DocxTable AddTable(int[] gridColWidths, bool showBorders = true, string borderColorHex = "9BA8BA", int borderSize = 4)
        {
            DocxTable tbl = new DocxTable(gridColWidths, showBorders, borderColorHex, borderSize);
            _blocks.Add(tbl);
            return tbl;
        }

        public DocxInlineImage RegisterPngImage(Image image, double maxWidthInches, double maxHeightInches, string name)
        {
            if (image == null || image.Width <= 0 || image.Height <= 0)
            {
                return null;
            }

            byte[] pngBytes;
            using (MemoryStream ms = new MemoryStream())
            {
                image.Save(ms, ImageFormat.Png);
                pngBytes = ms.ToArray();
            }

            int imageIndex = _images.Count + 1;
            string relId = "rId" + (imageIndex + 1).ToString(CultureInfo.InvariantCulture); // rId1 là styles.xml
            string mediaPath = string.Format(CultureInfo.InvariantCulture, "media/image{0}.png", imageIndex);

            _images.Add(new EmbeddedImageItem
            {
                RelId = relId,
                MediaPath = mediaPath,
                PngBytes = pngBytes
            });

            double aspect = (double)image.Width / image.Height;
            double targetW = maxWidthInches;
            double targetH = targetW / aspect;
            if (targetH > maxHeightInches)
            {
                targetH = maxHeightInches;
                targetW = targetH * aspect;
            }

            const double emuPerInch = 914400.0;
            return new DocxInlineImage
            {
                RelId = relId,
                WidthEmu = (long)Math.Round(targetW * emuPerInch),
                HeightEmu = (long)Math.Round(targetH * emuPerInch),
                DocPrId = _nextDocPrId++,
                Name = string.IsNullOrWhiteSpace(name) ? ("Image" + imageIndex) : name
            };
        }

        /// <summary>
        /// Gắn ảnh nền mờ (watermark) căn giữa trang nằm phía sau văn bản thông qua Header OOXML.
        /// </summary>
        public void SetBackgroundWatermark(Image watermarkImage, double maxWidthInches, double maxHeightInches)
        {
            if (watermarkImage == null || watermarkImage.Width <= 0 || watermarkImage.Height <= 0)
            {
                _watermark = null;
                return;
            }

            byte[] pngBytes;
            using (MemoryStream ms = new MemoryStream())
            {
                watermarkImage.Save(ms, ImageFormat.Png);
                pngBytes = ms.ToArray();
            }

            double aspect = (double)watermarkImage.Width / watermarkImage.Height;
            double targetW = maxWidthInches;
            double targetH = targetW / aspect;
            if (targetH > maxHeightInches)
            {
                targetH = maxHeightInches;
                targetW = targetH * aspect;
            }

            const double emuPerInch = 914400.0;
            _watermark = new WatermarkImageItem
            {
                PngBytes = pngBytes,
                WidthEmu = (long)Math.Round(targetW * emuPerInch),
                HeightEmu = (long)Math.Round(targetH * emuPerInch),
                DocPrId = _nextDocPrId++
            };
        }

        public void Save(string filePath)
        {
            if (string.IsNullOrWhiteSpace(filePath))
            {
                throw new ArgumentNullException("filePath");
            }

            string dir = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            using (FileStream fs = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.None))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create, false))
            {
                WriteXmlEntry(zip, "[Content_Types].xml", WriteContentTypes);
                WriteXmlEntry(zip, "_rels/.rels", WriteRootRels);
                WriteXmlEntry(zip, "word/_rels/document.xml.rels", WriteDocumentRels);
                WriteXmlEntry(zip, "word/styles.xml", WriteStylesXml);
                WriteXmlEntry(zip, "word/document.xml", WriteDocumentXml);

                if (_watermark != null)
                {
                    WriteXmlEntry(zip, "word/header1.xml", WriteWatermarkHeaderXml);
                    WriteXmlEntry(zip, "word/_rels/header1.xml.rels", WriteWatermarkHeaderRels);
                    ZipArchiveEntry wmEntry = zip.CreateEntry("word/media/watermark.png", CompressionLevel.NoCompression);
                    using (Stream s = wmEntry.Open())
                    {
                        s.Write(_watermark.PngBytes, 0, _watermark.PngBytes.Length);
                    }
                }

                foreach (EmbeddedImageItem img in _images)
                {
                    ZipArchiveEntry entry = zip.CreateEntry("word/" + img.MediaPath, CompressionLevel.NoCompression);
                    using (Stream s = entry.Open())
                    {
                        s.Write(img.PngBytes, 0, img.PngBytes.Length);
                    }
                }
            }
        }

        private static void WriteXmlEntry(ZipArchive zip, string entryPath, Action<XmlWriter> writerAction)
        {
            ZipArchiveEntry entry = zip.CreateEntry(entryPath, CompressionLevel.Optimal);
            XmlWriterSettings settings = new XmlWriterSettings
            {
                Encoding = new UTF8Encoding(false),
                Indent = false
            };

            using (Stream entryStream = entry.Open())
            using (XmlWriter w = XmlWriter.Create(entryStream, settings))
            {
                w.WriteStartDocument(true);
                writerAction(w);
                w.WriteEndDocument();
            }
        }

        private void WriteContentTypes(XmlWriter w)
        {
            w.WriteStartElement("Types", ContentTypesNs);

            WriteDefaultType(w, "rels", "application/vnd.openxmlformats-package.relationships+xml");
            WriteDefaultType(w, "xml", "application/xml");
            if (_images.Count > 0 || _watermark != null)
            {
                WriteDefaultType(w, "png", "image/png");
            }

            WriteOverrideType(w, "/word/document.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml");
            WriteOverrideType(w, "/word/styles.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml");
            if (_watermark != null)
            {
                WriteOverrideType(w, "/word/header1.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml");
            }

            w.WriteEndElement();
        }

        private static void WriteDefaultType(XmlWriter w, string ext, string contentType)
        {
            w.WriteStartElement("Default", ContentTypesNs);
            w.WriteAttributeString("Extension", ext);
            w.WriteAttributeString("ContentType", contentType);
            w.WriteEndElement();
        }

        private static void WriteOverrideType(XmlWriter w, string partName, string contentType)
        {
            w.WriteStartElement("Override", ContentTypesNs);
            w.WriteAttributeString("PartName", partName);
            w.WriteAttributeString("ContentType", contentType);
            w.WriteEndElement();
        }

        private static void WriteRootRels(XmlWriter w)
        {
            w.WriteStartElement("Relationships", PkgRelNs);
            w.WriteStartElement("Relationship", PkgRelNs);
            w.WriteAttributeString("Id", "rId1");
            w.WriteAttributeString("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument");
            w.WriteAttributeString("Target", "word/document.xml");
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private void WriteDocumentRels(XmlWriter w)
        {
            w.WriteStartElement("Relationships", PkgRelNs);

            w.WriteStartElement("Relationship", PkgRelNs);
            w.WriteAttributeString("Id", "rId1");
            w.WriteAttributeString("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles");
            w.WriteAttributeString("Target", "styles.xml");
            w.WriteEndElement();

            foreach (EmbeddedImageItem img in _images)
            {
                w.WriteStartElement("Relationship", PkgRelNs);
                w.WriteAttributeString("Id", img.RelId);
                w.WriteAttributeString("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image");
                w.WriteAttributeString("Target", img.MediaPath);
                w.WriteEndElement();
            }

            if (_watermark != null)
            {
                w.WriteStartElement("Relationship", PkgRelNs);
                w.WriteAttributeString("Id", "rIdHeader1");
                w.WriteAttributeString("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header");
                w.WriteAttributeString("Target", "header1.xml");
                w.WriteEndElement();
            }

            w.WriteEndElement();
        }

        private static void WriteStylesXml(XmlWriter w)
        {
            w.WriteStartElement("w", "styles", WNs);

            w.WriteStartElement("w", "docDefaults", WNs);
            w.WriteStartElement("w", "rPrDefault", WNs);
            w.WriteStartElement("w", "rPr", WNs);

            w.WriteStartElement("w", "rFonts", WNs);
            w.WriteAttributeString("w", "ascii", WNs, "Times New Roman");
            w.WriteAttributeString("w", "hAnsi", WNs, "Times New Roman");
            w.WriteAttributeString("w", "cs", WNs, "Times New Roman");
            w.WriteEndElement();

            w.WriteStartElement("w", "sz", WNs);
            w.WriteAttributeString("w", "val", WNs, "22");
            w.WriteEndElement();

            w.WriteStartElement("w", "szCs", WNs);
            w.WriteAttributeString("w", "val", WNs, "22");
            w.WriteEndElement();

            w.WriteEndElement(); // rPr
            w.WriteEndElement(); // rPrDefault

            w.WriteStartElement("w", "pPrDefault", WNs);
            w.WriteStartElement("w", "pPr", WNs);
            w.WriteStartElement("w", "spacing", WNs);
            w.WriteAttributeString("w", "after", WNs, "60");
            w.WriteAttributeString("w", "line", WNs, "260");
            w.WriteAttributeString("w", "lineRule", WNs, "auto");
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement(); // pPrDefault
            w.WriteEndElement(); // docDefaults

            w.WriteStartElement("w", "style", WNs);
            w.WriteAttributeString("w", "type", WNs, "paragraph");
            w.WriteAttributeString("w", "default", WNs, "1");
            w.WriteAttributeString("w", "styleId", WNs, "Normal");
            w.WriteStartElement("w", "name", WNs);
            w.WriteAttributeString("w", "val", WNs, "Normal");
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteEndElement(); // styles
        }

        private void WriteDocumentXml(XmlWriter w)
        {
            w.WriteStartElement("w", "document", WNs);
            w.WriteAttributeString("xmlns", "r", null, RNs);
            w.WriteAttributeString("xmlns", "wp", null, WpNs);
            w.WriteAttributeString("xmlns", "a", null, ANs);
            w.WriteAttributeString("xmlns", "pic", null, PicNs);

            w.WriteStartElement("w", "body", WNs);

            foreach (object block in _blocks)
            {
                DocxParagraph para = block as DocxParagraph;
                if (para != null)
                {
                    WriteParagraph(w, para);
                    continue;
                }

                DocxTable tbl = block as DocxTable;
                if (tbl != null)
                {
                    WriteTable(w, tbl);
                }
            }

            // Section properties (khổ giấy A4 dọc/ngang)
            w.WriteStartElement("w", "sectPr", WNs);
            if (_watermark != null)
            {
                w.WriteStartElement("w", "headerReference", WNs);
                w.WriteAttributeString("w", "type", WNs, "default");
                w.WriteAttributeString("r", "id", RNs, "rIdHeader1");
                w.WriteEndElement();
            }
            w.WriteStartElement("w", "pgSz", WNs);
            if (_landscape)
            {
                w.WriteAttributeString("w", "w", WNs, "16838");
                w.WriteAttributeString("w", "h", WNs, "11906");
                w.WriteAttributeString("w", "orient", WNs, "landscape");
            }
            else
            {
                w.WriteAttributeString("w", "w", WNs, "11906");
                w.WriteAttributeString("w", "h", WNs, "16838");
            }
            w.WriteEndElement();

            w.WriteStartElement("w", "pgMar", WNs);
            string mar = _marginTwips.ToString(CultureInfo.InvariantCulture);
            w.WriteAttributeString("w", "top", WNs, mar);
            w.WriteAttributeString("w", "right", WNs, mar);
            w.WriteAttributeString("w", "bottom", WNs, mar);
            w.WriteAttributeString("w", "left", WNs, mar);
            w.WriteAttributeString("w", "header", WNs, "360");
            w.WriteAttributeString("w", "footer", WNs, "360");
            w.WriteAttributeString("w", "gutter", WNs, "0");
            w.WriteEndElement();
            w.WriteEndElement(); // sectPr

            w.WriteEndElement(); // body
            w.WriteEndElement(); // document
        }

        private static void WriteParagraph(XmlWriter w, DocxParagraph p)
        {
            w.WriteStartElement("w", "p", WNs);

            // pPr theo đúng thứ tự chuẩn WordprocessingML: keepNext, pBdr, shd, spacing, jc
            w.WriteStartElement("w", "pPr", WNs);
            if (p.KeepWithNext)
            {
                w.WriteStartElement("w", "keepNext", WNs);
                w.WriteEndElement();
            }

            if (p.BottomBorder)
            {
                w.WriteStartElement("w", "pBdr", WNs);
                w.WriteStartElement("w", "bottom", WNs);
                w.WriteAttributeString("w", "val", WNs, "single");
                w.WriteAttributeString("w", "sz", WNs, "10");
                w.WriteAttributeString("w", "space", WNs, "1");
                w.WriteAttributeString("w", "color", WNs, string.IsNullOrEmpty(p.BottomBorderColor) ? "2B3A4A" : p.BottomBorderColor);
                w.WriteEndElement();
                w.WriteEndElement();
            }

            if (!string.IsNullOrEmpty(p.ShadingHex))
            {
                w.WriteStartElement("w", "shd", WNs);
                w.WriteAttributeString("w", "val", WNs, "clear");
                w.WriteAttributeString("w", "color", WNs, "auto");
                w.WriteAttributeString("w", "fill", WNs, p.ShadingHex);
                w.WriteEndElement();
            }

            w.WriteStartElement("w", "spacing", WNs);
            w.WriteAttributeString("w", "before", WNs, p.SpaceBeforeTwips.ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("w", "after", WNs, p.SpaceAfterTwips.ToString(CultureInfo.InvariantCulture));
            w.WriteEndElement();

            if (!string.IsNullOrEmpty(p.Align) && p.Align != "left")
            {
                w.WriteStartElement("w", "jc", WNs);
                w.WriteAttributeString("w", "val", WNs, p.Align);
                w.WriteEndElement();
            }

            w.WriteEndElement(); // pPr

            foreach (DocxRun run in p.Runs)
            {
                WriteRun(w, run);
            }

            if (p.Image != null)
            {
                WriteInlineImageRun(w, p.Image);
            }

            w.WriteEndElement(); // p
        }

        private static void WriteRun(XmlWriter w, DocxRun run)
        {
            w.WriteStartElement("w", "r", WNs);

            // rPr theo đúng thứ tự: rFonts, b, i, color, sz, szCs, u
            w.WriteStartElement("w", "rPr", WNs);

            w.WriteStartElement("w", "rFonts", WNs);
            w.WriteAttributeString("w", "ascii", WNs, "Times New Roman");
            w.WriteAttributeString("w", "hAnsi", WNs, "Times New Roman");
            w.WriteAttributeString("w", "cs", WNs, "Times New Roman");
            w.WriteEndElement();

            if (run.Bold)
            {
                w.WriteStartElement("w", "b", WNs);
                w.WriteEndElement();
            }

            if (run.Italic)
            {
                w.WriteStartElement("w", "i", WNs);
                w.WriteEndElement();
            }

            if (!string.IsNullOrEmpty(run.ColorHex))
            {
                w.WriteStartElement("w", "color", WNs);
                w.WriteAttributeString("w", "val", WNs, run.ColorHex);
                w.WriteEndElement();
            }

            string halfPts = ((int)Math.Round(run.FontSizePt * 2.0)).ToString(CultureInfo.InvariantCulture);
            w.WriteStartElement("w", "sz", WNs);
            w.WriteAttributeString("w", "val", WNs, halfPts);
            w.WriteEndElement();

            w.WriteStartElement("w", "szCs", WNs);
            w.WriteAttributeString("w", "val", WNs, halfPts);
            w.WriteEndElement();

            if (run.Underline)
            {
                w.WriteStartElement("w", "u", WNs);
                w.WriteAttributeString("w", "val", WNs, "single");
                w.WriteEndElement();
            }

            w.WriteEndElement(); // rPr

            w.WriteStartElement("w", "t", WNs);
            w.WriteAttributeString("xml", "space", null, "preserve");
            w.WriteString(SanitizeXmlText(run.Text));
            w.WriteEndElement();

            w.WriteEndElement(); // r
        }

        private static void WriteInlineImageRun(XmlWriter w, DocxInlineImage img)
        {
            string cx = img.WidthEmu.ToString(CultureInfo.InvariantCulture);
            string cy = img.HeightEmu.ToString(CultureInfo.InvariantCulture);
            string id1 = img.DocPrId.ToString(CultureInfo.InvariantCulture);
            string id2 = (img.DocPrId + 1000).ToString(CultureInfo.InvariantCulture);

            w.WriteStartElement("w", "r", WNs);
            w.WriteStartElement("w", "drawing", WNs);

            w.WriteStartElement("wp", "inline", WpNs);
            w.WriteAttributeString("distT", "0");
            w.WriteAttributeString("distB", "0");
            w.WriteAttributeString("distL", "0");
            w.WriteAttributeString("distR", "0");

            w.WriteStartElement("wp", "extent", WpNs);
            w.WriteAttributeString("cx", cx);
            w.WriteAttributeString("cy", cy);
            w.WriteEndElement();

            w.WriteStartElement("wp", "effectExtent", WpNs);
            w.WriteAttributeString("l", "0");
            w.WriteAttributeString("t", "0");
            w.WriteAttributeString("r", "0");
            w.WriteAttributeString("b", "0");
            w.WriteEndElement();

            w.WriteStartElement("wp", "docPr", WpNs);
            w.WriteAttributeString("id", id1);
            w.WriteAttributeString("name", img.Name);
            w.WriteEndElement();

            w.WriteStartElement("wp", "cNvGraphicFramePr", WpNs);
            w.WriteStartElement("a", "graphicFrameLocks", ANs);
            w.WriteAttributeString("noChangeAspect", "1");
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteStartElement("a", "graphic", ANs);
            w.WriteStartElement("a", "graphicData", ANs);
            w.WriteAttributeString("uri", PicNs);

            w.WriteStartElement("pic", "pic", PicNs);

            w.WriteStartElement("pic", "nvPicPr", PicNs);
            w.WriteStartElement("pic", "cNvPr", PicNs);
            w.WriteAttributeString("id", id2);
            w.WriteAttributeString("name", img.Name + ".png");
            w.WriteEndElement();
            w.WriteStartElement("pic", "cNvPicPr", PicNs);
            w.WriteEndElement();
            w.WriteEndElement(); // nvPicPr

            w.WriteStartElement("pic", "blipFill", PicNs);
            w.WriteStartElement("a", "blip", ANs);
            w.WriteAttributeString("r", "embed", RNs, img.RelId);
            w.WriteEndElement();
            w.WriteStartElement("a", "stretch", ANs);
            w.WriteStartElement("a", "fillRect", ANs);
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement(); // blipFill

            w.WriteStartElement("pic", "spPr", PicNs);
            w.WriteStartElement("a", "xfrm", ANs);
            w.WriteStartElement("a", "off", ANs);
            w.WriteAttributeString("x", "0");
            w.WriteAttributeString("y", "0");
            w.WriteEndElement();
            w.WriteStartElement("a", "ext", ANs);
            w.WriteAttributeString("cx", cx);
            w.WriteAttributeString("cy", cy);
            w.WriteEndElement();
            w.WriteEndElement(); // xfrm

            w.WriteStartElement("a", "prstGeom", ANs);
            w.WriteAttributeString("prst", "rect");
            w.WriteStartElement("a", "avLst", ANs);
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement(); // spPr

            w.WriteEndElement(); // pic
            w.WriteEndElement(); // graphicData
            w.WriteEndElement(); // graphic
            w.WriteEndElement(); // inline
            w.WriteEndElement(); // drawing
            w.WriteEndElement(); // r
        }

        private static void WriteWatermarkHeaderRels(XmlWriter w)
        {
            w.WriteStartElement("Relationships", PkgRelNs);
            w.WriteStartElement("Relationship", PkgRelNs);
            w.WriteAttributeString("Id", "rId1");
            w.WriteAttributeString("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image");
            w.WriteAttributeString("Target", "media/watermark.png");
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private void WriteWatermarkHeaderXml(XmlWriter w)
        {
            string cx = _watermark.WidthEmu.ToString(CultureInfo.InvariantCulture);
            string cy = _watermark.HeightEmu.ToString(CultureInfo.InvariantCulture);
            string id1 = _watermark.DocPrId.ToString(CultureInfo.InvariantCulture);
            string id2 = (_watermark.DocPrId + 2000).ToString(CultureInfo.InvariantCulture);

            w.WriteStartElement("w", "hdr", WNs);
            w.WriteAttributeString("xmlns", "r", null, RNs);
            w.WriteAttributeString("xmlns", "wp", null, WpNs);
            w.WriteAttributeString("xmlns", "a", null, ANs);
            w.WriteAttributeString("xmlns", "pic", null, PicNs);

            w.WriteStartElement("w", "p", WNs);
            w.WriteStartElement("w", "r", WNs);
            w.WriteStartElement("w", "drawing", WNs);

            // wp:anchor với behindDoc="1" đặt ảnh nằm sau nội dung và căn giữa trang
            w.WriteStartElement("wp", "anchor", WpNs);
            w.WriteAttributeString("distT", "0");
            w.WriteAttributeString("distB", "0");
            w.WriteAttributeString("distL", "0");
            w.WriteAttributeString("distR", "0");
            w.WriteAttributeString("simplePos", "0");
            w.WriteAttributeString("relativeHeight", "251658240");
            w.WriteAttributeString("behindDoc", "1");
            w.WriteAttributeString("locked", "0");
            w.WriteAttributeString("layoutInCell", "1");
            w.WriteAttributeString("allowOverlap", "1");

            w.WriteStartElement("wp", "simplePos", WpNs);
            w.WriteAttributeString("x", "0");
            w.WriteAttributeString("y", "0");
            w.WriteEndElement();

            w.WriteStartElement("wp", "positionH", WpNs);
            w.WriteAttributeString("relativeFrom", "page");
            w.WriteStartElement("wp", "align", WpNs);
            w.WriteString("center");
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteStartElement("wp", "positionV", WpNs);
            w.WriteAttributeString("relativeFrom", "page");
            w.WriteStartElement("wp", "align", WpNs);
            w.WriteString("center");
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteStartElement("wp", "extent", WpNs);
            w.WriteAttributeString("cx", cx);
            w.WriteAttributeString("cy", cy);
            w.WriteEndElement();

            w.WriteStartElement("wp", "effectExtent", WpNs);
            w.WriteAttributeString("l", "0");
            w.WriteAttributeString("t", "0");
            w.WriteAttributeString("r", "0");
            w.WriteAttributeString("b", "0");
            w.WriteEndElement();

            w.WriteStartElement("wp", "wrapNone", WpNs);
            w.WriteEndElement();

            w.WriteStartElement("wp", "docPr", WpNs);
            w.WriteAttributeString("id", id1);
            w.WriteAttributeString("name", "WatermarkLogo");
            w.WriteEndElement();

            w.WriteStartElement("wp", "cNvGraphicFramePr", WpNs);
            w.WriteStartElement("a", "graphicFrameLocks", ANs);
            w.WriteAttributeString("noChangeAspect", "1");
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteStartElement("a", "graphic", ANs);
            w.WriteStartElement("a", "graphicData", ANs);
            w.WriteAttributeString("uri", PicNs);

            w.WriteStartElement("pic", "pic", PicNs);

            w.WriteStartElement("pic", "nvPicPr", PicNs);
            w.WriteStartElement("pic", "cNvPr", PicNs);
            w.WriteAttributeString("id", id2);
            w.WriteAttributeString("name", "watermark.png");
            w.WriteEndElement();
            w.WriteStartElement("pic", "cNvPicPr", PicNs);
            w.WriteEndElement();
            w.WriteEndElement(); // nvPicPr

            w.WriteStartElement("pic", "blipFill", PicNs);
            w.WriteStartElement("a", "blip", ANs);
            w.WriteAttributeString("r", "embed", RNs, "rId1");
            w.WriteEndElement();
            w.WriteStartElement("a", "stretch", ANs);
            w.WriteStartElement("a", "fillRect", ANs);
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement(); // blipFill

            w.WriteStartElement("pic", "spPr", PicNs);
            w.WriteStartElement("a", "xfrm", ANs);
            w.WriteStartElement("a", "off", ANs);
            w.WriteAttributeString("x", "0");
            w.WriteAttributeString("y", "0");
            w.WriteEndElement();
            w.WriteStartElement("a", "ext", ANs);
            w.WriteAttributeString("cx", cx);
            w.WriteAttributeString("cy", cy);
            w.WriteEndElement();
            w.WriteEndElement(); // xfrm

            w.WriteStartElement("a", "prstGeom", ANs);
            w.WriteAttributeString("prst", "rect");
            w.WriteStartElement("a", "avLst", ANs);
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement(); // spPr

            w.WriteEndElement(); // pic
            w.WriteEndElement(); // graphicData
            w.WriteEndElement(); // graphic
            w.WriteEndElement(); // anchor
            w.WriteEndElement(); // drawing
            w.WriteEndElement(); // r
            w.WriteEndElement(); // p
            w.WriteEndElement(); // hdr
        }

        private static void WriteTable(XmlWriter w, DocxTable tbl)
        {
            w.WriteStartElement("w", "tbl", WNs);

            // tblPr theo thứ tự: tblW, jc, tblBorders, tblLayout, tblCellMar
            w.WriteStartElement("w", "tblPr", WNs);

            w.WriteStartElement("w", "tblW", WNs);
            w.WriteAttributeString("w", "w", WNs, tbl.TotalWidthTwips.ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("w", "type", WNs, "dxa");
            w.WriteEndElement();

            w.WriteStartElement("w", "jc", WNs);
            w.WriteAttributeString("w", "val", WNs, "center");
            w.WriteEndElement();

            w.WriteStartElement("w", "tblBorders", WNs);
            string[] sides = { "top", "left", "bottom", "right", "insideH", "insideV" };
            foreach (string side in sides)
            {
                w.WriteStartElement("w", side, WNs);
                if (tbl.ShowBorders)
                {
                    w.WriteAttributeString("w", "val", WNs, "single");
                    w.WriteAttributeString("w", "sz", WNs, tbl.BorderSize.ToString(CultureInfo.InvariantCulture));
                    w.WriteAttributeString("w", "space", WNs, "0");
                    w.WriteAttributeString("w", "color", WNs, tbl.BorderColorHex);
                }
                else
                {
                    w.WriteAttributeString("w", "val", WNs, "none");
                }
                w.WriteEndElement();
            }
            w.WriteEndElement(); // tblBorders

            w.WriteStartElement("w", "tblLayout", WNs);
            w.WriteAttributeString("w", "type", WNs, "fixed");
            w.WriteEndElement();

            w.WriteStartElement("w", "tblCellMar", WNs);
            WriteCellMargin(w, "top", tbl.CellPaddingTopBottom);
            WriteCellMargin(w, "left", tbl.CellPaddingLeftRight);
            WriteCellMargin(w, "bottom", tbl.CellPaddingTopBottom);
            WriteCellMargin(w, "right", tbl.CellPaddingLeftRight);
            w.WriteEndElement();

            w.WriteEndElement(); // tblPr

            // tblGrid
            w.WriteStartElement("w", "tblGrid", WNs);
            foreach (int cw in tbl.GridColWidths)
            {
                w.WriteStartElement("w", "gridCol", WNs);
                w.WriteAttributeString("w", "w", WNs, cw.ToString(CultureInfo.InvariantCulture));
                w.WriteEndElement();
            }
            w.WriteEndElement();

            // Rows
            foreach (DocxRow row in tbl.Rows)
            {
                w.WriteStartElement("w", "tr", WNs);

                if (row.CantSplit || row.IsHeader)
                {
                    w.WriteStartElement("w", "trPr", WNs);
                    if (row.CantSplit)
                    {
                        w.WriteStartElement("w", "cantSplit", WNs);
                        w.WriteEndElement();
                    }
                    if (row.IsHeader)
                    {
                        w.WriteStartElement("w", "tblHeader", WNs);
                        w.WriteEndElement();
                    }
                    w.WriteEndElement();
                }

                foreach (DocxCell cell in row.Cells)
                {
                    w.WriteStartElement("w", "tc", WNs);

                    // tcPr theo thứ tự: tcW, gridSpan, tcBorders, shd, vAlign
                    w.WriteStartElement("w", "tcPr", WNs);

                    w.WriteStartElement("w", "tcW", WNs);
                    w.WriteAttributeString("w", "w", WNs, cell.WidthTwips.ToString(CultureInfo.InvariantCulture));
                    w.WriteAttributeString("w", "type", WNs, "dxa");
                    w.WriteEndElement();

                    if (cell.GridSpan > 1)
                    {
                        w.WriteStartElement("w", "gridSpan", WNs);
                        w.WriteAttributeString("w", "val", WNs, cell.GridSpan.ToString(CultureInfo.InvariantCulture));
                        w.WriteEndElement();
                    }

                    if (cell.HasCustomBorder)
                    {
                        w.WriteStartElement("w", "tcBorders", WNs);
                        string[] cellSides = { "top", "left", "bottom", "right" };
                        string sz = (cell.CustomBorderSize > 0 ? cell.CustomBorderSize : 6).ToString(CultureInfo.InvariantCulture);
                        string color = string.IsNullOrEmpty(cell.CustomBorderColor) ? "6E7F94" : cell.CustomBorderColor;
                        foreach (string side in cellSides)
                        {
                            w.WriteStartElement("w", side, WNs);
                            w.WriteAttributeString("w", "val", WNs, "single");
                            w.WriteAttributeString("w", "sz", WNs, sz);
                            w.WriteAttributeString("w", "space", WNs, "0");
                            w.WriteAttributeString("w", "color", WNs, color);
                            w.WriteEndElement();
                        }
                        w.WriteEndElement();
                    }

                    if (!string.IsNullOrEmpty(cell.ShadingHex))
                    {
                        w.WriteStartElement("w", "shd", WNs);
                        w.WriteAttributeString("w", "val", WNs, "clear");
                        w.WriteAttributeString("w", "color", WNs, "auto");
                        w.WriteAttributeString("w", "fill", WNs, cell.ShadingHex);
                        w.WriteEndElement();
                    }

                    if (!string.IsNullOrEmpty(cell.VerticalAlign))
                    {
                        w.WriteStartElement("w", "vAlign", WNs);
                        w.WriteAttributeString("w", "val", WNs, cell.VerticalAlign);
                        w.WriteEndElement();
                    }

                    w.WriteEndElement(); // tcPr

                    if (cell.Paragraphs.Count == 0)
                    {
                        WriteParagraph(w, new DocxParagraph("left", 0, 0));
                    }
                    else
                    {
                        foreach (DocxParagraph p in cell.Paragraphs)
                        {
                            WriteParagraph(w, p);
                        }
                    }

                    w.WriteEndElement(); // tc
                }

                w.WriteEndElement(); // tr
            }

            w.WriteEndElement(); // tbl
        }

        private static void WriteCellMargin(XmlWriter w, string side, int twips)
        {
            w.WriteStartElement("w", side, WNs);
            w.WriteAttributeString("w", "w", WNs, twips.ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("w", "type", WNs, "dxa");
            w.WriteEndElement();
        }

        private static string SanitizeXmlText(string input)
        {
            if (string.IsNullOrEmpty(input))
            {
                return "";
            }

            StringBuilder sb = new StringBuilder(input.Length);
            for (int i = 0; i < input.Length; i++)
            {
                char ch = input[i];
                if (ch == '\t' || ch == '\n' || ch == '\r' || ch >= 0x20)
                {
                    sb.Append(ch);
                }
            }
            return sb.ToString();
        }
    }
}
