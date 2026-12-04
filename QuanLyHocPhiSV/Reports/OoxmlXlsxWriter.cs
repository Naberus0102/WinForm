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
    public enum XlsxStyle
    {
        Default = 0,
        TenDonVi = 1,
        TieuDe = 2,
        SubTitle = 3,
        SectionHeader = 4,
        MetaLabel = 5,
        MetaValue = 6,
        KpiNumber = 7,
        KpiMoney = 8,
        TableHeader = 9,
        CellLeft = 10,
        CellCenter = 11,
        CellInt = 12,
        CellMoney = 13,
        CellPercent = 14,
        TotalLeft = 15,
        TotalCenter = 16,
        TotalInt = 17,
        TotalMoney = 18,
        TotalPercent = 19,
        BangChu = 20,
        StatusPaid = 21,
        StatusUnpaid = 22,
        FooterItalic = 23,
        SignBold = 24,
        SignItalic = 25,
        MetaValueBold = 26,
        SummaryRightLabel = 27
    }

    public class XlsxCellData
    {
        public int ColumnIndex { get; set; } // 1-based
        public XlsxStyle Style { get; set; }
        public bool IsNumber { get; set; }
        public string StringValue { get; set; }
        public decimal NumberValue { get; set; }
    }

    public class XlsxRowData
    {
        public int RowIndex { get; set; } // 1-based
        public double Height { get; set; }
        public List<XlsxCellData> Cells { get; private set; }

        public XlsxRowData(int rowIndex, double height)
        {
            RowIndex = rowIndex;
            Height = height;
            Cells = new List<XlsxCellData>();
        }
    }

    public class XlsxImageData
    {
        public byte[] PngBytes { get; set; }
        public int FromCol { get; set; } // 0-based
        public int FromRow { get; set; } // 0-based
        public long ColOffsetEmu { get; set; }
        public long RowOffsetEmu { get; set; }
        public long WidthEmu { get; set; }
        public long HeightEmu { get; set; }
        public string Name { get; set; }
    }

    public class XlsxWorksheetBuilder
    {
        public string Name { get; private set; }
        public bool Landscape { get; set; }
        public List<double> ColumnWidths { get; private set; }
        public List<XlsxRowData> Rows { get; private set; }
        public List<string> MergeRefs { get; private set; }
        public XlsxImageData TopLeftLogo { get; private set; }

        private int _nextRowIndex = 1;

        public XlsxWorksheetBuilder(string name, bool landscape)
        {
            Name = SanitizeSheetName(name);
            Landscape = landscape;
            ColumnWidths = new List<double>();
            Rows = new List<XlsxRowData>();
            MergeRefs = new List<string>();
        }

        public void SetColumnWidths(params double[] widths)
        {
            ColumnWidths.Clear();
            foreach (double w in widths)
            {
                ColumnWidths.Add(Math.Max(5.0, w));
            }
        }

        public void SetTopLeftLogo(Image image, int fromCol, int fromRow, double widthPx, double heightPx, double offsetXPx = 4, double offsetYPx = 2)
        {
            if (image == null || image.Width <= 0 || image.Height <= 0)
            {
                TopLeftLogo = null;
                return;
            }

            byte[] pngBytes;
            using (MemoryStream ms = new MemoryStream())
            {
                image.Save(ms, ImageFormat.Png);
                pngBytes = ms.ToArray();
            }

            const double emuPerPx = 9525.0; // 914400 / 96 DPI
            TopLeftLogo = new XlsxImageData
            {
                PngBytes = pngBytes,
                FromCol = Math.Max(0, fromCol),
                FromRow = Math.Max(0, fromRow),
                ColOffsetEmu = (long)Math.Round(Math.Max(0, offsetXPx) * emuPerPx),
                RowOffsetEmu = (long)Math.Round(Math.Max(0, offsetYPx) * emuPerPx),
                WidthEmu = (long)Math.Round(Math.Max(16, widthPx) * emuPerPx),
                HeightEmu = (long)Math.Round(Math.Max(16, heightPx) * emuPerPx),
                Name = "LogoTruong"
            };
        }

        public XlsxRowData AddRow(double height)
        {
            XlsxRowData row = new XlsxRowData(_nextRowIndex++, height);
            Rows.Add(row);
            return row;
        }

        public void AddBlankRow(double height)
        {
            AddRow(height);
        }

        public void AddMergedStringRow(double height, int startCol, int endCol, XlsxStyle style, string text)
        {
            XlsxRowData row = AddRow(height);
            AddMergedStringCells(row, startCol, endCol, style, text);
        }

        public void AddMergedStringCells(XlsxRowData row, int startCol, int endCol, XlsxStyle style, string text)
        {
            row.Cells.Add(new XlsxCellData
            {
                ColumnIndex = startCol,
                Style = style,
                IsNumber = false,
                StringValue = text ?? ""
            });

            for (int c = startCol + 1; c <= endCol; c++)
            {
                row.Cells.Add(new XlsxCellData
                {
                    ColumnIndex = c,
                    Style = style,
                    IsNumber = false,
                    StringValue = ""
                });
            }

            if (endCol > startCol)
            {
                MergeRefs.Add(string.Format(
                    CultureInfo.InvariantCulture,
                    "{0}{1}:{2}{1}",
                    OoxmlXlsxWriter.ColumnToLetters(startCol),
                    row.RowIndex,
                    OoxmlXlsxWriter.ColumnToLetters(endCol)));
            }
        }

        public void AddMergedNumberCells(XlsxRowData row, int startCol, int endCol, XlsxStyle style, decimal value)
        {
            row.Cells.Add(new XlsxCellData
            {
                ColumnIndex = startCol,
                Style = style,
                IsNumber = true,
                NumberValue = value
            });

            for (int c = startCol + 1; c <= endCol; c++)
            {
                row.Cells.Add(new XlsxCellData
                {
                    ColumnIndex = c,
                    Style = style,
                    IsNumber = false,
                    StringValue = ""
                });
            }

            if (endCol > startCol)
            {
                MergeRefs.Add(string.Format(
                    CultureInfo.InvariantCulture,
                    "{0}{1}:{2}{1}",
                    OoxmlXlsxWriter.ColumnToLetters(startCol),
                    row.RowIndex,
                    OoxmlXlsxWriter.ColumnToLetters(endCol)));
            }
        }

        public void AddStringCell(XlsxRowData row, int col, XlsxStyle style, string text)
        {
            row.Cells.Add(new XlsxCellData
            {
                ColumnIndex = col,
                Style = style,
                IsNumber = false,
                StringValue = text ?? ""
            });
        }

        public void AddNumberCell(XlsxRowData row, int col, XlsxStyle style, decimal value)
        {
            row.Cells.Add(new XlsxCellData
            {
                ColumnIndex = col,
                Style = style,
                IsNumber = true,
                NumberValue = value
            });
        }

        private static string SanitizeSheetName(string name)
        {
            if (string.IsNullOrWhiteSpace(name))
            {
                return "Sheet1";
            }

            char[] invalid = { '\\', '/', '?', '*', '[', ']', ':' };
            string result = name.Trim();
            foreach (char c in invalid)
            {
                result = result.Replace(c, '_');
            }

            if (result.Length > 31)
            {
                result = result.Substring(0, 31);
            }

            return string.IsNullOrEmpty(result) ? "Sheet1" : result;
        }
    }

    /// <summary>
    /// Ghi trực tiếp tệp Microsoft Excel định dạng chuẩn OOXML (.xlsx) thuần .NET (không cần NuGet hay COM Excel).
    /// </summary>
    public static class OoxmlXlsxWriter
    {
        private const string MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string RelDocNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string PkgRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string ContentTypesNs = "http://schemas.openxmlformats.org/package/2006/content-types";
        private const string XdrNs = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        private const string ANs = "http://schemas.openxmlformats.org/drawingml/2006/main";

        public static void SaveWorkbook(string filePath, IList<XlsxWorksheetBuilder> sheets)
        {
            if (string.IsNullOrWhiteSpace(filePath))
            {
                throw new ArgumentNullException("filePath");
            }

            if (sheets == null || sheets.Count == 0)
            {
                throw new ArgumentException("Workbook phải có ít nhất một trang tính.", "sheets");
            }

            string dir = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            using (FileStream fs = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.None))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Create, false))
            {
                WriteXmlEntry(zip, "[Content_Types].xml", w => WriteContentTypes(w, sheets));
                WriteXmlEntry(zip, "_rels/.rels", WriteRootRels);
                WriteXmlEntry(zip, "xl/workbook.xml", w => WriteWorkbookXml(w, sheets));
                WriteXmlEntry(zip, "xl/_rels/workbook.xml.rels", w => WriteWorkbookRels(w, sheets.Count));
                WriteXmlEntry(zip, "xl/styles.xml", WriteStylesXml);

                for (int i = 0; i < sheets.Count; i++)
                {
                    int sheetNum = i + 1;
                    XlsxWorksheetBuilder sheet = sheets[i];
                    WriteXmlEntry(zip, string.Format(CultureInfo.InvariantCulture, "xl/worksheets/sheet{0}.xml", sheetNum),
                        w => WriteWorksheetXml(w, sheet));

                    if (sheet.TopLeftLogo != null)
                    {
                        WriteXmlEntry(zip, string.Format(CultureInfo.InvariantCulture, "xl/worksheets/_rels/sheet{0}.xml.rels", sheetNum),
                            w => WriteWorksheetDrawingRels(w, sheetNum));
                        WriteXmlEntry(zip, string.Format(CultureInfo.InvariantCulture, "xl/drawings/drawing{0}.xml", sheetNum),
                            w => WriteDrawingXml(w, sheet.TopLeftLogo));
                        WriteXmlEntry(zip, string.Format(CultureInfo.InvariantCulture, "xl/drawings/_rels/drawing{0}.xml.rels", sheetNum),
                            w => WriteDrawingImageRels(w, sheetNum));

                        ZipArchiveEntry imgEntry = zip.CreateEntry(
                            string.Format(CultureInfo.InvariantCulture, "xl/media/image{0}.png", sheetNum),
                            CompressionLevel.NoCompression);
                        using (Stream s = imgEntry.Open())
                        {
                            s.Write(sheet.TopLeftLogo.PngBytes, 0, sheet.TopLeftLogo.PngBytes.Length);
                        }
                    }
                }
            }
        }

        public static string ColumnToLetters(int columnIndex)
        {
            int dividend = columnIndex;
            string name = "";
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                name = Convert.ToChar(65 + modulo) + name;
                dividend = (dividend - modulo) / 26;
            }
            return name;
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

        private static void WriteContentTypes(XmlWriter w, IList<XlsxWorksheetBuilder> sheets)
        {
            w.WriteStartElement("Types", ContentTypesNs);

            WriteDefaultType(w, "rels", "application/vnd.openxmlformats-package.relationships+xml");
            WriteDefaultType(w, "xml", "application/xml");

            bool hasAnyImage = false;
            for (int i = 0; i < sheets.Count; i++)
            {
                if (sheets[i].TopLeftLogo != null)
                {
                    hasAnyImage = true;
                    break;
                }
            }
            if (hasAnyImage)
            {
                WriteDefaultType(w, "png", "image/png");
            }

            WriteOverrideType(w, "/xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
            WriteOverrideType(w, "/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");

            for (int i = 0; i < sheets.Count; i++)
            {
                int sheetNum = i + 1;
                WriteOverrideType(
                    w,
                    string.Format(CultureInfo.InvariantCulture, "/xl/worksheets/sheet{0}.xml", sheetNum),
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");

                if (sheets[i].TopLeftLogo != null)
                {
                    WriteOverrideType(
                        w,
                        string.Format(CultureInfo.InvariantCulture, "/xl/drawings/drawing{0}.xml", sheetNum),
                        "application/vnd.openxmlformats-officedocument.drawing+xml");
                }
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
            w.WriteAttributeString("Target", "xl/workbook.xml");
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private static void WriteWorkbookXml(XmlWriter w, IList<XlsxWorksheetBuilder> sheets)
        {
            w.WriteStartElement("workbook", MainNs);
            w.WriteAttributeString("xmlns", "r", null, RelDocNs);

            w.WriteStartElement("sheets", MainNs);
            for (int i = 0; i < sheets.Count; i++)
            {
                w.WriteStartElement("sheet", MainNs);
                w.WriteAttributeString("name", sheets[i].Name);
                w.WriteAttributeString("sheetId", (i + 1).ToString(CultureInfo.InvariantCulture));
                w.WriteAttributeString("id", RelDocNs, "rId" + (i + 1).ToString(CultureInfo.InvariantCulture));
                w.WriteEndElement();
            }
            w.WriteEndElement(); // sheets

            w.WriteEndElement(); // workbook
        }

        private static void WriteWorkbookRels(XmlWriter w, int sheetCount)
        {
            w.WriteStartElement("Relationships", PkgRelNs);

            for (int i = 1; i <= sheetCount; i++)
            {
                w.WriteStartElement("Relationship", PkgRelNs);
                w.WriteAttributeString("Id", "rId" + i.ToString(CultureInfo.InvariantCulture));
                w.WriteAttributeString("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet");
                w.WriteAttributeString("Target", string.Format(CultureInfo.InvariantCulture, "worksheets/sheet{0}.xml", i));
                w.WriteEndElement();
            }

            w.WriteStartElement("Relationship", PkgRelNs);
            w.WriteAttributeString("Id", "rId" + (sheetCount + 1).ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles");
            w.WriteAttributeString("Target", "styles.xml");
            w.WriteEndElement();

            w.WriteEndElement();
        }

        private static void WriteStylesXml(XmlWriter w)
        {
            w.WriteStartElement("styleSheet", MainNs);

            // 1. Custom number formats
            w.WriteStartElement("numFmts", MainNs);
            w.WriteAttributeString("count", "2");
            WriteNumFmt(w, 164, "#,##0");
            WriteNumFmt(w, 165, "0.0%");
            w.WriteEndElement();

            // 2. Fonts
            // 0: Normal 11pt black
            // 1: Bold 12pt #142341 (TenDonVi)
            // 2: Bold 15pt #142341 (TieuDe)
            // 3: Italic 10pt #333333 (SubTitle / SignItalic)
            // 4: Bold 11pt #142341 (SectionHeader / SignBold)
            // 5: Bold 10pt #000000 (MetaLabel)
            // 6: Regular 10pt #000000 (MetaValue)
            // 7: Bold 10pt #142341 (KpiNumber / MetaValueBold)
            // 8: Bold 10pt #8B0000 (KpiMoney)
            // 9: Bold 11pt #FFFFFF (TableHeader)
            // 10: Regular 10.5pt #000000 (Cell)
            // 11: Bold 10.5pt #142341 (Total / SummaryRightLabel)
            // 12: Bold 10.5pt #8B0000 (TotalMoney)
            // 13: Bold Italic 10.5pt #142341 (BangChu)
            // 14: Bold 11pt #147D41 (StatusPaid)
            // 15: Bold 11pt #BE4123 (StatusUnpaid)
            // 16: Italic 9.5pt #555555 (FooterItalic)
            w.WriteStartElement("fonts", MainNs);
            w.WriteAttributeString("count", "17");
            WriteFont(w, 11, false, false, "FF000000");
            WriteFont(w, 12, true, false, "FF142341");
            WriteFont(w, 15, true, false, "FF142341");
            WriteFont(w, 10, false, true, "FF333333");
            WriteFont(w, 11, true, false, "FF142341");
            WriteFont(w, 10, true, false, "FF000000");
            WriteFont(w, 10, false, false, "FF000000");
            WriteFont(w, 10, true, false, "FF142341");
            WriteFont(w, 10, true, false, "FF8B0000");
            WriteFont(w, 11, true, false, "FFFFFFFF");
            WriteFont(w, 10.5, false, false, "FF000000");
            WriteFont(w, 10.5, true, false, "FF142341");
            WriteFont(w, 10.5, true, false, "FF8B0000");
            WriteFont(w, 10.5, true, true, "FF142341");
            WriteFont(w, 11, true, false, "FF147D41");
            WriteFont(w, 11, true, false, "FFBE4123");
            WriteFont(w, 9.5, false, true, "FF555555");
            w.WriteEndElement();

            // 3. Fills (index 0 = none, index 1 = gray125 là bắt buộc theo chuẩn Excel OOXML)
            // 2: #E8F0FA (SectionHeader / Total)
            // 3: #F5F8FD (MetaLabel / SummaryRightLabel)
            // 4: #FFFFFF (MetaValue / KPI)
            // 5: #1E447A (TableHeader)
            // 6: #D7E4F2 (BangChu)
            // 7: #F0FCF5 (StatusPaid)
            // 8: #FFF6F2 (StatusUnpaid)
            w.WriteStartElement("fills", MainNs);
            w.WriteAttributeString("count", "9");
            WritePatternFill(w, "none", null);
            WritePatternFill(w, "gray125", null);
            WritePatternFill(w, "solid", "FFE8F0FA");
            WritePatternFill(w, "solid", "FFF5F8FD");
            WritePatternFill(w, "solid", "FFFFFFFF");
            WritePatternFill(w, "solid", "FF1E447A");
            WritePatternFill(w, "solid", "FFD7E4F2");
            WritePatternFill(w, "solid", "FFF0FCF5");
            WritePatternFill(w, "solid", "FFFFF6F2");
            w.WriteEndElement();

            // 4. Borders
            // 0: None
            // 1: Thin #B5C0D0
            // 2: Medium #147D41 (StatusPaid)
            // 3: Medium #BE4123 (StatusUnpaid)
            w.WriteStartElement("borders", MainNs);
            w.WriteAttributeString("count", "4");
            WriteBorder(w, null, null);
            WriteBorder(w, "thin", "FFB5C0D0");
            WriteBorder(w, "medium", "FF147D41");
            WriteBorder(w, "medium", "FFBE4123");
            w.WriteEndElement();

            // 5. cellStyleXfs
            w.WriteStartElement("cellStyleXfs", MainNs);
            w.WriteAttributeString("count", "1");
            w.WriteStartElement("xf", MainNs);
            w.WriteAttributeString("numFmtId", "0");
            w.WriteAttributeString("fontId", "0");
            w.WriteAttributeString("fillId", "0");
            w.WriteAttributeString("borderId", "0");
            w.WriteEndElement();
            w.WriteEndElement();

            // 6. cellXfs (khớp chính xác 1-1 với thứ tự enum XlsxStyle: 0..27)
            w.WriteStartElement("cellXfs", MainNs);
            w.WriteAttributeString("count", "28");
            WriteXf(w, 0, 0, 0, 0, "left", false);         // 0: Default
            WriteXf(w, 0, 1, 0, 0, "left", true);          // 1: TenDonVi
            WriteXf(w, 0, 2, 0, 0, "center", true);        // 2: TieuDe
            WriteXf(w, 0, 3, 0, 0, "center", true);        // 3: SubTitle
            WriteXf(w, 0, 4, 2, 1, "left", true);          // 4: SectionHeader
            WriteXf(w, 0, 5, 3, 1, "left", true);          // 5: MetaLabel
            WriteXf(w, 0, 6, 4, 1, "left", true);          // 6: MetaValue
            WriteXf(w, 164, 7, 4, 1, "right", true);       // 7: KpiNumber
            WriteXf(w, 164, 8, 4, 1, "right", true);       // 8: KpiMoney
            WriteXf(w, 0, 9, 5, 1, "center", true);        // 9: TableHeader
            WriteXf(w, 0, 10, 0, 1, "left", true);         // 10: CellLeft
            WriteXf(w, 0, 10, 0, 1, "center", true);       // 11: CellCenter
            WriteXf(w, 164, 10, 0, 1, "right", true);      // 12: CellInt
            WriteXf(w, 164, 10, 0, 1, "right", true);      // 13: CellMoney
            WriteXf(w, 165, 10, 0, 1, "right", true);      // 14: CellPercent
            WriteXf(w, 0, 11, 2, 1, "left", true);         // 15: TotalLeft
            WriteXf(w, 0, 11, 2, 1, "center", true);       // 16: TotalCenter
            WriteXf(w, 164, 11, 2, 1, "right", true);      // 17: TotalInt
            WriteXf(w, 164, 12, 2, 1, "right", true);      // 18: TotalMoney
            WriteXf(w, 165, 11, 2, 1, "right", true);      // 19: TotalPercent
            WriteXf(w, 0, 13, 6, 1, "left", true);         // 20: BangChu
            WriteXf(w, 0, 14, 7, 2, "center", true);       // 21: StatusPaid
            WriteXf(w, 0, 15, 8, 3, "center", true);       // 22: StatusUnpaid
            WriteXf(w, 0, 16, 0, 0, "left", true);         // 23: FooterItalic
            WriteXf(w, 0, 4, 0, 0, "center", true);        // 24: SignBold
            WriteXf(w, 0, 3, 0, 0, "center", true);        // 25: SignItalic
            WriteXf(w, 0, 7, 4, 1, "left", true);          // 26: MetaValueBold
            WriteXf(w, 0, 11, 3, 1, "right", true);        // 27: SummaryRightLabel
            w.WriteEndElement();

            // 7. cellStyles
            w.WriteStartElement("cellStyles", MainNs);
            w.WriteAttributeString("count", "1");
            w.WriteStartElement("cellStyle", MainNs);
            w.WriteAttributeString("name", "Normal");
            w.WriteAttributeString("xfId", "0");
            w.WriteAttributeString("builtinId", "0");
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteEndElement(); // styleSheet
        }

        private static void WriteNumFmt(XmlWriter w, int id, string formatCode)
        {
            w.WriteStartElement("numFmt", MainNs);
            w.WriteAttributeString("numFmtId", id.ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("formatCode", formatCode);
            w.WriteEndElement();
        }

        private static void WriteFont(XmlWriter w, double size, bool bold, bool italic, string argbColor)
        {
            w.WriteStartElement("font", MainNs);
            if (bold)
            {
                w.WriteStartElement("b", MainNs);
                w.WriteEndElement();
            }
            if (italic)
            {
                w.WriteStartElement("i", MainNs);
                w.WriteEndElement();
            }

            w.WriteStartElement("sz", MainNs);
            w.WriteAttributeString("val", size.ToString(CultureInfo.InvariantCulture));
            w.WriteEndElement();

            w.WriteStartElement("color", MainNs);
            w.WriteAttributeString("rgb", argbColor);
            w.WriteEndElement();

            w.WriteStartElement("name", MainNs);
            w.WriteAttributeString("val", "Times New Roman");
            w.WriteEndElement();

            w.WriteEndElement();
        }

        private static void WritePatternFill(XmlWriter w, string patternType, string argbBg)
        {
            w.WriteStartElement("fill", MainNs);
            w.WriteStartElement("patternFill", MainNs);
            w.WriteAttributeString("patternType", patternType);
            if (!string.IsNullOrEmpty(argbBg))
            {
                w.WriteStartElement("fgColor", MainNs);
                w.WriteAttributeString("rgb", argbBg);
                w.WriteEndElement();
                w.WriteStartElement("bgColor", MainNs);
                w.WriteAttributeString("indexed", "64");
                w.WriteEndElement();
            }
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private static void WriteBorder(XmlWriter w, string style, string argbColor)
        {
            w.WriteStartElement("border", MainNs);
            string[] sides = { "left", "right", "top", "bottom" };
            foreach (string side in sides)
            {
                w.WriteStartElement(side, MainNs);
                if (!string.IsNullOrEmpty(style))
                {
                    w.WriteAttributeString("style", style);
                    w.WriteStartElement("color", MainNs);
                    w.WriteAttributeString("rgb", argbColor);
                    w.WriteEndElement();
                }
                w.WriteEndElement();
            }
            w.WriteStartElement("diagonal", MainNs);
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private static void WriteXf(XmlWriter w, int numFmtId, int fontId, int fillId, int borderId, string hAlign, bool wrapText)
        {
            w.WriteStartElement("xf", MainNs);
            w.WriteAttributeString("numFmtId", numFmtId.ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("fontId", fontId.ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("fillId", fillId.ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("borderId", borderId.ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("xfId", "0");
            if (numFmtId != 0) w.WriteAttributeString("applyNumberFormat", "1");
            if (fontId != 0) w.WriteAttributeString("applyFont", "1");
            if (fillId != 0) w.WriteAttributeString("applyFill", "1");
            if (borderId != 0) w.WriteAttributeString("applyBorder", "1");
            w.WriteAttributeString("applyAlignment", "1");

            w.WriteStartElement("alignment", MainNs);
            w.WriteAttributeString("horizontal", hAlign);
            w.WriteAttributeString("vertical", "center");
            if (wrapText)
            {
                w.WriteAttributeString("wrapText", "1");
            }
            w.WriteEndElement();

            w.WriteEndElement();
        }

        private static void WriteWorksheetXml(XmlWriter w, XlsxWorksheetBuilder sheet)
        {
            w.WriteStartElement("worksheet", MainNs);
            if (sheet.TopLeftLogo != null)
            {
                w.WriteAttributeString("xmlns", "r", null, RelDocNs);
            }

            // Fit-to-width page setup property
            w.WriteStartElement("sheetPr", MainNs);
            w.WriteStartElement("pageSetUpPr", MainNs);
            w.WriteAttributeString("fitToPage", "1");
            w.WriteEndElement();
            w.WriteEndElement();

            w.WriteStartElement("sheetViews", MainNs);
            w.WriteStartElement("sheetView", MainNs);
            w.WriteAttributeString("workbookViewId", "0");
            w.WriteEndElement();
            w.WriteEndElement();

            // Column widths
            if (sheet.ColumnWidths.Count > 0)
            {
                w.WriteStartElement("cols", MainNs);
                for (int i = 0; i < sheet.ColumnWidths.Count; i++)
                {
                    string colIdx = (i + 1).ToString(CultureInfo.InvariantCulture);
                    w.WriteStartElement("col", MainNs);
                    w.WriteAttributeString("min", colIdx);
                    w.WriteAttributeString("max", colIdx);
                    w.WriteAttributeString("width", sheet.ColumnWidths[i].ToString("0.##", CultureInfo.InvariantCulture));
                    w.WriteAttributeString("customWidth", "1");
                    w.WriteEndElement();
                }
                w.WriteEndElement();
            }

            // Sheet data
            w.WriteStartElement("sheetData", MainNs);
            foreach (XlsxRowData row in sheet.Rows)
            {
                w.WriteStartElement("row", MainNs);
                w.WriteAttributeString("r", row.RowIndex.ToString(CultureInfo.InvariantCulture));
                if (row.Height > 0)
                {
                    w.WriteAttributeString("ht", row.Height.ToString("0.##", CultureInfo.InvariantCulture));
                    w.WriteAttributeString("customHeight", "1");
                }

                row.Cells.Sort((a, b) => a.ColumnIndex.CompareTo(b.ColumnIndex));
                foreach (XlsxCellData cell in row.Cells)
                {
                    string cellRef = ColumnToLetters(cell.ColumnIndex) + row.RowIndex.ToString(CultureInfo.InvariantCulture);
                    w.WriteStartElement("c", MainNs);
                    w.WriteAttributeString("r", cellRef);
                    w.WriteAttributeString("s", ((int)cell.Style).ToString(CultureInfo.InvariantCulture));

                    if (cell.IsNumber)
                    {
                        w.WriteStartElement("v", MainNs);
                        w.WriteString(cell.NumberValue.ToString(CultureInfo.InvariantCulture));
                        w.WriteEndElement();
                    }
                    else
                    {
                        w.WriteAttributeString("t", "inlineStr");
                        w.WriteStartElement("is", MainNs);
                        w.WriteStartElement("t", MainNs);
                        w.WriteAttributeString("xml", "space", null, "preserve");
                        w.WriteString(SanitizeXmlText(cell.StringValue));
                        w.WriteEndElement();
                        w.WriteEndElement();
                    }

                    w.WriteEndElement(); // c
                }

                w.WriteEndElement(); // row
            }
            w.WriteEndElement(); // sheetData

            // Merged cells
            if (sheet.MergeRefs.Count > 0)
            {
                w.WriteStartElement("mergeCells", MainNs);
                w.WriteAttributeString("count", sheet.MergeRefs.Count.ToString(CultureInfo.InvariantCulture));
                foreach (string mergeRef in sheet.MergeRefs)
                {
                    w.WriteStartElement("mergeCell", MainNs);
                    w.WriteAttributeString("ref", mergeRef);
                    w.WriteEndElement();
                }
                w.WriteEndElement();
            }

            // Page margins & A4 PageSetup
            w.WriteStartElement("pageMargins", MainNs);
            w.WriteAttributeString("left", "0.4");
            w.WriteAttributeString("right", "0.4");
            w.WriteAttributeString("top", "0.5");
            w.WriteAttributeString("bottom", "0.5");
            w.WriteAttributeString("header", "0.25");
            w.WriteAttributeString("footer", "0.25");
            w.WriteEndElement();

            w.WriteStartElement("pageSetup", MainNs);
            w.WriteAttributeString("paperSize", "9"); // A4
            w.WriteAttributeString("orientation", sheet.Landscape ? "landscape" : "portrait");
            w.WriteAttributeString("fitToWidth", "1");
            w.WriteAttributeString("fitToHeight", "0");
            w.WriteEndElement();

            if (sheet.TopLeftLogo != null)
            {
                w.WriteStartElement("drawing", MainNs);
                w.WriteAttributeString("id", RelDocNs, "rId1");
                w.WriteEndElement();
            }

            w.WriteEndElement(); // worksheet
        }

        private static void WriteWorksheetDrawingRels(XmlWriter w, int sheetNum)
        {
            w.WriteStartElement("Relationships", PkgRelNs);
            w.WriteStartElement("Relationship", PkgRelNs);
            w.WriteAttributeString("Id", "rId1");
            w.WriteAttributeString("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing");
            w.WriteAttributeString("Target", string.Format(CultureInfo.InvariantCulture, "../drawings/drawing{0}.xml", sheetNum));
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private static void WriteDrawingImageRels(XmlWriter w, int sheetNum)
        {
            w.WriteStartElement("Relationships", PkgRelNs);
            w.WriteStartElement("Relationship", PkgRelNs);
            w.WriteAttributeString("Id", "rId1");
            w.WriteAttributeString("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image");
            w.WriteAttributeString("Target", string.Format(CultureInfo.InvariantCulture, "../media/image{0}.png", sheetNum));
            w.WriteEndElement();
            w.WriteEndElement();
        }

        private static void WriteDrawingXml(XmlWriter w, XlsxImageData img)
        {
            string cx = img.WidthEmu.ToString(CultureInfo.InvariantCulture);
            string cy = img.HeightEmu.ToString(CultureInfo.InvariantCulture);

            w.WriteStartElement("xdr", "wsDr", XdrNs);
            w.WriteAttributeString("xmlns", "a", null, ANs);
            w.WriteAttributeString("xmlns", "r", null, RelDocNs);

            w.WriteStartElement("xdr", "oneCellAnchor", XdrNs);

            w.WriteStartElement("xdr", "from", XdrNs);
            w.WriteElementString("col", XdrNs, img.FromCol.ToString(CultureInfo.InvariantCulture));
            w.WriteElementString("colOff", XdrNs, img.ColOffsetEmu.ToString(CultureInfo.InvariantCulture));
            w.WriteElementString("row", XdrNs, img.FromRow.ToString(CultureInfo.InvariantCulture));
            w.WriteElementString("rowOff", XdrNs, img.RowOffsetEmu.ToString(CultureInfo.InvariantCulture));
            w.WriteEndElement(); // from

            w.WriteStartElement("xdr", "ext", XdrNs);
            w.WriteAttributeString("cx", cx);
            w.WriteAttributeString("cy", cy);
            w.WriteEndElement();

            w.WriteStartElement("xdr", "pic", XdrNs);

            w.WriteStartElement("xdr", "nvPicPr", XdrNs);
            w.WriteStartElement("xdr", "cNvPr", XdrNs);
            w.WriteAttributeString("id", "2");
            w.WriteAttributeString("name", string.IsNullOrWhiteSpace(img.Name) ? "LogoTruong" : img.Name);
            w.WriteEndElement();
            w.WriteStartElement("xdr", "cNvPicPr", XdrNs);
            w.WriteStartElement("a", "picLocks", ANs);
            w.WriteAttributeString("noChangeAspect", "1");
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement(); // nvPicPr

            w.WriteStartElement("xdr", "blipFill", XdrNs);
            w.WriteStartElement("a", "blip", ANs);
            w.WriteAttributeString("r", "embed", RelDocNs, "rId1");
            w.WriteEndElement();
            w.WriteStartElement("a", "stretch", ANs);
            w.WriteStartElement("a", "fillRect", ANs);
            w.WriteEndElement();
            w.WriteEndElement();
            w.WriteEndElement(); // blipFill

            w.WriteStartElement("xdr", "spPr", XdrNs);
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

            w.WriteStartElement("xdr", "clientData", XdrNs);
            w.WriteEndElement();

            w.WriteEndElement(); // oneCellAnchor
            w.WriteEndElement(); // wsDr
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
