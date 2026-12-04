using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text;

namespace QuanLyHocPhiSV.Reports
{
    /// <summary>
    /// Ghi trực tiếp tệp PDF 1.4 chuẩn ISO 32000-1 thuần .NET (không cần máy in ảo hay thư viện ngoài).
    /// Hỗ trợ nhiều trang A4 dọc/ngang, nén không mất dữ liệu (FlateDecode + PNG Up predictor)
    /// giữ nguyên độ sắc nét chữ tiếng Việt, đường kẻ và biểu đồ.
    /// </summary>
    public static class PdfDocumentWriter
    {
        public const float A4PortraitWidthPt = 595.28f;
        public const float A4PortraitHeightPt = 841.89f;

        public static void SavePagesToPdf(
            string filePath,
            IList<Bitmap> pages,
            bool landscape,
            string documentTitle)
        {
            if (string.IsNullOrWhiteSpace(filePath))
            {
                throw new ArgumentNullException("filePath");
            }

            if (pages == null || pages.Count == 0)
            {
                throw new ArgumentException("Danh sách trang PDF không được rỗng.", "pages");
            }

            float pageWidthPt = landscape ? A4PortraitHeightPt : A4PortraitWidthPt;
            float pageHeightPt = landscape ? A4PortraitWidthPt : A4PortraitHeightPt;

            string dir = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            // Sơ đồ object PDF:
            // 1: Catalog
            // 2: Pages
            // 3: Info
            // Với mỗi trang i (0..N-1):
            //   imgObj     = 4 + i * 3
            //   contentObj = 5 + i * 3
            //   pageObj    = 6 + i * 3
            int pageCount = pages.Count;
            int totalObjects = 3 + pageCount * 3;
            long[] offsets = new long[totalObjects + 1];

            using (FileStream fs = new FileStream(filePath, FileMode.Create, FileAccess.Write, FileShare.None))
            {
                // Header PDF 1.4 + dòng đánh dấu nhị phân
                WriteAscii(fs, "%PDF-1.4\n");
                fs.Write(new byte[] { (byte)'%', 0xE2, 0xE3, 0xCF, 0xD3, (byte)'\n' }, 0, 6);

                // Object 1: Catalog
                offsets[1] = fs.Position;
                WriteAscii(fs, "1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");

                // Object 2: Pages
                StringBuilder kids = new StringBuilder();
                for (int i = 0; i < pageCount; i++)
                {
                    if (i > 0) kids.Append(' ');
                    kids.Append(6 + i * 3).Append(" 0 R");
                }
                offsets[2] = fs.Position;
                WriteAscii(fs, string.Format(
                    CultureInfo.InvariantCulture,
                    "2 0 obj\n<< /Type /Pages /Kids [{0}] /Count {1} >>\nendobj\n",
                    kids,
                    pageCount));

                // Object 3: Info
                offsets[3] = fs.Position;
                string titleHex = EncodePdfUtf16BeHex(string.IsNullOrWhiteSpace(documentTitle) ? "QuanLyHocPhiSV" : documentTitle);
                string creationDate = DateTime.Now.ToString("yyyyMMddHHmmss", CultureInfo.InvariantCulture);
                WriteAscii(fs, string.Format(
                    CultureInfo.InvariantCulture,
                    "3 0 obj\n<< /Title {0} /Creator (QuanLyHocPhiSV) /Producer (QuanLyHocPhiSV PDF Writer) /CreationDate (D:{1}) >>\nendobj\n",
                    titleHex,
                    creationDate));

                string wStr = pageWidthPt.ToString("0.##", CultureInfo.InvariantCulture);
                string hStr = pageHeightPt.ToString("0.##", CultureInfo.InvariantCulture);

                // Các trang
                for (int i = 0; i < pageCount; i++)
                {
                    Bitmap bmp = pages[i];
                    int imgObj = 4 + i * 3;
                    int contentObj = 5 + i * 3;
                    int pageObj = 6 + i * 3;

                    byte[] compressedRgb = CompressBitmapRgbWithUpPredictor(bmp);

                    // Image XObject
                    offsets[imgObj] = fs.Position;
                    WriteAscii(fs, string.Format(
                        CultureInfo.InvariantCulture,
                        "{0} 0 obj\n<< /Type /XObject /Subtype /Image /Width {1} /Height {2} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /FlateDecode /DecodeParms << /Predictor 12 /Colors 3 /BitsPerComponent 8 /Columns {1} >> /Length {3} >>\nstream\n",
                        imgObj,
                        bmp.Width,
                        bmp.Height,
                        compressedRgb.Length));
                    fs.Write(compressedRgb, 0, compressedRgb.Length);
                    WriteAscii(fs, "\nendstream\nendobj\n");

                    // Content stream vẽ ảnh tràn đúng khổ A4
                    string contentCmd = string.Format(
                        CultureInfo.InvariantCulture,
                        "q\n{0} 0 0 {1} 0 0 cm\n/Im0 Do\nQ\n",
                        wStr,
                        hStr);
                    byte[] contentBytes = Encoding.ASCII.GetBytes(contentCmd);

                    offsets[contentObj] = fs.Position;
                    WriteAscii(fs, string.Format(
                        CultureInfo.InvariantCulture,
                        "{0} 0 obj\n<< /Length {1} >>\nstream\n",
                        contentObj,
                        contentBytes.Length));
                    fs.Write(contentBytes, 0, contentBytes.Length);
                    WriteAscii(fs, "endstream\nendobj\n");

                    // Page object
                    offsets[pageObj] = fs.Position;
                    WriteAscii(fs, string.Format(
                        CultureInfo.InvariantCulture,
                        "{0} 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {1} {2}] /Resources << /XObject << /Im0 {3} 0 R >> >> /Contents {4} 0 R >>\nendobj\n",
                        pageObj,
                        wStr,
                        hStr,
                        imgObj,
                        contentObj));
                }

                // Bảng xref
                long xrefOffset = fs.Position;
                WriteAscii(fs, string.Format(CultureInfo.InvariantCulture, "xref\n0 {0}\n", totalObjects + 1));
                WriteAscii(fs, "0000000000 65535 f \n");
                for (int id = 1; id <= totalObjects; id++)
                {
                    WriteAscii(fs, string.Format(CultureInfo.InvariantCulture, "{0:0000000000} 00000 n \n", offsets[id]));
                }

                // Trailer
                WriteAscii(fs, string.Format(
                    CultureInfo.InvariantCulture,
                    "trailer\n<< /Size {0} /Root 1 0 R /Info 3 0 R >>\nstartxref\n{1}\n%%EOF\n",
                    totalObjects + 1,
                    xrefOffset));
            }
        }

        private static byte[] CompressBitmapRgbWithUpPredictor(Bitmap source)
        {
            int width = source.Width;
            int height = source.Height;
            int rgbRowBytes = width * 3;
            byte[] prevRow = new byte[rgbRowBytes];
            byte[] curRow = new byte[rgbRowBytes];
            byte[] filteredRow = new byte[rgbRowBytes + 1];

            // Đảm bảo đúng định dạng 24bppRgb để trích xuất nhanh và không bị phụ thuộc pixel format gốc
            Bitmap rgbBmp = source.PixelFormat == PixelFormat.Format24bppRgb
                ? source
                : source.Clone(new Rectangle(0, 0, width, height), PixelFormat.Format24bppRgb);

            try
            {
                Rectangle lockRect = new Rectangle(0, 0, width, height);
                BitmapData bmpData = rgbBmp.LockBits(lockRect, ImageLockMode.ReadOnly, PixelFormat.Format24bppRgb);

                try
                {
                    int stride = bmpData.Stride;
                    byte[] rawBgrRow = new byte[Math.Abs(stride)];

                    using (MemoryStream zlibStream = new MemoryStream())
                    {
                        // Zlib header (CM=8 Deflate, CINFO=7 32KB window, FCHECK hợp lệ: 0x789C % 31 == 0)
                        zlibStream.WriteByte(0x78);
                        zlibStream.WriteByte(0x9C);

                        uint s1 = 1;
                        uint s2 = 0;

                        using (DeflateStream deflate = new DeflateStream(zlibStream, CompressionLevel.Optimal, true))
                        {
                            for (int y = 0; y < height; y++)
                            {
                                IntPtr rowPtr = IntPtr.Add(bmpData.Scan0, y * stride);
                                Marshal.Copy(rowPtr, rawBgrRow, 0, rgbRowBytes);

                                // Chuyển BGR (GDI+) sang RGB (PDF DeviceRGB)
                                for (int i = 0; i < rgbRowBytes; i += 3)
                                {
                                    curRow[i] = rawBgrRow[i + 2];
                                    curRow[i + 1] = rawBgrRow[i + 1];
                                    curRow[i + 2] = rawBgrRow[i];
                                }

                                // PNG Up filter (byte lọc = 2, khớp với /Predictor 12)
                                filteredRow[0] = 2;
                                for (int i = 0; i < rgbRowBytes; i++)
                                {
                                    filteredRow[i + 1] = unchecked((byte)(curRow[i] - prevRow[i]));
                                }

                                deflate.Write(filteredRow, 0, filteredRow.Length);
                                UpdateAdler32(filteredRow, 0, filteredRow.Length, ref s1, ref s2);

                                // Hoán đổi curRow <-> prevRow cho dòng kế tiếp
                                byte[] swap = prevRow;
                                prevRow = curRow;
                                curRow = swap;
                            }
                        }

                        // Adler-32 checksum (big-endian)
                        uint adler = (s2 << 16) | s1;
                        zlibStream.WriteByte((byte)((adler >> 24) & 0xFF));
                        zlibStream.WriteByte((byte)((adler >> 16) & 0xFF));
                        zlibStream.WriteByte((byte)((adler >> 8) & 0xFF));
                        zlibStream.WriteByte((byte)(adler & 0xFF));

                        return zlibStream.ToArray();
                    }
                }
                finally
                {
                    rgbBmp.UnlockBits(bmpData);
                }
            }
            finally
            {
                if (!ReferenceEquals(rgbBmp, source))
                {
                    rgbBmp.Dispose();
                }
            }
        }

        private static void UpdateAdler32(byte[] data, int offset, int length, ref uint s1, ref uint s2)
        {
            const uint modAdler = 65521;
            int idx = offset;
            int end = offset + length;

            while (idx < end)
            {
                int chunkEnd = Math.Min(end, idx + 5552);
                while (idx < chunkEnd)
                {
                    s1 += data[idx++];
                    s2 += s1;
                }
                s1 %= modAdler;
                s2 %= modAdler;
            }
        }

        private static string EncodePdfUtf16BeHex(string text)
        {
            byte[] bytes = Encoding.BigEndianUnicode.GetBytes(text ?? "");
            StringBuilder sb = new StringBuilder(bytes.Length * 2 + 6);
            sb.Append("<FEFF");
            for (int i = 0; i < bytes.Length; i++)
            {
                sb.Append(bytes[i].ToString("X2", CultureInfo.InvariantCulture));
            }
            sb.Append('>');
            return sb.ToString();
        }

        private static void WriteAscii(Stream stream, string text)
        {
            byte[] bytes = Encoding.ASCII.GetBytes(text);
            stream.Write(bytes, 0, bytes.Length);
        }
    }
}
