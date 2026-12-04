using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Reflection;

namespace QuanLyHocPhiSV.Reports
{
    /// <summary>
    /// Nạp và xử lý logo Trường Đại học Hàng hải Việt Nam (ảnh gốc, ảnh thu nhỏ, ảnh watermark mờ)
    /// dùng chung cho Form xem trước hóa đơn và các bộ xuất PDF, Word, Excel.
    /// </summary>
    public static class LogoTruongHelper
    {
        private const string ResourceName = "QuanLyHocPhiSV.Resources.LogoTruongDaiHocHangHai.png";
        private const string FileName = "LogoTruongDaiHocHangHai.png";

        private static readonly object SyncRoot = new object();
        private static byte[] _cachedBytes;
        private static bool _daThuNap;

        public static byte[] LayDuLieuAnhGoc()
        {
            if (_daThuNap)
            {
                return _cachedBytes;
            }

            lock (SyncRoot)
            {
                if (_daThuNap)
                {
                    return _cachedBytes;
                }

                _cachedBytes = NapTuEmbeddedResource() ?? NapTuThuMucUngDung();
                _daThuNap = true;
                return _cachedBytes;
            }
        }

        /// <summary>
        /// Tạo mới một đối tượng Bitmap logo gốc (người gọi chịu trách nhiệm Dispose).
        /// Trả về null nếu không tìm thấy tài nguyên ảnh.
        /// </summary>
        public static Bitmap TaoBitmapLogoGoc()
        {
            byte[] bytes = LayDuLieuAnhGoc();
            if (bytes == null || bytes.Length == 0)
            {
                return null;
            }

            using (MemoryStream ms = new MemoryStream(bytes, false))
            using (Image img = Image.FromStream(ms))
            {
                return new Bitmap(img);
            }
        }

        /// <summary>
        /// Tạo Bitmap logo thu nhỏ chất lượng cao (vuông hoặc giữ đúng tỷ lệ) để nhúng gọn nhẹ vào Word/Excel.
        /// </summary>
        public static Bitmap TaoBitmapLogoThuNho(int maxSizePx)
        {
            using (Bitmap src = TaoBitmapLogoGoc())
            {
                if (src == null)
                {
                    return null;
                }

                int targetSize = Math.Max(32, maxSizePx);
                double scale = Math.Min((double)targetSize / src.Width, (double)targetSize / src.Height);
                int w = Math.Max(1, (int)Math.Round(src.Width * scale));
                int h = Math.Max(1, (int)Math.Round(src.Height * scale));

                Bitmap dst = new Bitmap(w, h, PixelFormat.Format32bppArgb);
                dst.SetResolution(96f, 96f);
                using (Graphics g = Graphics.FromImage(dst))
                {
                    g.Clear(Color.Transparent);
                    g.CompositingQuality = CompositingQuality.HighQuality;
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.SmoothingMode = SmoothingMode.HighQuality;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    g.DrawImage(src, new Rectangle(0, 0, w, h));
                }

                return dst;
            }
        }

        /// <summary>
        /// Tạo Bitmap logo làm mờ nền trong suốt (alpha = opacity, VD: 0.10f) dùng làm watermark cho Word.
        /// </summary>
        public static Bitmap TaoBitmapWatermark(int targetSizePx, float opacity = 0.11f)
        {
            using (Bitmap src = TaoBitmapLogoGoc())
            {
                if (src == null)
                {
                    return null;
                }

                float alpha = Math.Max(0.02f, Math.Min(1.0f, opacity));
                int size = Math.Max(64, targetSizePx);
                double scale = Math.Min((double)size / src.Width, (double)size / src.Height);
                int w = Math.Max(1, (int)Math.Round(src.Width * scale));
                int h = Math.Max(1, (int)Math.Round(src.Height * scale));

                Bitmap dst = new Bitmap(w, h, PixelFormat.Format32bppArgb);
                dst.SetResolution(96f, 96f);
                using (Graphics g = Graphics.FromImage(dst))
                using (ImageAttributes attrs = TaoImageAttributesDoMo(alpha))
                {
                    g.Clear(Color.Transparent);
                    g.CompositingQuality = CompositingQuality.HighQuality;
                    g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                    g.SmoothingMode = SmoothingMode.HighQuality;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    g.DrawImage(
                        src,
                        new Rectangle(0, 0, w, h),
                        0,
                        0,
                        src.Width,
                        src.Height,
                        GraphicsUnit.Pixel,
                        attrs);
                }

                return dst;
            }
        }

        /// <summary>
        /// Vẽ logo mờ (watermark) căn giữa trong vùng targetBounds lên Graphics (dùng cho xuất PDF).
        /// </summary>
        public static void VeWatermarkLenGraphics(Graphics g, RectangleF targetBounds, float sizeRatio = 0.56f, float opacity = 0.10f)
        {
            if (g == null || targetBounds.Width <= 0 || targetBounds.Height <= 0)
            {
                return;
            }

            using (Bitmap logo = TaoBitmapLogoGoc())
            {
                if (logo == null)
                {
                    return;
                }

                float maxDim = Math.Min(targetBounds.Width, targetBounds.Height) * sizeRatio;
                float aspect = (float)logo.Width / logo.Height;
                float drawW = maxDim;
                float drawH = drawW / aspect;
                if (drawH > maxDim)
                {
                    drawH = maxDim;
                    drawW = drawH * aspect;
                }

                float x = targetBounds.Left + (targetBounds.Width - drawW) / 2f;
                float y = targetBounds.Top + (targetBounds.Height - drawH) / 2f;

                using (ImageAttributes attrs = TaoImageAttributesDoMo(opacity))
                {
                    g.DrawImage(
                        logo,
                        new PointF[]
                        {
                            new PointF(x, y),
                            new PointF(x + drawW, y),
                            new PointF(x, y + drawH)
                        },
                        new RectangleF(0, 0, logo.Width, logo.Height),
                        GraphicsUnit.Pixel,
                        attrs);
                }
            }
        }

        private static ImageAttributes TaoImageAttributesDoMo(float opacity)
        {
            float alpha = Math.Max(0.02f, Math.Min(1.0f, opacity));
            ColorMatrix matrix = new ColorMatrix
            {
                Matrix00 = 1f,
                Matrix11 = 1f,
                Matrix22 = 1f,
                Matrix33 = alpha,
                Matrix44 = 1f
            };

            ImageAttributes attrs = new ImageAttributes();
            attrs.SetColorMatrix(matrix, ColorMatrixFlag.Default, ColorAdjustType.Bitmap);
            return attrs;
        }

        private static byte[] NapTuEmbeddedResource()
        {
            try
            {
                Assembly asm = typeof(LogoTruongHelper).Assembly;
                using (Stream stream = asm.GetManifestResourceStream(ResourceName))
                {
                    if (stream == null)
                    {
                        return null;
                    }

                    using (MemoryStream ms = new MemoryStream())
                    {
                        stream.CopyTo(ms);
                        return ms.ToArray();
                    }
                }
            }
            catch
            {
                return null;
            }
        }

        private static byte[] NapTuThuMucUngDung()
        {
            try
            {
                string baseDir = AppDomain.CurrentDomain.BaseDirectory;
                string[] candidates =
                {
                    Path.Combine(baseDir, FileName),
                    Path.Combine(baseDir, "Resources", FileName),
                    Path.GetFullPath(Path.Combine(baseDir, "..", "..", "Resources", FileName)),
                    Path.GetFullPath(Path.Combine(baseDir, "..", "..", "..", "..", FileName))
                };

                foreach (string path in candidates)
                {
                    if (File.Exists(path))
                    {
                        return File.ReadAllBytes(path);
                    }
                }
            }
            catch
            {
                // Bỏ qua lỗi đọc file dự phòng
            }

            return null;
        }
    }
}
