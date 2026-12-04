using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.IO;
using System.Windows.Forms;
using QuanLyHocPhiSV.DataAccess;

namespace QuanLyHocPhiSV.Reports
{
    public class DongChiTietHoaDon
    {
        public int STT { get; set; }
        public string NoiDung { get; set; }
        public string SoLuongHienThi { get; set; }
        public decimal DonGia { get; set; }
        public decimal ThanhTien { get; set; }
    }

    public class HoaDonPrinter
    {
        public const string TenDonVi = "TRƯỜNG ĐẠI HỌC HÀNG HẢI VIỆT NAM";
        public const string DiaChiDonVi = "Địa chỉ: 484 Lạch Tray, P. Lê Chân, TP. Hải Phòng, Việt Nam";
        public const string DienThoaiDonVi = "Điện thoại: 02253735931";
        public const string WebsiteDonVi = "Website: https://www.vimaru.edu.vn";

        private const int PageWidthHundredths = 827;
        private const int PageHeightHundredths = 1169;
        private const float RenderScale = 2.0f; // 200 DPI sắc nét, không dùng máy in

        private readonly ThongTinHocPhiHocKy _duLieu;
        private readonly List<DongChiTietHoaDon> _danhSachDong;
        private int _currentRowIndex;
        private bool _daVeTongHopVaChuKy;
        private DateTime _thoiGianXuat;
        private int _soTrangHienTai;

        public HoaDonPrinter(ThongTinHocPhiHocKy duLieu)
        {
            if (duLieu == null)
            {
                throw new ArgumentNullException("duLieu");
            }

            _duLieu = duLieu;
            _danhSachDong = TaoDanhSachDongHoaDon(duLieu);
        }

        /// <summary>
        /// Nguồn dữ liệu dùng chung cho FormHoaDon và các định dạng xuất file (PDF/XLSX/DOCX):
        /// 1 dòng Học phí tín chỉ + các dòng phụ phí theo ChiTietHoaDon.
        /// </summary>
        public static List<DongChiTietHoaDon> TaoDanhSachDongHoaDon(ThongTinHocPhiHocKy duLieu)
        {
            List<DongChiTietHoaDon> rows = new List<DongChiTietHoaDon>();
            if (duLieu == null || !duLieu.CoHoaDon)
            {
                return rows;
            }

            int stt = 1;
            rows.Add(new DongChiTietHoaDon
            {
                STT = stt++,
                NoiDung = "Học phí tín chỉ",
                SoLuongHienThi = string.Format("{0} TC", duLieu.TongTinChi),
                DonGia = duLieu.DonGiaTinChi,
                ThanhTien = duLieu.TongHocPhi
            });

            if (duLieu.DanhSachPhuPhi != null)
            {
                foreach (ChiTietPhuPhiItem phi in duLieu.DanhSachPhuPhi)
                {
                    string nhanLoai = phi.BatBuoc ? "Bắt buộc" : "Tùy chọn";
                    rows.Add(new DongChiTietHoaDon
                    {
                        STT = stt++,
                        NoiDung = string.Format("{0} ({1})", phi.TenPhuPhi, nhanLoai),
                        SoLuongHienThi = phi.SoLuong.ToString(),
                        DonGia = phi.DonGia,
                        ThanhTien = phi.ThanhTien
                    });
                }
            }

            return rows;
        }

        public static bool DaThanhToan(ThongTinHocPhiHocKy duLieu)
        {
            return duLieu != null
                && string.Equals((duLieu.TrangThai ?? "").Trim(), "Đã thanh toán", StringComparison.OrdinalIgnoreCase);
        }

        public static DateTime LayNgayHienThiHoaDon(ThongTinHocPhiHocKy duLieu)
        {
            if (duLieu == null)
            {
                return DateTime.Today;
            }

            if (duLieu.NgayThanhToan.HasValue)
            {
                return duLieu.NgayThanhToan.Value;
            }

            if (duLieu.NgayLapHoaDon.HasValue)
            {
                return duLieu.NgayLapHoaDon.Value;
            }

            return DateTime.Today;
        }

        public static string DinhDangNgayThangNam(DateTime ngay)
        {
            return string.Format("Ngày {0:00} tháng {1:00} năm {2:0000}", ngay.Day, ngay.Month, ngay.Year);
        }

        public static bool XuatFilePDF(ThongTinHocPhiHocKy duLieu, IWin32Window owner)
        {
            if (!KiemTraHopLe(duLieu, owner))
            {
                return false;
            }

            string tenFileMacDinh = TaoTenFileAnToan(
                string.Format("HoaDon_{0}_{1}_{2}.pdf",
                    string.IsNullOrWhiteSpace(duLieu.MaHoaDon) ? "HocPhi" : duLieu.MaHoaDon,
                    duLieu.SinhVien.MaSV,
                    duLieu.MaHocKy));

            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Xuất hóa đơn học phí ra file PDF";
                sfd.Filter = "Tệp PDF (*.pdf)|*.pdf";
                sfd.DefaultExt = "pdf";
                sfd.AddExtension = true;
                sfd.OverwritePrompt = true;
                sfd.FileName = tenFileMacDinh;

                if (sfd.ShowDialog(owner) != DialogResult.OK)
                {
                    return false;
                }

                string duongDan = sfd.FileName;
                try
                {
                    GhiFilePDF(duLieu, duongDan);

                    DialogResult moFile = MessageBox.Show(
                        owner,
                        "Xuất hóa đơn PDF thành công!\n\nĐường dẫn: " + duongDan + "\n\nBạn có muốn mở tệp PDF ngay bây giờ không?",
                        "Xuất PDF thành công",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Information);

                    if (moFile == DialogResult.Yes)
                    {
                        Process.Start(new ProcessStartInfo
                        {
                            FileName = duongDan,
                            UseShellExecute = true
                        });
                    }

                    return true;
                }
                catch (IOException ioEx)
                {
                    MessageBox.Show(
                        owner,
                        "Tệp PDF đang được mở bởi chương trình khác hoặc không thể ghi đè.\nVui lòng đóng tệp và thử lại.\n\nChi tiết: " + ioEx.Message,
                        "Lỗi ghi tệp PDF",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                    return false;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(
                        owner,
                        "Lỗi khi xuất hóa đơn PDF.\n\nChi tiết: " + ex.Message,
                        "Lỗi xuất PDF",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                    return false;
                }
            }
        }

        public static void GhiFilePDF(ThongTinHocPhiHocKy duLieu, string filePath)
        {
            if (duLieu == null || !duLieu.CoHoaDon)
            {
                throw new InvalidOperationException("Chưa có dữ liệu hóa đơn hợp lệ để xuất PDF.");
            }

            HoaDonPrinter renderer = new HoaDonPrinter(duLieu);
            List<Bitmap> pages = renderer.RenderTatCaTrang();
            try
            {
                string title = string.Format("Hóa đơn thu học phí - {0} - {1}", duLieu.MaHoaDon, duLieu.SinhVien.MaSV);
                PdfDocumentWriter.SavePagesToPdf(filePath, pages, false, title);
            }
            finally
            {
                foreach (Bitmap bmp in pages)
                {
                    bmp.Dispose();
                }
            }
        }

        private List<Bitmap> RenderTatCaTrang()
        {
            _currentRowIndex = 0;
            _daVeTongHopVaChuKy = false;
            _thoiGianXuat = DateTime.Now;
            _soTrangHienTai = 0;

            List<Bitmap> pages = new List<Bitmap>();
            int bmpW = (int)Math.Round(PageWidthHundredths * RenderScale);
            int bmpH = (int)Math.Round(PageHeightHundredths * RenderScale);
            Rectangle marginBounds = new Rectangle(45, 40, PageWidthHundredths - 90, PageHeightHundredths - 80);

            bool hasMore = true;
            int maxPages = 100;

            try
            {
                while (hasMore && pages.Count < maxPages)
                {
                    Bitmap pageBmp = new Bitmap(bmpW, bmpH, PixelFormat.Format24bppRgb);
                    // Giữ DPI logic = 100 để khớp hệ tọa độ 1/100 inch và dùng ScaleTransform(RenderScale) phóng nét 200 DPI đồng đều cho cả chữ lẫn khung
                    pageBmp.SetResolution(100f, 100f);
                    using (Graphics g = Graphics.FromImage(pageBmp))
                    {
                        g.Clear(Color.White);
                        g.ScaleTransform(RenderScale, RenderScale);
                        g.SmoothingMode = SmoothingMode.AntiAlias;
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                        g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;

                        hasMore = VeMotTrang(g, marginBounds);
                    }
                    pages.Add(pageBmp);
                }

                return pages;
            }
            catch
            {
                foreach (Bitmap bmp in pages)
                {
                    bmp.Dispose();
                }
                throw;
            }
        }

        private static bool KiemTraHopLe(ThongTinHocPhiHocKy duLieu, IWin32Window owner)
        {
            if (duLieu == null || !duLieu.CoHoaDon)
            {
                MessageBox.Show(
                    owner,
                    "Học kỳ này chưa có hóa đơn để xuất file.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return false;
            }

            return true;
        }

        internal static string TaoTenFileAnToan(string fileName)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                fileName = fileName.Replace(c, '_');
            }
            return fileName;
        }

        private bool VeMotTrang(Graphics g, Rectangle margin)
        {
            _soTrangHienTai++;

            int outerPad = 14;
            Rectangle inner = new Rectangle(
                margin.Left + outerPad,
                margin.Top + outerPad,
                margin.Width - outerPad * 2,
                margin.Height - outerPad * 2);

            Color mauKhungNgoai = Color.FromArgb(153, 180, 209);
            Color mauNenHeaderBang = Color.FromArgb(205, 232, 240, 250);
            Color mauNenBangChu = Color.FromArgb(205, 215, 228, 242);
            Color mauChuChinh = Color.FromArgb(20, 35, 65);

            // Khung viền ngoài giống phong cách FormHoaDon
            using (Pen penKhungNgoai = new Pen(mauKhungNgoai, 6f))
            using (Pen penKhungTrong = new Pen(Color.FromArgb(90, 120, 155), 1f))
            {
                g.DrawRectangle(penKhungNgoai, margin);
                g.DrawRectangle(penKhungTrong, inner.Left - 6, inner.Top - 6, inner.Width + 12, inner.Height + 12);
            }

            // Logo mờ làm nền (watermark) đằng sau nội dung hóa đơn
            LogoTruongHelper.VeWatermarkLenGraphics(
                g,
                new RectangleF(inner.Left, inner.Top + 80f, inner.Width, inner.Height - 100f),
                0.56f,
                0.10f);

            using (Font fTenTruong = new Font("Times New Roman", 11.5f, FontStyle.Bold))
            using (Font fDonViInfo = new Font("Times New Roman", 9.5f, FontStyle.Regular))
            using (Font fMetaBold = new Font("Times New Roman", 9.5f, FontStyle.Bold))
            using (Font fTieuDe = new Font("Times New Roman", 16f, FontStyle.Bold))
            using (Font fNgayThang = new Font("Times New Roman", 10.5f, FontStyle.Italic))
            using (Font fLabelBold = new Font("Times New Roman", 10f, FontStyle.Bold))
            using (Font fValue = new Font("Times New Roman", 10f, FontStyle.Regular))
            using (Font fTableHeader = new Font("Times New Roman", 10f, FontStyle.Bold))
            using (Font fTableCell = new Font("Times New Roman", 10f, FontStyle.Regular))
            using (Font fSummaryBold = new Font("Times New Roman", 10.5f, FontStyle.Bold))
            using (Font fBangChu = new Font("Times New Roman", 10f, FontStyle.Bold | FontStyle.Italic))
            using (Font fSignTitle = new Font("Times New Roman", 10.5f, FontStyle.Bold))
            using (Font fSignNote = new Font("Times New Roman", 9.5f, FontStyle.Italic))
            using (Font fStampTitle = new Font("Times New Roman", 10.5f, FontStyle.Bold))
            using (Font fStampText = new Font("Times New Roman", 9f, FontStyle.Regular))
            using (Brush brBlack = new SolidBrush(Color.Black))
            using (Brush brDarkBlue = new SolidBrush(mauChuChinh))
            using (Brush brHeaderBg = new SolidBrush(mauNenHeaderBang))
            using (Brush brBangChuBg = new SolidBrush(mauNenBangChu))
            using (Pen penLine = new Pen(Color.FromArgb(40, 40, 40), 1.2f))
            using (Pen penBorder = new Pen(Color.FromArgb(110, 110, 110), 0.9f))
            using (StringFormat sfCenter = new StringFormat { Alignment = StringAlignment.Center })
            using (StringFormat sfLeftMid = new StringFormat { Alignment = StringAlignment.Near, LineAlignment = StringAlignment.Center })
            {
                float y = inner.Top + 6;
                float left = inner.Left + 8;
                float width = inner.Width - 16;

                // 1. Phần đầu trang (chỉ vẽ đầy đủ ở trang đầu tiên)
                if (_currentRowIndex == 0)
                {
                    float metaBoxWidth = 195f;
                    float textLeft = left;
                    float donViWidth = width - metaBoxWidth - 10f;

                    using (Bitmap logo = LogoTruongHelper.TaoBitmapLogoGoc())
                    {
                        if (logo != null)
                        {
                            float logoSize = 68f;
                            g.DrawImage(logo, new RectangleF(left, y + 3f, logoSize, logoSize));
                            textLeft = left + logoSize + 10f;
                            donViWidth = width - metaBoxWidth - 10f - (logoSize + 10f);
                        }
                    }

                    g.DrawString(TenDonVi, fTenTruong, brDarkBlue, new RectangleF(textLeft, y, donViWidth, 22));
                    g.DrawString(DiaChiDonVi, fDonViInfo, brBlack, new RectangleF(textLeft, y + 22, donViWidth, 18));
                    g.DrawString(DienThoaiDonVi, fDonViInfo, brBlack, new RectangleF(textLeft, y + 40, donViWidth, 18));
                    g.DrawString(WebsiteDonVi, fDonViInfo, brBlack, new RectangleF(textLeft, y + 58, donViWidth, 18));

                    // Hộp mã hóa đơn & ngày lập bên phải
                    RectangleF metaRect = new RectangleF(left + width - metaBoxWidth, y, metaBoxWidth, 72);
                    g.DrawRectangle(penBorder, metaRect.X, metaRect.Y, metaRect.Width, metaRect.Height);
                    string ngayLapText = _duLieu.NgayLapHoaDon.HasValue
                        ? _duLieu.NgayLapHoaDon.Value.ToString("dd/MM/yyyy")
                        : DateTime.Today.ToString("dd/MM/yyyy");

                    g.DrawString("Mã hóa đơn:", fDonViInfo, brBlack, metaRect.X + 8, metaRect.Y + 8);
                    g.DrawString(string.IsNullOrWhiteSpace(_duLieu.MaHoaDon) ? "---" : _duLieu.MaHoaDon, fMetaBold, brDarkBlue, metaRect.X + 82, metaRect.Y + 8);
                    g.DrawString("Ngày lập:", fDonViInfo, brBlack, metaRect.X + 8, metaRect.Y + 29);
                    g.DrawString(ngayLapText, fDonViInfo, brBlack, metaRect.X + 82, metaRect.Y + 29);
                    g.DrawString("Ký hiệu:", fDonViInfo, brBlack, metaRect.X + 8, metaRect.Y + 50);
                    g.DrawString(_duLieu.MaHocKy, fDonViInfo, brBlack, metaRect.X + 82, metaRect.Y + 50);

                    y += 84;
                    g.DrawLine(penLine, left, y, left + width, y);
                    y += 14;

                    // Tiêu đề hóa đơn
                    g.DrawString("HÓA ĐƠN THU HỌC PHÍ", fTieuDe, brDarkBlue, new RectangleF(left, y, width, 28), sfCenter);
                    y += 28;
                    g.DrawString(DinhDangNgayThangNam(LayNgayHienThiHoaDon(_duLieu)), fNgayThang, brBlack, new RectangleF(left, y, width, 20), sfCenter);
                    y += 30;

                    // 2. Thông tin sinh viên (2 cột cân đối)
                    float col1X = left;
                    float col1LabelW = 92f;
                    float col1ValX = col1X + col1LabelW + 10f;
                    float col1ValW = 215f;

                    float col2X = left + 335f;
                    float col2LabelW = 95f;
                    float col2ValX = col2X + col2LabelW + 10f;
                    float col2ValW = width - (col2ValX - left);

                    string tenHocKy = string.IsNullOrWhiteSpace(_duLieu.TenHocKy)
                        ? ("Học kỳ " + _duLieu.SoHocKy)
                        : _duLieu.TenHocKy;
                    string namHoc = string.IsNullOrWhiteSpace(_duLieu.NamHoc) ? "---" : _duLieu.NamHoc;

                    VeDongThongTin(g, fLabelBold, fValue, brBlack, col1X, col1LabelW, col1ValX, col1ValW, y, "Mã sinh viên", _duLieu.SinhVien.MaSV);
                    VeDongThongTin(g, fLabelBold, fValue, brBlack, col2X, col2LabelW, col2ValX, col2ValW, y, "Học kỳ", tenHocKy);
                    y += 22;

                    VeDongThongTin(g, fLabelBold, fValue, brBlack, col1X, col1LabelW, col1ValX, col1ValW, y, "Họ và tên", _duLieu.SinhVien.HoTen);
                    VeDongThongTin(g, fLabelBold, fValue, brBlack, col2X, col2LabelW, col2ValX, col2ValW, y, "Năm học", namHoc);
                    y += 22;

                    VeDongThongTin(g, fLabelBold, fValue, brBlack, col1X, col1LabelW, col1ValX, col1ValW, y, "Giới tính", _duLieu.SinhVien.GioiTinh);
                    VeDongThongTin(g, fLabelBold, fValue, brBlack, col2X, col2LabelW, col2ValX, col2ValW, y, "Khoa", _duLieu.SinhVien.Khoa);
                    y += 22;

                    VeDongThongTin(g, fLabelBold, fValue, brBlack, col1X, col1LabelW, col1ValX, col1ValW, y, "Ngày sinh", _duLieu.SinhVien.NgaySinh);
                    VeDongThongTin(g, fLabelBold, fValue, brBlack, col2X, col2LabelW, col2ValX, col2ValW, y, "Ngành", _duLieu.SinhVien.Nganh);
                    y += 22;

                    VeDongThongTin(g, fLabelBold, fValue, brBlack, col1X, col1LabelW, col1ValX, col1ValW, y, "Lớp", _duLieu.SinhVien.Lop);
                    VeDongThongTin(g, fLabelBold, fValue, brBlack, col2X, col2LabelW, col2ValX, col2ValW, y, "Chuyên ngành", _duLieu.SinhVien.ChuyenNganh);
                    y += 32;
                }
                else
                {
                    g.DrawString(
                        string.Format("HÓA ĐƠN THU HỌC PHÍ - {0} (Tiếp theo)", _duLieu.MaHoaDon),
                        fLabelBold,
                        brDarkBlue,
                        left,
                        y);
                    y += 28;
                }

                // 3. Bảng chi tiết khoản thu (5 cột)
                float[] colWidths = { 46f, width - 46f - 82f - 115f - 134f, 82f, 115f, 134f };
                string[] headers = { "STT", "Nội dung khoản thu", "Số lượng", "Đơn giá (VNĐ)", "Thành tiền (VNĐ)" };

                float headerH = 30f;
                VeHangBang(g, left, y, colWidths, headerH, headers, fTableHeader, brDarkBlue, brHeaderBg, penBorder, true);
                y += headerH;

                float bottomLimit = inner.Bottom - 44;
                while (_currentRowIndex < _danhSachDong.Count)
                {
                    DongChiTietHoaDon item = _danhSachDong[_currentRowIndex];
                    string[] cellValues =
                    {
                        item.STT.ToString(),
                        item.NoiDung,
                        item.SoLuongHienThi,
                        string.Format("{0:N0}", item.DonGia),
                        string.Format("{0:N0}", item.ThanhTien)
                    };

                    SizeF noiDungSize = g.MeasureString(item.NoiDung, fTableCell, (int)(colWidths[1] - 10));
                    float rowH = Math.Max(26f, noiDungSize.Height + 10f);

                    if (y + rowH > bottomLimit)
                    {
                        VeChanTrangNgayXuat(g, left, width, inner.Bottom - 20f);
                        return true;
                    }

                    VeHangBang(g, left, y, colWidths, rowH, cellValues, fTableCell, brBlack, null, penBorder, false);
                    y += rowH;
                    _currentRowIndex++;
                }

                // 4. Phần tổng hợp & chữ ký (nếu không đủ chỗ trên trang hiện tại thì sang trang mới)
                float chieuCaoTongHopVaChuKy = 315f;
                if (!_daVeTongHopVaChuKy && y + chieuCaoTongHopVaChuKy > bottomLimit)
                {
                    VeChanTrangNgayXuat(g, left, width, inner.Bottom - 20f);
                    return true;
                }

                if (!_daVeTongHopVaChuKy)
                {
                    y += 6f;

                    VeDongTongHop(g, left, y, width, 28f, "Tổng học phí & phụ phí:", string.Format("{0:N0} đ", _duLieu.TongPhaiThu), fValue, fSummaryBold, brBlack, null, penBorder);
                    y += 28f;

                    VeDongTongHop(g, left, y, width, 28f, "Tổng tiền thanh toán:", string.Format("{0:N0} đ", _duLieu.TongPhaiThu), fSummaryBold, fSummaryBold, brDarkBlue, null, penBorder);
                    y += 28f;

                    string chuoiBangChu = "Số tiền phải thu (viết bằng chữ): " + TienBangChuHelper.ChuyenSangChu(_duLieu.TongPhaiThu);
                    SizeF chuSize = g.MeasureString(chuoiBangChu, fBangChu, (int)(width - 16));
                    float bangChuH = Math.Max(32f, chuSize.Height + 12f);
                    RectangleF bangChuRect = new RectangleF(left, y, width, bangChuH);
                    g.FillRectangle(brBangChuBg, bangChuRect);
                    g.DrawRectangle(penBorder, bangChuRect.X, bangChuRect.Y, bangChuRect.Width, bangChuRect.Height);

                    g.DrawString(chuoiBangChu, fBangChu, brDarkBlue, new RectangleF(left + 8, y, width - 16, bangChuH), sfLeftMid);
                    y += bangChuH + 24f;

                    // 5. Khu vực chữ ký & Khung xác nhận thanh toán
                    float leftSignX = left + 20f;
                    float leftSignW = 240f;
                    float rightSignX = left + width - 290f;
                    float rightSignW = 280f;

                    g.DrawString("Người nộp tiền", fSignTitle, brBlack, new RectangleF(leftSignX, y, leftSignW, 20), sfCenter);
                    g.DrawString("(Ký, ghi rõ họ và tên)", fSignNote, brBlack, new RectangleF(leftSignX, y + 20, leftSignW, 18), sfCenter);
                    g.DrawString(_duLieu.SinhVien.HoTen, fLabelBold, brBlack, new RectangleF(leftSignX, y + 120, leftSignW, 22), sfCenter);

                    g.DrawString("Người lập hóa đơn", fSignTitle, brBlack, new RectangleF(rightSignX, y, rightSignW, 20), sfCenter);
                    g.DrawString("(Ký, ghi rõ họ và tên)", fSignNote, brBlack, new RectangleF(rightSignX, y + 20, rightSignW, 18), sfCenter);

                    bool daTT = DaThanhToan(_duLieu);
                    Color mauTrangThai = daTT ? Color.FromArgb(20, 125, 65) : Color.FromArgb(190, 65, 35);
                    Color mauNenStamp = daTT ? Color.FromArgb(240, 252, 245) : Color.FromArgb(255, 246, 242);

                    RectangleF stampRect = new RectangleF(rightSignX, y + 46, rightSignW, 108);
                    using (Brush brStampBg = new SolidBrush(mauNenStamp))
                    using (Brush brStampTitle = new SolidBrush(mauTrangThai))
                    using (Pen penStamp = new Pen(mauTrangThai, 1.5f))
                    {
                        g.FillRectangle(brStampBg, stampRect);
                        g.DrawRectangle(penStamp, stampRect.X, stampRect.Y, stampRect.Width, stampRect.Height);

                        string tieuDeStamp = daTT ? "ĐÃ THANH TOÁN" : "CHƯA THANH TOÁN";
                        g.DrawString(tieuDeStamp, fStampTitle, brStampTitle, new RectangleF(stampRect.X, stampRect.Y + 8, stampRect.Width, 20), sfCenter);

                        string maGD = string.IsNullOrWhiteSpace(_duLieu.MaThanhToan) ? "---" : _duLieu.MaThanhToan;
                        string ngayTT = string.IsNullOrWhiteSpace(_duLieu.NgayDong) ? "Chưa thanh toán" : _duLieu.NgayDong;
                        string soTienTT = daTT
                            ? string.Format("{0:N0} đ", _duLieu.SoTienDaThanhToan > 0m ? _duLieu.SoTienDaThanhToan : _duLieu.TongPhaiThu)
                            : "0 đ";
                        string phuongThuc = string.IsNullOrWhiteSpace(_duLieu.PhuongThucThanhToan) ? "Chưa thanh toán" : _duLieu.PhuongThucThanhToan;

                        float sy = stampRect.Y + 32;
                        float sx = stampRect.X + 10;
                        float sw = stampRect.Width - 20;
                        g.DrawString("Mã giao dịch: " + maGD, fStampText, brBlack, new RectangleF(sx, sy, sw, 17));
                        g.DrawString("Ngày thanh toán: " + ngayTT, fStampText, brBlack, new RectangleF(sx, sy + 18, sw, 17));
                        g.DrawString("Số tiền thanh toán: " + soTienTT, fStampText, brBlack, new RectangleF(sx, sy + 36, sw, 17));
                        g.DrawString("Phương thức TT: " + phuongThuc, fStampText, brBlack, new RectangleF(sx, sy + 54, sw, 17));
                    }

                    _daVeTongHopVaChuKy = true;
                }

                VeChanTrangNgayXuat(g, left, width, inner.Bottom - 20f);
            }

            return false;
        }

        private void VeChanTrangNgayXuat(Graphics g, float left, float width, float yFooter)
        {
            using (Pen penFooter = new Pen(Color.FromArgb(200, 208, 220), 0.8f))
            using (Font fFooter = new Font("Times New Roman", 8.5f, FontStyle.Italic))
            using (Brush brFooter = new SolidBrush(Color.FromArgb(90, 95, 105)))
            using (StringFormat sfRight = new StringFormat { Alignment = StringAlignment.Far })
            {
                g.DrawLine(penFooter, left, yFooter - 5f, left + width, yFooter - 5f);
                g.DrawString(
                    string.Format("Ngày xuất: {0:dd/MM/yyyy HH:mm}", _thoiGianXuat),
                    fFooter,
                    brFooter,
                    left,
                    yFooter);

                g.DrawString(
                    string.Format("Trang {0}", _soTrangHienTai),
                    fFooter,
                    brFooter,
                    new RectangleF(left, yFooter, width, 16f),
                    sfRight);
            }
        }

        private static void VeDongThongTin(
            Graphics g,
            Font fLabel,
            Font fValue,
            Brush brush,
            float x,
            float labelW,
            float valX,
            float valW,
            float y,
            string nhan,
            string giaTri)
        {
            g.DrawString(nhan, fLabel, brush, x, y);
            g.DrawString(":", fLabel, brush, x + labelW, y);
            using (StringFormat sf = new StringFormat { Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap })
            {
                g.DrawString(string.IsNullOrWhiteSpace(giaTri) ? "---" : giaTri, fValue, brush, new RectangleF(valX, y, valW, 20), sf);
            }
        }

        private static void VeHangBang(
            Graphics g,
            float x,
            float y,
            float[] colWidths,
            float height,
            string[] values,
            Font font,
            Brush textBrush,
            Brush fillBrush,
            Pen borderPen,
            bool isHeader)
        {
            float currentX = x;
            for (int i = 0; i < colWidths.Length; i++)
            {
                RectangleF rect = new RectangleF(currentX, y, colWidths[i], height);
                if (fillBrush != null)
                {
                    g.FillRectangle(fillBrush, rect);
                }
                g.DrawRectangle(borderPen, rect.X, rect.Y, rect.Width, rect.Height);

                using (StringFormat sf = new StringFormat { LineAlignment = StringAlignment.Center })
                {
                    if (isHeader || i == 0 || i == 2)
                    {
                        sf.Alignment = StringAlignment.Center;
                    }
                    else if (i == 3 || i == 4)
                    {
                        sf.Alignment = StringAlignment.Far;
                    }
                    else
                    {
                        sf.Alignment = StringAlignment.Near;
                    }

                    RectangleF textRect = new RectangleF(rect.X + 5, rect.Y + 2, rect.Width - 10, rect.Height - 4);
                    g.DrawString(values[i] ?? "", font, textBrush, textRect, sf);
                }
                currentX += colWidths[i];
            }
        }

        private static void VeDongTongHop(
            Graphics g,
            float x,
            float y,
            float width,
            float height,
            string nhan,
            string giaTri,
            Font fontLabel,
            Font fontValue,
            Brush textBrush,
            Brush fillBrush,
            Pen borderPen)
        {
            RectangleF rect = new RectangleF(x, y, width, height);
            if (fillBrush != null)
            {
                g.FillRectangle(fillBrush, rect);
            }
            g.DrawRectangle(borderPen, rect.X, rect.Y, rect.Width, rect.Height);

            float valueW = 145f;
            float labelW = width - valueW - 16f;

            using (StringFormat sfRight = new StringFormat { Alignment = StringAlignment.Far, LineAlignment = StringAlignment.Center })
            {
                g.DrawString(nhan, fontLabel, textBrush, new RectangleF(x + 8, y, labelW, height), sfRight);
                g.DrawString(giaTri, fontValue, textBrush, new RectangleF(x + width - valueW - 8, y, valueW, height), sfRight);
            }
        }
    }
}
