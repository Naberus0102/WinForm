using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.IO;
using System.Windows.Forms;

namespace QuanLyHocPhiSV.Reports
{
    public class ThongKePrinter
    {
        public const string TenDonVi = "TRƯỜNG ĐẠI HỌC HÀNG HẢI VIỆT NAM";
        public const string DiaChiDonVi = "Địa chỉ: 484 Lạch Tray, P. Lê Chân, TP. Hải Phòng, Việt Nam";
        public const string LienHeDonVi = "Điện thoại: 02253735931  |  Website: https://www.vimaru.edu.vn";

        private const int LandscapeWidthHundredths = 1169;
        private const int LandscapeHeightHundredths = 827;
        private const float RenderScale = 2.0f; // 200 DPI sắc nét, không kết nối máy in

        private readonly DuLieuBaoCaoThongKe _baoCao;
        private int _currentRowIndex;
        private bool _daVeBieuDoVaChuKy;
        private DateTime _thoiGianXuat;
        private int _soTrangHienTai;

        public ThongKePrinter(DuLieuBaoCaoThongKe baoCao)
        {
            if (baoCao == null)
            {
                throw new ArgumentNullException("baoCao");
            }

            _baoCao = baoCao;
        }

        public static bool XuatFilePDF(DuLieuBaoCaoThongKe baoCao, IWin32Window owner)
        {
            if (!KiemTraHopLe(baoCao, owner))
            {
                return false;
            }

            string tenFileMacDinh = TaoTenFileAnToan(
                string.Format("{0}_{1:yyyyMMdd_HHmm}.pdf", baoCao.MaFilePrefix, DateTime.Now));

            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Xuất phiếu thống kê ra file PDF";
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
                    GhiFilePDF(baoCao, duongDan);

                    DialogResult moFile = MessageBox.Show(
                        owner,
                        "Xuất phiếu thống kê PDF thành công!\n\nĐường dẫn: " + duongDan + "\n\nBạn có muốn mở tệp PDF ngay bây giờ không?",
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
                        "Lỗi khi xuất phiếu thống kê PDF.\n\nChi tiết: " + ex.Message,
                        "Lỗi xuất PDF",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                    return false;
                }
            }
        }

        public static void GhiFilePDF(DuLieuBaoCaoThongKe baoCao, string filePath)
        {
            if (baoCao == null)
            {
                throw new ArgumentNullException("baoCao");
            }

            ThongKePrinter renderer = new ThongKePrinter(baoCao);
            List<Bitmap> pages = renderer.RenderTatCaTrang();
            try
            {
                PdfDocumentWriter.SavePagesToPdf(filePath, pages, true, baoCao.TenBaoCao);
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
            _daVeBieuDoVaChuKy = false;
            _thoiGianXuat = DateTime.Now;
            _soTrangHienTai = 0;

            List<Bitmap> pages = new List<Bitmap>();
            int bmpW = (int)Math.Round(LandscapeWidthHundredths * RenderScale);
            int bmpH = (int)Math.Round(LandscapeHeightHundredths * RenderScale);
            Rectangle marginBounds = new Rectangle(36, 32, LandscapeWidthHundredths - 72, LandscapeHeightHundredths - 64);

            bool hasMore = true;
            int maxPages = 200;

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

        private static bool KiemTraHopLe(DuLieuBaoCaoThongKe baoCao, IWin32Window owner)
        {
            if (baoCao == null)
            {
                MessageBox.Show(
                    owner,
                    "Chưa có dữ liệu báo cáo thống kê để xuất.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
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

            int pad = 12;
            Rectangle inner = new Rectangle(
                margin.Left + pad,
                margin.Top + pad,
                margin.Width - pad * 2,
                margin.Height - pad * 2);

            Color mauKhungNgoai = Color.FromArgb(153, 180, 209);
            Color mauChuChinh = Color.FromArgb(20, 35, 65);
            Color mauNenHeaderBang = Color.FromArgb(30, 68, 122);
            Color mauNenTongCong = Color.FromArgb(232, 240, 250);
            Color mauNenKpi = Color.FromArgb(245, 248, 253);

            using (Pen penKhungNgoai = new Pen(mauKhungNgoai, 5f))
            using (Pen penKhungTrong = new Pen(Color.FromArgb(100, 128, 160), 0.9f))
            {
                g.DrawRectangle(penKhungNgoai, margin);
                g.DrawRectangle(penKhungTrong, inner.Left - 5, inner.Top - 5, inner.Width + 10, inner.Height + 10);
            }

            using (Font fTenTruong = new Font("Times New Roman", 11f, FontStyle.Bold))
            using (Font fDonViInfo = new Font("Times New Roman", 9f, FontStyle.Regular))
            using (Font fQuocHieu = new Font("Times New Roman", 10f, FontStyle.Bold))
            using (Font fTieuNgu = new Font("Times New Roman", 9.5f, FontStyle.Bold))
            using (Font fTieuDe = new Font("Times New Roman", 14.5f, FontStyle.Bold))
            using (Font fSub = new Font("Times New Roman", 9.5f, FontStyle.Italic))
            using (Font fLabelBold = new Font("Times New Roman", 9.5f, FontStyle.Bold))
            using (Font fValue = new Font("Times New Roman", 9.5f, FontStyle.Regular))
            using (Font fKpiTitle = new Font("Times New Roman", 8.5f, FontStyle.Regular))
            using (Font fKpiVal = new Font("Times New Roman", 10.5f, FontStyle.Bold))
            using (Font fTableHeader = new Font("Times New Roman", 9.5f, FontStyle.Bold))
            using (Font fTableCell = new Font("Times New Roman", 9.2f, FontStyle.Regular))
            using (Font fTableTotal = new Font("Times New Roman", 9.5f, FontStyle.Bold))
            using (Font fSignTitle = new Font("Times New Roman", 10f, FontStyle.Bold))
            using (Font fSignNote = new Font("Times New Roman", 9f, FontStyle.Italic))
            using (Brush brBlack = new SolidBrush(Color.Black))
            using (Brush brWhite = new SolidBrush(Color.White))
            using (Brush brDarkBlue = new SolidBrush(mauChuChinh))
            using (Brush brHeaderBg = new SolidBrush(mauNenHeaderBang))
            using (Brush brTotalBg = new SolidBrush(mauNenTongCong))
            using (Brush brKpiBg = new SolidBrush(mauNenKpi))
            using (Pen penLine = new Pen(Color.FromArgb(40, 40, 40), 1.1f))
            using (Pen penBorder = new Pen(Color.FromArgb(135, 145, 160), 0.8f))
            using (StringFormat sfCenter = new StringFormat { Alignment = StringAlignment.Center })
            using (StringFormat sfMid = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center })
            {
                float left = inner.Left + 6;
                float width = inner.Width - 12;
                float y = inner.Top + 4;
                float bottomLimit = inner.Bottom - 36;

                if (_soTrangHienTai == 1)
                {
                    // 1. Đầu trang: Đơn vị bên trái + Quốc hiệu tiêu ngữ bên phải
                    float leftColW = width * 0.56f;
                    float rightColX = left + leftColW;
                    float rightColW = width - leftColW;

                    g.DrawString(TenDonVi, fTenTruong, brDarkBlue, new RectangleF(left, y, leftColW, 20));
                    g.DrawString(DiaChiDonVi, fDonViInfo, brBlack, new RectangleF(left, y + 19, leftColW, 17));
                    g.DrawString(LienHeDonVi, fDonViInfo, brBlack, new RectangleF(left, y + 36, leftColW, 17));

                    g.DrawString("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", fQuocHieu, brBlack, new RectangleF(rightColX, y, rightColW, 19), sfCenter);
                    g.DrawString("Độc lập - Tự do - Hạnh phúc", fTieuNgu, brBlack, new RectangleF(rightColX, y + 19, rightColW, 18), sfCenter);
                    float lineW = 140f;
                    g.DrawLine(penLine, rightColX + (rightColW - lineW) / 2f, y + 38, rightColX + (rightColW + lineW) / 2f, y + 38);
                    g.DrawString(
                        string.Format("Hải Phòng, ngày {0:00} tháng {1:00} năm {2:0000}", _baoCao.ThoiGianLap.Day, _baoCao.ThoiGianLap.Month, _baoCao.ThoiGianLap.Year),
                        fSub,
                        brBlack,
                        new RectangleF(rightColX, y + 41, rightColW, 17),
                        sfCenter);

                    y += 62;
                    g.DrawLine(penLine, left, y, left + width, y);
                    y += 10;

                    // 2. Tên báo cáo & thời gian lập
                    g.DrawString(_baoCao.TenBaoCao, fTieuDe, brDarkBlue, new RectangleF(left, y, width, 25), sfCenter);
                    y += 24;
                    g.DrawString(
                        string.Format("Thời gian lập báo cáo: {0:dd/MM/yyyy HH:mm}  |  Khoảng thời gian thống kê: {1}",
                            _baoCao.ThoiGianLap,
                            _baoCao.MoTaBoLoc.KhoangThoiGian),
                        fSub,
                        brBlack,
                        new RectangleF(left, y, width, 18),
                        sfCenter);
                    y += 22;

                    // 3. Khối phạm vi & điều kiện lọc (2 dòng x 3 cột gọn)
                    RectangleF filterRect = new RectangleF(left, y, width, 44);
                    g.FillRectangle(brKpiBg, filterRect);
                    g.DrawRectangle(penBorder, filterRect.X, filterRect.Y, filterRect.Width, filterRect.Height);

                    float fc1 = left + 8;
                    float fc2 = left + width * 0.34f;
                    float fc3 = left + width * 0.68f;
                    float fw1 = width * 0.32f;
                    float fw2 = width * 0.33f;
                    float fw3 = width * 0.31f;

                    VeNhanGiaTriNgan(g, fLabelBold, fValue, brBlack, fc1, y + 5, fw1, "Khoa/Viện: ", _baoCao.MoTaBoLoc.TenKhoa);
                    VeNhanGiaTriNgan(g, fLabelBold, fValue, brBlack, fc2, y + 5, fw2, "Ngành: ", _baoCao.MoTaBoLoc.TenNganh);
                    VeNhanGiaTriNgan(g, fLabelBold, fValue, brBlack, fc3, y + 5, fw3, "Chuyên ngành: ", _baoCao.MoTaBoLoc.TenChuyenNganh);

                    VeNhanGiaTriNgan(g, fLabelBold, fValue, brBlack, fc1, y + 24, fw1, "Năm học / Học kỳ: ",
                        string.Format("{0} - {1}", _baoCao.MoTaBoLoc.NamHoc, _baoCao.MoTaBoLoc.TenHocKy));
                    VeNhanGiaTriNgan(g, fLabelBold, fValue, brBlack, fc2, y + 24, fw2, "Trạng thái TT: ", _baoCao.MoTaBoLoc.TrangThai);
                    VeNhanGiaTriNgan(g, fLabelBold, fValue, brBlack, fc3, y + 24, fw3, "Phương thức TT: ", _baoCao.MoTaBoLoc.PhuongThuc);

                    y += 50;

                    // 4. Khối 6 chỉ số tổng quan KPI
                    float kpiH = 44f;
                    float kpiW = width / 6f;
                    string[] kpiTitles =
                    {
                        "Tổng số sinh viên",
                        "SV đã thanh toán",
                        "SV chưa thanh toán",
                        "Hóa đơn (Đã / Chưa)",
                        "Số giao dịch TT",
                        "Tổng tiền đã thu"
                    };
                    string[] kpiValues =
                    {
                        string.Format("{0:N0} SV", _baoCao.TongQuan.TongSinhVien),
                        string.Format("{0:N0} ({1:0.0}%)", _baoCao.TongQuan.SoSVDaThanhToan, _baoCao.TongQuan.TyLeDaThanhToan),
                        string.Format("{0:N0} ({1:0.0}%)", _baoCao.TongQuan.SoSVChuaThanhToan, _baoCao.TongQuan.TyLeChuaThanhToan),
                        string.Format("{0:N0} / {1:N0} HĐ", _baoCao.TongQuan.SoHoaDonDaThanhToan, _baoCao.TongQuan.SoHoaDonChuaThanhToan),
                        string.Format("{0:N0} GD", _baoCao.TongQuan.SoGiaoDich),
                        string.Format("{0:N0} đ", _baoCao.TongQuan.TongTienDaThu)
                    };
                    Color[] kpiColors =
                    {
                        Color.MidnightBlue,
                        Color.ForestGreen,
                        Color.Firebrick,
                        Color.DarkSlateGray,
                        Color.RoyalBlue,
                        Color.DarkRed
                    };

                    for (int i = 0; i < 6; i++)
                    {
                        RectangleF cell = new RectangleF(left + i * kpiW, y, kpiW, kpiH);
                        g.FillRectangle(brKpiBg, cell);
                        g.DrawRectangle(penBorder, cell.X, cell.Y, cell.Width, cell.Height);
                        g.DrawString(kpiTitles[i], fKpiTitle, brBlack, new RectangleF(cell.X + 3, cell.Y + 4, cell.Width - 6, 16), sfCenter);
                        using (Brush brKpi = new SolidBrush(kpiColors[i]))
                        {
                            g.DrawString(kpiValues[i], fKpiVal, brKpi, new RectangleF(cell.X + 3, cell.Y + 21, cell.Width - 6, 20), sfCenter);
                        }
                    }

                    y += kpiH + 10;
                }
                else
                {
                    g.DrawString(_baoCao.TenBaoCao + " (Tiếp theo)", fLabelBold, brDarkBlue, left, y);
                    y += 22;
                }

                // 5. Bảng thống kê chi tiết
                float[] colWidths = TinhDoRongCot(width);
                string[] headers = new string[_baoCao.DanhSachCot.Count];
                for (int i = 0; i < _baoCao.DanhSachCot.Count; i++)
                {
                    headers[i] = _baoCao.DanhSachCot[i].Header;
                }

                if (_baoCao.DanhSachHang.Count == 0)
                {
                    VeHangBang(g, left, y, colWidths, 26f, headers, fTableHeader, brWhite, brHeaderBg, penBorder, true);
                    y += 26f;
                    RectangleF emptyRect = new RectangleF(left, y, width, 30f);
                    g.DrawRectangle(penBorder, emptyRect.X, emptyRect.Y, emptyRect.Width, emptyRect.Height);
                    g.DrawString("Không có dữ liệu phù hợp với điều kiện lọc đã chọn.", fSub, brBlack, emptyRect, sfMid);
                    y += 38f;
                }
                else if (_currentRowIndex < _baoCao.DanhSachHang.Count)
                {
                    VeHangBang(g, left, y, colWidths, 26f, headers, fTableHeader, brWhite, brHeaderBg, penBorder, true);
                    y += 26f;

                    while (_currentRowIndex < _baoCao.DanhSachHang.Count)
                    {
                        HangBaoCaoThongKe hang = _baoCao.DanhSachHang[_currentRowIndex];
                        Font fRow = hang.LaDongTongCong ? fTableTotal : fTableCell;
                        Brush bgRow = hang.LaDongTongCong ? brTotalBg : null;
                        Brush txtRow = hang.LaDongTongCong ? brDarkBlue : brBlack;

                        float rowH = 22f;
                        for (int c = 0; c < hang.GiaTriHienThi.Length && c < colWidths.Length; c++)
                        {
                            if (!string.IsNullOrEmpty(hang.GiaTriHienThi[c]))
                            {
                                SizeF sz = g.MeasureString(hang.GiaTriHienThi[c], fRow, (int)Math.Max(20f, colWidths[c] - 8f));
                                if (sz.Height + 6f > rowH)
                                {
                                    rowH = sz.Height + 6f;
                                }
                            }
                        }

                        if (y + rowH > bottomLimit)
                        {
                            VeChanTrang(g, left, width, inner.Bottom - 18f);
                            return true;
                        }

                        VeHangBang(g, left, y, colWidths, rowH, hang.GiaTriHienThi, fRow, txtRow, bgRow, penBorder, false);
                        y += rowH;
                        _currentRowIndex++;
                    }

                    y += 8f;
                }

                // 6. Phần tổng tiền bằng chữ + Chữ ký người lập báo cáo (không chèn biểu đồ khi xuất file)
                if (!_daVeBieuDoVaChuKy)
                {
                    float chieuCaoPhanCuoi = 115f;

                    if (y + chieuCaoPhanCuoi > bottomLimit)
                    {
                        VeChanTrang(g, left, width, inner.Bottom - 18f);
                        return true;
                    }

                    string tongTienChu = "Tổng số tiền đã thu (viết bằng chữ): " + TienBangChuHelper.ChuyenSangChu(_baoCao.TongQuan.TongTienDaThu);
                    g.DrawString(tongTienChu, fLabelBold, brDarkBlue, new RectangleF(left, y, width, 20));
                    y += 26f;

                    float signW = 280f;
                    float signX = left + width - signW - 16f;
                    float signY = y + 8f;

                    g.DrawString(
                        string.Format("Hải Phòng, ngày {0:00} tháng {1:00} năm {2:0000}", _baoCao.ThoiGianLap.Day, _baoCao.ThoiGianLap.Month, _baoCao.ThoiGianLap.Year),
                        fSignNote,
                        brBlack,
                        new RectangleF(signX, signY, signW, 18),
                        sfCenter);
                    g.DrawString("NGƯỜI LẬP BÁO CÁO", fSignTitle, brDarkBlue, new RectangleF(signX, signY + 20, signW, 20), sfCenter);
                    g.DrawString("(Ký, ghi rõ họ và tên)", fSignNote, brBlack, new RectangleF(signX, signY + 40, signW, 18), sfCenter);

                    _daVeBieuDoVaChuKy = true;
                }

                VeChanTrang(g, left, width, inner.Bottom - 18f);
            }

            return false;
        }

        private float[] TinhDoRongCot(float totalWidth)
        {
            float sumWeight = 0f;
            foreach (CotBaoCaoThongKe col in _baoCao.DanhSachCot)
            {
                sumWeight += col.Weight;
            }

            if (sumWeight <= 0f)
            {
                sumWeight = 1f;
            }

            float[] widths = new float[_baoCao.DanhSachCot.Count];
            float used = 0f;
            for (int i = 0; i < _baoCao.DanhSachCot.Count; i++)
            {
                if (i == _baoCao.DanhSachCot.Count - 1)
                {
                    widths[i] = totalWidth - used;
                }
                else
                {
                    widths[i] = (float)Math.Floor(totalWidth * (_baoCao.DanhSachCot[i].Weight / sumWeight));
                    used += widths[i];
                }
            }

            return widths;
        }

        private static void VeNhanGiaTriNgan(
            Graphics g,
            Font fLabel,
            Font fValue,
            Brush brush,
            float x,
            float y,
            float maxW,
            string nhan,
            string giaTri)
        {
            SizeF labelSz = g.MeasureString(nhan, fLabel);
            g.DrawString(nhan, fLabel, brush, x, y);
            using (StringFormat sf = new StringFormat { Trimming = StringTrimming.EllipsisCharacter, FormatFlags = StringFormatFlags.NoWrap })
            {
                g.DrawString(
                    string.IsNullOrWhiteSpace(giaTri) ? "---" : giaTri,
                    fValue,
                    brush,
                    new RectangleF(x + labelSz.Width - 2f, y, Math.Max(30f, maxW - labelSz.Width), 18f),
                    sf);
            }
        }

        private void VeHangBang(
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
            float curX = x;
            for (int i = 0; i < colWidths.Length; i++)
            {
                RectangleF rect = new RectangleF(curX, y, colWidths[i], height);
                if (fillBrush != null)
                {
                    g.FillRectangle(fillBrush, rect);
                }
                g.DrawRectangle(borderPen, rect.X, rect.Y, rect.Width, rect.Height);

                using (StringFormat sf = new StringFormat { LineAlignment = StringAlignment.Center })
                {
                    if (isHeader)
                    {
                        sf.Alignment = StringAlignment.Center;
                    }
                    else
                    {
                        LoaiGiaTriCot loai = _baoCao.DanhSachCot[i].LoaiGiaTri;
                        if (loai == LoaiGiaTriCot.CenterText || (loai == LoaiGiaTriCot.Integer && i == 0))
                        {
                            sf.Alignment = StringAlignment.Center;
                        }
                        else if (loai == LoaiGiaTriCot.DecimalMoney || loai == LoaiGiaTriCot.Percent || loai == LoaiGiaTriCot.Integer)
                        {
                            sf.Alignment = StringAlignment.Far;
                        }
                        else
                        {
                            sf.Alignment = StringAlignment.Near;
                        }
                    }

                    string txt = i < values.Length ? (values[i] ?? "") : "";
                    g.DrawString(txt, font, textBrush, new RectangleF(rect.X + 4, rect.Y + 2, rect.Width - 8, rect.Height - 4), sf);
                }
                curX += colWidths[i];
            }
        }

        private void VeChanTrang(Graphics g, float left, float width, float yFooter)
        {
            using (Pen penFooter = new Pen(Color.FromArgb(200, 208, 220), 0.8f))
            using (Font fFooter = new Font("Times New Roman", 8.5f, FontStyle.Italic))
            using (Brush brFooter = new SolidBrush(Color.FromArgb(90, 95, 105)))
            using (StringFormat sfRight = new StringFormat { Alignment = StringAlignment.Far })
            {
                g.DrawLine(penFooter, left, yFooter - 4f, left + width, yFooter - 4f);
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
    }
}
