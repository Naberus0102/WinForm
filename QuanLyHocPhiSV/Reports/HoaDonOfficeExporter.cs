using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using QuanLyHocPhiSV.DataAccess;

namespace QuanLyHocPhiSV.Reports
{
    /// <summary>
    /// Xuất hóa đơn thu học phí ra file Excel (.xlsx) và Word (.docx) chuẩn OOXML thuần .NET.
    /// </summary>
    public static class HoaDonOfficeExporter
    {
        public static bool XuatFileExcel(ThongTinHocPhiHocKy duLieu, IWin32Window owner)
        {
            if (!KiemTraHopLe(duLieu, owner))
            {
                return false;
            }

            string tenFileMacDinh = HoaDonPrinter.TaoTenFileAnToan(
                string.Format("HoaDon_{0}_{1}_{2}.xlsx",
                    string.IsNullOrWhiteSpace(duLieu.MaHoaDon) ? "HocPhi" : duLieu.MaHoaDon,
                    duLieu.SinhVien.MaSV,
                    duLieu.MaHocKy));

            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Xuất hóa đơn học phí ra file Excel (.xlsx)";
                sfd.Filter = "Microsoft Excel (*.xlsx)|*.xlsx";
                sfd.DefaultExt = "xlsx";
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
                    GhiFileExcel(duLieu, duongDan, DateTime.Now);

                    DialogResult moFile = MessageBox.Show(
                        owner,
                        "Xuất hóa đơn Excel (.xlsx) thành công!\n\nĐường dẫn: " + duongDan + "\n\nBạn có muốn mở tệp Excel ngay bây giờ không?",
                        "Xuất Excel thành công",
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
                        "Tệp Excel đang được mở bởi chương trình khác hoặc không thể ghi đè.\nVui lòng đóng tệp và thử lại.\n\nChi tiết: " + ioEx.Message,
                        "Lỗi ghi tệp Excel",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                    return false;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(
                        owner,
                        "Lỗi khi xuất hóa đơn Excel.\n\nChi tiết: " + ex.Message,
                        "Lỗi xuất Excel",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                    return false;
                }
            }
        }

        public static bool XuatFileWord(ThongTinHocPhiHocKy duLieu, IWin32Window owner)
        {
            if (!KiemTraHopLe(duLieu, owner))
            {
                return false;
            }

            string tenFileMacDinh = HoaDonPrinter.TaoTenFileAnToan(
                string.Format("HoaDon_{0}_{1}_{2}.docx",
                    string.IsNullOrWhiteSpace(duLieu.MaHoaDon) ? "HocPhi" : duLieu.MaHoaDon,
                    duLieu.SinhVien.MaSV,
                    duLieu.MaHocKy));

            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Xuất hóa đơn học phí ra file Word (.docx)";
                sfd.Filter = "Microsoft Word (*.docx)|*.docx";
                sfd.DefaultExt = "docx";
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
                    GhiFileWord(duLieu, duongDan, DateTime.Now);

                    DialogResult moFile = MessageBox.Show(
                        owner,
                        "Xuất hóa đơn Word (.docx) thành công!\n\nĐường dẫn: " + duongDan + "\n\nBạn có muốn mở tệp Word ngay bây giờ không?",
                        "Xuất Word thành công",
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
                        "Tệp Word đang được mở bởi chương trình khác hoặc không thể ghi đè.\nVui lòng đóng tệp và thử lại.\n\nChi tiết: " + ioEx.Message,
                        "Lỗi ghi tệp Word",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                    return false;
                }
                catch (Exception ex)
                {
                    MessageBox.Show(
                        owner,
                        "Lỗi khi xuất hóa đơn Word.\n\nChi tiết: " + ex.Message,
                        "Lỗi xuất Word",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                    return false;
                }
            }
        }

        public static void GhiFileExcel(ThongTinHocPhiHocKy duLieu, string filePath, DateTime thoiGianXuat)
        {
            if (duLieu == null || !duLieu.CoHoaDon)
            {
                throw new InvalidOperationException("Chưa có dữ liệu hóa đơn hợp lệ để xuất Excel.");
            }

            List<XlsxWorksheetBuilder> sheets = new List<XlsxWorksheetBuilder>();
            sheets.Add(TaoSheetHoaDon(duLieu, thoiGianXuat));

            if (duLieu.DanhSachMonHoc != null && duLieu.DanhSachMonHoc.Count > 0)
            {
                sheets.Add(TaoSheetChiTietMonHoc(duLieu, thoiGianXuat));
            }

            OoxmlXlsxWriter.SaveWorkbook(filePath, sheets);
        }

        private static XlsxWorksheetBuilder TaoSheetHoaDon(ThongTinHocPhiHocKy duLieu, DateTime thoiGianXuat)
        {
            XlsxWorksheetBuilder ws = new XlsxWorksheetBuilder("HoaDonHocPhi", false);
            ws.SetColumnWidths(9.5, 34, 16, 20, 22);

            bool coLogo = false;
            using (Bitmap logoSmall = LogoTruongHelper.TaoBitmapLogoThuNho(240))
            {
                if (logoSmall != null)
                {
                    ws.SetTopLeftLogo(logoSmall, 0, 0, 62, 62, 6, 4);
                    coLogo = true;
                }
            }

            string ngayLapText = duLieu.NgayLapHoaDon.HasValue
                ? duLieu.NgayLapHoaDon.Value.ToString("dd/MM/yyyy")
                : DateTime.Today.ToString("dd/MM/yyyy");
            string tenHocKy = string.IsNullOrWhiteSpace(duLieu.TenHocKy)
                ? ("Học kỳ " + duLieu.SoHocKy)
                : duLieu.TenHocKy;
            string namHoc = string.IsNullOrWhiteSpace(duLieu.NamHoc) ? "---" : duLieu.NamHoc;

            // Tiêu đề đơn vị (nếu có logo ở cột A thì dịch tiêu đề sang cột B..E)
            int startColHeader = coLogo ? 2 : 1;
            ws.AddMergedStringRow(22, startColHeader, 5, XlsxStyle.TenDonVi, HoaDonPrinter.TenDonVi);
            ws.AddMergedStringRow(18, startColHeader, 5, XlsxStyle.FooterItalic, HoaDonPrinter.DiaChiDonVi);
            ws.AddMergedStringRow(18, startColHeader, 5, XlsxStyle.FooterItalic, HoaDonPrinter.DienThoaiDonVi + "  |  " + HoaDonPrinter.WebsiteDonVi);
            ws.AddBlankRow(8);

            // Tiêu đề hóa đơn
            ws.AddMergedStringRow(28, 1, 5, XlsxStyle.TieuDe, "HÓA ĐƠN THU HỌC PHÍ");
            ws.AddMergedStringRow(20, 1, 5, XlsxStyle.SubTitle, HoaDonPrinter.DinhDangNgayThangNam(HoaDonPrinter.LayNgayHienThiHoaDon(duLieu)));
            ws.AddBlankRow(8);

            // I. Thông tin chứng từ & sinh viên
            ws.AddMergedStringRow(22, 1, 5, XlsxStyle.SectionHeader, "I. THÔNG TIN HÓA ĐƠN & SINH VIÊN");

            ThemDongMetaHoaDon(ws, "Mã hóa đơn:", string.IsNullOrWhiteSpace(duLieu.MaHoaDon) ? "---" : duLieu.MaHoaDon, true,
                "Ngày lập:", ngayLapText);
            ThemDongMetaHoaDon(ws, "Mã sinh viên:", GiaTriAnToan(duLieu.SinhVien.MaSV), true,
                "Học kỳ:", tenHocKy);
            ThemDongMetaHoaDon(ws, "Họ và tên:", GiaTriAnToan(duLieu.SinhVien.HoTen), true,
                "Năm học:", namHoc);
            ThemDongMetaHoaDon(ws, "Giới tính:", GiaTriAnToan(duLieu.SinhVien.GioiTinh), false,
                "Khoa:", GiaTriAnToan(duLieu.SinhVien.Khoa));
            ThemDongMetaHoaDon(ws, "Ngày sinh:", GiaTriAnToan(duLieu.SinhVien.NgaySinh), false,
                "Ngành:", GiaTriAnToan(duLieu.SinhVien.Nganh));
            ThemDongMetaHoaDon(ws, "Lớp:", GiaTriAnToan(duLieu.SinhVien.Lop), false,
                "Chuyên ngành:", GiaTriAnToan(duLieu.SinhVien.ChuyenNganh));

            ws.AddBlankRow(10);

            // II. Bảng chi tiết khoản thu
            ws.AddMergedStringRow(22, 1, 5, XlsxStyle.SectionHeader, "II. CHI TIẾT CÁC KHOẢN THU");

            XlsxRowData headerRow = ws.AddRow(26);
            ws.AddStringCell(headerRow, 1, XlsxStyle.TableHeader, "STT");
            ws.AddStringCell(headerRow, 2, XlsxStyle.TableHeader, "Nội dung khoản thu");
            ws.AddStringCell(headerRow, 3, XlsxStyle.TableHeader, "Số lượng");
            ws.AddStringCell(headerRow, 4, XlsxStyle.TableHeader, "Đơn giá (VNĐ)");
            ws.AddStringCell(headerRow, 5, XlsxStyle.TableHeader, "Thành tiền (VNĐ)");

            List<DongChiTietHoaDon> dongChiTiet = HoaDonPrinter.TaoDanhSachDongHoaDon(duLieu);
            foreach (DongChiTietHoaDon item in dongChiTiet)
            {
                XlsxRowData row = ws.AddRow(22);
                ws.AddNumberCell(row, 1, XlsxStyle.CellCenter, item.STT);
                ws.AddStringCell(row, 2, XlsxStyle.CellLeft, item.NoiDung);
                ws.AddStringCell(row, 3, XlsxStyle.CellCenter, item.SoLuongHienThi);
                ws.AddNumberCell(row, 4, XlsxStyle.CellMoney, item.DonGia);
                ws.AddNumberCell(row, 5, XlsxStyle.CellMoney, item.ThanhTien);
            }

            XlsxRowData rowCongTien = ws.AddRow(24);
            ws.AddMergedStringCells(rowCongTien, 1, 4, XlsxStyle.SummaryRightLabel, "Tổng học phí & phụ phí:");
            ws.AddNumberCell(rowCongTien, 5, XlsxStyle.TotalMoney, duLieu.TongPhaiThu);

            XlsxRowData rowTongTT = ws.AddRow(26);
            ws.AddMergedStringCells(rowTongTT, 1, 4, XlsxStyle.TotalLeft, "TỔNG TIỀN THANH TOÁN (VNĐ):");
            ws.AddNumberCell(rowTongTT, 5, XlsxStyle.TotalMoney, duLieu.TongPhaiThu);

            ws.AddMergedStringRow(26, 1, 5, XlsxStyle.BangChu,
                "Số tiền phải thu (viết bằng chữ): " + TienBangChuHelper.ChuyenSangChu(duLieu.TongPhaiThu));

            ws.AddBlankRow(10);

            // III. Trạng thái thanh toán
            ws.AddMergedStringRow(22, 1, 5, XlsxStyle.SectionHeader, "III. XÁC NHẬN TRẠNG THÁI THANH TOÁN");

            bool daTT = HoaDonPrinter.DaThanhToan(duLieu);
            ws.AddMergedStringRow(26, 1, 5, daTT ? XlsxStyle.StatusPaid : XlsxStyle.StatusUnpaid,
                daTT ? "ĐÃ THANH TOÁN" : "CHƯA THANH TOÁN");

            string maGD = string.IsNullOrWhiteSpace(duLieu.MaThanhToan) ? "---" : duLieu.MaThanhToan;
            string ngayTT = string.IsNullOrWhiteSpace(duLieu.NgayDong) ? "Chưa thanh toán" : duLieu.NgayDong;
            decimal soTienTT = daTT ? (duLieu.SoTienDaThanhToan > 0m ? duLieu.SoTienDaThanhToan : duLieu.TongPhaiThu) : 0m;
            string phuongThuc = string.IsNullOrWhiteSpace(duLieu.PhuongThucThanhToan) ? "Chưa thanh toán" : duLieu.PhuongThucThanhToan;

            ThemDongMetaHoaDon(ws, "Mã giao dịch:", maGD, daTT, "Ngày thanh toán:", ngayTT);

            XlsxRowData rowTt2 = ws.AddRow(22);
            ws.AddStringCell(rowTt2, 1, XlsxStyle.MetaLabel, "Số tiền đã TT:");
            ws.AddNumberCell(rowTt2, 2, XlsxStyle.KpiMoney, soTienTT);
            ws.AddStringCell(rowTt2, 3, XlsxStyle.MetaLabel, "Phương thức TT:");
            ws.AddMergedStringCells(rowTt2, 4, 5, XlsxStyle.MetaValue, phuongThuc);

            ws.AddBlankRow(14);

            // Khu vực chữ ký
            XlsxRowData rowSignTitle = ws.AddRow(20);
            ws.AddMergedStringCells(rowSignTitle, 1, 2, XlsxStyle.SignBold, "Người nộp tiền");
            ws.AddMergedStringCells(rowSignTitle, 4, 5, XlsxStyle.SignBold, "Người lập hóa đơn");

            XlsxRowData rowSignNote = ws.AddRow(18);
            ws.AddMergedStringCells(rowSignNote, 1, 2, XlsxStyle.SignItalic, "(Ký, ghi rõ họ và tên)");
            ws.AddMergedStringCells(rowSignNote, 4, 5, XlsxStyle.SignItalic, "(Ký, ghi rõ họ và tên)");

            ws.AddBlankRow(28);

            XlsxRowData rowSignName = ws.AddRow(20);
            ws.AddMergedStringCells(rowSignName, 1, 2, XlsxStyle.SignBold, duLieu.SinhVien.HoTen);

            ws.AddBlankRow(12);
            ws.AddMergedStringRow(18, 1, 5, XlsxStyle.FooterItalic,
                string.Format("Ngày xuất file: {0:dd/MM/yyyy HH:mm}", thoiGianXuat));

            return ws;
        }

        private static XlsxWorksheetBuilder TaoSheetChiTietMonHoc(ThongTinHocPhiHocKy duLieu, DateTime thoiGianXuat)
        {
            XlsxWorksheetBuilder ws = new XlsxWorksheetBuilder("ChiTietMonHoc", false);
            ws.SetColumnWidths(8, 16, 40, 12, 18, 20);

            ws.AddMergedStringRow(24, 1, 6, XlsxStyle.TieuDe, "CHI TIẾT HỌC PHẦN THEO HÓA ĐƠN " + duLieu.MaHoaDon);
            ws.AddMergedStringRow(20, 1, 6, XlsxStyle.SubTitle,
                string.Format("Sinh viên: {0} - {1}  |  {2}", duLieu.SinhVien.MaSV, duLieu.SinhVien.HoTen, duLieu.TenHocKyHienThi));
            ws.AddBlankRow(8);

            XlsxRowData header = ws.AddRow(26);
            ws.AddStringCell(header, 1, XlsxStyle.TableHeader, "STT");
            ws.AddStringCell(header, 2, XlsxStyle.TableHeader, "Mã học phần");
            ws.AddStringCell(header, 3, XlsxStyle.TableHeader, "Tên học phần");
            ws.AddStringCell(header, 4, XlsxStyle.TableHeader, "Số tín chỉ");
            ws.AddStringCell(header, 5, XlsxStyle.TableHeader, "Đơn giá (VNĐ)");
            ws.AddStringCell(header, 6, XlsxStyle.TableHeader, "Thành tiền (VNĐ)");

            int stt = 1;
            int sumTC = 0;
            decimal sumTien = 0m;
            foreach (ChiTietMonHocItem mon in duLieu.DanhSachMonHoc)
            {
                sumTC += mon.SoTinChi;
                sumTien += mon.ThanhTien;

                XlsxRowData row = ws.AddRow(22);
                ws.AddNumberCell(row, 1, XlsxStyle.CellCenter, stt++);
                ws.AddStringCell(row, 2, XlsxStyle.CellCenter, mon.MaMon ?? "");
                ws.AddStringCell(row, 3, XlsxStyle.CellLeft, mon.TenMon ?? "");
                ws.AddNumberCell(row, 4, XlsxStyle.CellInt, mon.SoTinChi);
                ws.AddNumberCell(row, 5, XlsxStyle.CellMoney, mon.DonGia);
                ws.AddNumberCell(row, 6, XlsxStyle.CellMoney, mon.ThanhTien);
            }

            XlsxRowData total = ws.AddRow(24);
            ws.AddStringCell(total, 1, XlsxStyle.TotalCenter, "");
            ws.AddStringCell(total, 2, XlsxStyle.TotalCenter, "");
            ws.AddStringCell(total, 3, XlsxStyle.TotalLeft, "TỔNG CỘNG HỌC PHÍ TÍN CHỈ");
            ws.AddNumberCell(total, 4, XlsxStyle.TotalInt, sumTC);
            ws.AddStringCell(total, 5, XlsxStyle.TotalCenter, "");
            ws.AddNumberCell(total, 6, XlsxStyle.TotalMoney, sumTien);

            ws.AddBlankRow(10);
            ws.AddMergedStringRow(18, 1, 6, XlsxStyle.FooterItalic,
                string.Format("Ngày xuất file: {0:dd/MM/yyyy HH:mm}", thoiGianXuat));

            return ws;
        }

        private static void ThemDongMetaHoaDon(XlsxWorksheetBuilder ws, string l1, string v1, bool boldV1, string l2, string v2)
        {
            XlsxRowData row = ws.AddRow(22);
            ws.AddStringCell(row, 1, XlsxStyle.MetaLabel, l1);
            ws.AddStringCell(row, 2, boldV1 ? XlsxStyle.MetaValueBold : XlsxStyle.MetaValue, v1);
            ws.AddStringCell(row, 3, XlsxStyle.MetaLabel, l2);
            ws.AddMergedStringCells(row, 4, 5, XlsxStyle.MetaValue, v2);
        }

        public static void GhiFileWord(ThongTinHocPhiHocKy duLieu, string filePath, DateTime thoiGianXuat)
        {
            if (duLieu == null || !duLieu.CoHoaDon)
            {
                throw new InvalidOperationException("Chưa có dữ liệu hóa đơn hợp lệ để xuất Word.");
            }

            OoxmlDocxBuilder doc = new OoxmlDocxBuilder(false, 760);
            int totalW = doc.ContentWidthTwips; // 11906 - 1520 = 10386 twips

            // Ảnh nền mờ (watermark) căn giữa đằng sau nội dung hóa đơn Word
            using (Bitmap watermarkBmp = LogoTruongHelper.TaoBitmapWatermark(700, 0.10f))
            {
                if (watermarkBmp != null)
                {
                    doc.SetBackgroundWatermark(watermarkBmp, 4.1, 4.1);
                }
            }

            // 1. Đầu trang: Logo góc trái + Đơn vị + Hộp mã hóa đơn bên phải
            DocxInlineImage logoImg = null;
            using (Bitmap logoSmall = LogoTruongHelper.TaoBitmapLogoThuNho(240))
            {
                if (logoSmall != null)
                {
                    logoImg = doc.RegisterPngImage(logoSmall, 0.72, 0.72, "LogoTruong");
                }
            }

            int metaW = 3100;
            int logoW = logoImg != null ? 1180 : 0;
            int leftW = totalW - logoW - metaW;
            DocxTable headerTbl = logoImg != null
                ? doc.AddTable(new[] { logoW, leftW, metaW }, false)
                : doc.AddTable(new[] { leftW, metaW }, false);
            headerTbl.CellPaddingTopBottom = 40;
            headerTbl.CellPaddingLeftRight = 60;

            DocxRow hRow = new DocxRow();
            if (logoImg != null)
            {
                DocxCell cLogo = new DocxCell(logoW, null, "center");
                DocxParagraph pLogo = cLogo.AddParagraph("center", 0, 0);
                pLogo.Image = logoImg;
                hRow.Cells.Add(cLogo);
            }

            DocxCell cLeft = new DocxCell(leftW, null, "center");
            cLeft.AddParagraph("left", 0, 30).AddRun(HoaDonPrinter.TenDonVi, 11, true, false, "142341");
            cLeft.AddParagraph("left", 0, 20).AddRun(HoaDonPrinter.DiaChiDonVi, 9.5);
            cLeft.AddParagraph("left", 0, 20).AddRun(HoaDonPrinter.DienThoaiDonVi, 9.5);
            cLeft.AddParagraph("left", 0, 0).AddRun(HoaDonPrinter.WebsiteDonVi, 9.5);
            hRow.Cells.Add(cLeft);

            string ngayLapText = duLieu.NgayLapHoaDon.HasValue
                ? duLieu.NgayLapHoaDon.Value.ToString("dd/MM/yyyy")
                : DateTime.Today.ToString("dd/MM/yyyy");

            DocxCell cRight = new DocxCell(metaW, "F8FAFE", "center")
            {
                HasCustomBorder = true,
                CustomBorderColor = "7A90A8",
                CustomBorderSize = 6
            };
            DocxParagraph pMaHD = cRight.AddParagraph("left", 20, 30);
            pMaHD.AddRun("Mã hóa đơn: ", 9.5, true);
            pMaHD.AddRun(string.IsNullOrWhiteSpace(duLieu.MaHoaDon) ? "---" : duLieu.MaHoaDon, 10, true, false, "143C82");

            DocxParagraph pNgayLap = cRight.AddParagraph("left", 10, 30);
            pNgayLap.AddRun("Ngày lập: ", 9.5, true);
            pNgayLap.AddRun(ngayLapText, 9.5);

            DocxParagraph pKyHieu = cRight.AddParagraph("left", 10, 20);
            pKyHieu.AddRun("Ký hiệu: ", 9.5, true);
            pKyHieu.AddRun(GiaTriAnToan(duLieu.MaHocKy), 9.5);

            hRow.Cells.Add(cRight);
            headerTbl.Rows.Add(hRow);

            doc.AddHorizontalRule("28384D");

            // 2. Tiêu đề hóa đơn
            doc.AddParagraph("center", 80, 30).AddRun("HÓA ĐƠN THU HỌC PHÍ", 16, true, false, "142341");
            doc.AddParagraph("center", 0, 140).AddRun(
                HoaDonPrinter.DinhDangNgayThangNam(HoaDonPrinter.LayNgayHienThiHoaDon(duLieu)),
                10.5, false, true, "333333");

            // 3. Thông tin sinh viên (2 cột)
            string tenHocKy = string.IsNullOrWhiteSpace(duLieu.TenHocKy)
                ? ("Học kỳ " + duLieu.SoHocKy)
                : duLieu.TenHocKy;
            string namHoc = string.IsNullOrWhiteSpace(duLieu.NamHoc) ? "---" : duLieu.NamHoc;

            int halfW = totalW / 2;
            DocxTable infoTbl = doc.AddTable(new[] { halfW, totalW - halfW }, false);
            infoTbl.CellPaddingTopBottom = 35;
            infoTbl.CellPaddingLeftRight = 60;

            ThemDongThongTinWord(infoTbl, halfW, totalW - halfW, "Mã sinh viên: ", GiaTriAnToan(duLieu.SinhVien.MaSV), true, "Học kỳ: ", tenHocKy);
            ThemDongThongTinWord(infoTbl, halfW, totalW - halfW, "Họ và tên: ", GiaTriAnToan(duLieu.SinhVien.HoTen), true, "Năm học: ", namHoc);
            ThemDongThongTinWord(infoTbl, halfW, totalW - halfW, "Giới tính: ", GiaTriAnToan(duLieu.SinhVien.GioiTinh), false, "Khoa: ", GiaTriAnToan(duLieu.SinhVien.Khoa));
            ThemDongThongTinWord(infoTbl, halfW, totalW - halfW, "Ngày sinh: ", GiaTriAnToan(duLieu.SinhVien.NgaySinh), false, "Ngành: ", GiaTriAnToan(duLieu.SinhVien.Nganh));
            ThemDongThongTinWord(infoTbl, halfW, totalW - halfW, "Lớp: ", GiaTriAnToan(duLieu.SinhVien.Lop), false, "Chuyên ngành: ", GiaTriAnToan(duLieu.SinhVien.ChuyenNganh));

            doc.AddParagraph("left", 40, 40);

            // 4. Bảng chi tiết khoản thu
            int wStt = 760;
            int wSoLuong = 1350;
            int wDonGia = 1850;
            int wThanhTien = 1950;
            int wNoiDung = totalW - wStt - wSoLuong - wDonGia - wThanhTien;
            int[] colW = { wStt, wNoiDung, wSoLuong, wDonGia, wThanhTien };

            DocxTable detailTbl = doc.AddTable(colW, true, "8D9DB0", 4);
            detailTbl.CellPaddingTopBottom = 65;
            detailTbl.CellPaddingLeftRight = 90;

            // Header
            DocxRow dHead = new DocxRow(true);
            string[] headers = { "STT", "Nội dung khoản thu", "Số lượng", "Đơn giá (VNĐ)", "Thành tiền (VNĐ)" };
            for (int i = 0; i < headers.Length; i++)
            {
                DocxCell hc = new DocxCell(colW[i], "E8F0FA", "center");
                hc.AddParagraph("center", 20, 20).AddRun(headers[i], 10.5, true, false, "142341");
                dHead.Cells.Add(hc);
            }
            detailTbl.Rows.Add(dHead);

            List<DongChiTietHoaDon> dongChiTiet = HoaDonPrinter.TaoDanhSachDongHoaDon(duLieu);
            foreach (DongChiTietHoaDon item in dongChiTiet)
            {
                DocxRow dr = new DocxRow();

                DocxCell c0 = new DocxCell(colW[0], null, "center");
                c0.AddParagraph("center", 20, 20).AddRun(item.STT.ToString(), 10.5);
                dr.Cells.Add(c0);

                DocxCell c1 = new DocxCell(colW[1], null, "center");
                c1.AddParagraph("left", 20, 20).AddRun(item.NoiDung, 10.5);
                dr.Cells.Add(c1);

                DocxCell c2 = new DocxCell(colW[2], null, "center");
                c2.AddParagraph("center", 20, 20).AddRun(item.SoLuongHienThi, 10.5);
                dr.Cells.Add(c2);

                DocxCell c3 = new DocxCell(colW[3], null, "center");
                c3.AddParagraph("right", 20, 20).AddRun(string.Format("{0:N0}", item.DonGia), 10.5);
                dr.Cells.Add(c3);

                DocxCell c4 = new DocxCell(colW[4], null, "center");
                c4.AddParagraph("right", 20, 20).AddRun(string.Format("{0:N0}", item.ThanhTien), 10.5, true);
                dr.Cells.Add(c4);

                detailTbl.Rows.Add(dr);
            }

            // Dòng tổng hợp
            int sumLeftW = wStt + wNoiDung + wSoLuong + wDonGia;
            DocxRow rCong = new DocxRow();
            DocxCell cCongLbl = new DocxCell(sumLeftW, "F5F8FD", "center", 4);
            cCongLbl.AddParagraph("right", 25, 25).AddRun("Tổng học phí & phụ phí:", 10.5, false, false, "142341");
            rCong.Cells.Add(cCongLbl);
            DocxCell cCongVal = new DocxCell(wThanhTien, "F5F8FD", "center");
            cCongVal.AddParagraph("right", 25, 25).AddRun(string.Format("{0:N0} đ", duLieu.TongPhaiThu), 10.5, true, false, "000000");
            rCong.Cells.Add(cCongVal);
            detailTbl.Rows.Add(rCong);

            DocxRow rTong = new DocxRow();
            DocxCell cTongLbl = new DocxCell(sumLeftW, "E8F0FA", "center", 4);
            cTongLbl.AddParagraph("right", 30, 30).AddRun("Tổng tiền thanh toán:", 11, true, false, "142341");
            rTong.Cells.Add(cTongLbl);
            DocxCell cTongVal = new DocxCell(wThanhTien, "E8F0FA", "center");
            cTongVal.AddParagraph("right", 30, 30).AddRun(string.Format("{0:N0} đ", duLieu.TongPhaiThu), 11, true, false, "142341");
            rTong.Cells.Add(cTongVal);
            detailTbl.Rows.Add(rTong);

            DocxRow rBangChu = new DocxRow();
            DocxCell cBangChu = new DocxCell(totalW, "D7E4F2", "center", 5);
            DocxParagraph pBc = cBangChu.AddParagraph("left", 35, 35);
            pBc.AddRun("Số tiền phải thu (viết bằng chữ): ", 10.5, true, false, "142341");
            pBc.AddRun(TienBangChuHelper.ChuyenSangChu(duLieu.TongPhaiThu), 10.5, true, true, "142341");
            rBangChu.Cells.Add(cBangChu);
            detailTbl.Rows.Add(rBangChu);

            doc.AddParagraph("left", 140, 40);

            // 5. Chữ ký & Khung xác nhận trạng thái thanh toán
            int signLeftW = 4600;
            int signGapW = 900;
            int signRightW = totalW - signLeftW - signGapW;
            DocxTable signTbl = doc.AddTable(new[] { signLeftW, signGapW, signRightW }, false);
            signTbl.CellPaddingTopBottom = 40;
            signTbl.CellPaddingLeftRight = 80;

            DocxRow sRow = new DocxRow();

            DocxCell scLeft = new DocxCell(signLeftW, null, "top");
            scLeft.AddParagraph("center", 0, 20).AddRun("Người nộp tiền", 11, true);
            scLeft.AddParagraph("center", 0, 600).AddRun("(Ký, ghi rõ họ và tên)", 9.5, false, true);
            scLeft.AddParagraph("center", 0, 20).AddRun(GiaTriAnToan(duLieu.SinhVien.HoTen), 10.5, true);
            sRow.Cells.Add(scLeft);

            sRow.Cells.Add(new DocxCell(signGapW, null, "top"));

            bool daTT = HoaDonPrinter.DaThanhToan(duLieu);
            string stampColor = daTT ? "147D41" : "BE4123";
            string stampBg = daTT ? "F0FCF5" : "FFF6F2";

            DocxCell scRight = new DocxCell(signRightW, stampBg, "top")
            {
                HasCustomBorder = true,
                CustomBorderColor = stampColor,
                CustomBorderSize = 10
            };
            scRight.AddParagraph("center", 20, 20).AddRun("Người lập hóa đơn", 11, true);
            scRight.AddParagraph("center", 0, 60).AddRun("(Ký, ghi rõ họ và tên)", 9.5, false, true);
            scRight.AddParagraph("center", 20, 60).AddRun(daTT ? "ĐÃ THANH TOÁN" : "CHƯA THANH TOÁN", 11, true, false, stampColor);

            string maGD = string.IsNullOrWhiteSpace(duLieu.MaThanhToan) ? "---" : duLieu.MaThanhToan;
            string ngayTT = string.IsNullOrWhiteSpace(duLieu.NgayDong) ? "Chưa thanh toán" : duLieu.NgayDong;
            string soTienTT = daTT
                ? string.Format("{0:N0} đ", duLieu.SoTienDaThanhToan > 0m ? duLieu.SoTienDaThanhToan : duLieu.TongPhaiThu)
                : "0 đ";
            string phuongThuc = string.IsNullOrWhiteSpace(duLieu.PhuongThucThanhToan) ? "Chưa thanh toán" : duLieu.PhuongThucThanhToan;

            ThemDongStamp(scRight, "Mã giao dịch: ", maGD, true);
            ThemDongStamp(scRight, "Ngày thanh toán: ", ngayTT, false);
            ThemDongStamp(scRight, "Số tiền thanh toán: ", soTienTT, true);
            ThemDongStamp(scRight, "Phương thức TT: ", phuongThuc, false);

            sRow.Cells.Add(scRight);
            signTbl.Rows.Add(sRow);

            // Chân trang ngày xuất
            doc.AddParagraph("left", 160, 0).AddRun(
                string.Format("Ngày xuất file: {0:dd/MM/yyyy HH:mm}", thoiGianXuat),
                9, false, true, "666666");

            doc.Save(filePath);
        }

        private static void ThemDongThongTinWord(
            DocxTable tbl,
            int wLeft,
            int wRight,
            string l1,
            string v1,
            bool boldV1,
            string l2,
            string v2)
        {
            DocxRow r = new DocxRow();

            DocxCell c1 = new DocxCell(wLeft, null, "center");
            DocxParagraph p1 = c1.AddParagraph("left", 10, 10);
            p1.AddRun(l1, 10.5, true);
            p1.AddRun(v1, 10.5, boldV1);
            r.Cells.Add(c1);

            DocxCell c2 = new DocxCell(wRight, null, "center");
            DocxParagraph p2 = c2.AddParagraph("left", 10, 10);
            p2.AddRun(l2, 10.5, true);
            p2.AddRun(v2, 10.5);
            r.Cells.Add(c2);

            tbl.Rows.Add(r);
        }

        private static void ThemDongStamp(DocxCell cell, string label, string value, bool boldValue)
        {
            DocxParagraph p = cell.AddParagraph("left", 10, 20);
            p.AddRun(label, 9.5);
            p.AddRun(value, 9.5, boldValue);
        }

        private static string GiaTriAnToan(string text)
        {
            return string.IsNullOrWhiteSpace(text) ? "---" : text.Trim();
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
    }
}
