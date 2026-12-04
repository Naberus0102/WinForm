using System;
using System.Collections.Generic;
using System.Data;
using System.Diagnostics;
using System.IO;
using System.Windows.Forms;

namespace QuanLyHocPhiSV.Reports
{
    public static class ThongKeExcelExporter
    {
        /// <summary>
        /// Xuất báo cáo thống kê ra file Microsoft Excel chuẩn OOXML (.xlsx) thuần .NET (không cần NuGet hay COM Excel),
        /// hỗ trợ đầy đủ tiếng Việt UTF-8, định dạng màu sắc, kẻ khung, gộp ô và kiểu dữ liệu số/tiền tệ/phần trăm.
        /// </summary>
        public static bool XuatFileExcel(DuLieuBaoCaoThongKe baoCao, IWin32Window owner)
        {
            if (baoCao == null)
            {
                MessageBox.Show(
                    owner,
                    "Chưa có dữ liệu báo cáo thống kê để xuất Excel.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return false;
            }

            string tenFileMacDinh = ThongKePrinter.TaoTenFileAnToan(
                string.Format("{0}_{1:yyyyMMdd_HHmm}.xlsx", baoCao.MaFilePrefix, DateTime.Now));

            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Xuất phiếu thống kê ra file Excel (.xlsx)";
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
                    GhiFileXlsx(baoCao, duongDan, DateTime.Now);

                    DialogResult moFile = MessageBox.Show(
                        owner,
                        "Xuất file Excel (.xlsx) phiếu thống kê thành công!\n\nĐường dẫn: " + duongDan + "\n\nBạn có muốn mở tệp Excel ngay bây giờ không?",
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
                        "Lỗi khi xuất file Excel.\n\nChi tiết: " + ex.Message,
                        "Lỗi xuất Excel",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                    return false;
                }
            }
        }

        public static void GhiFileXlsx(DuLieuBaoCaoThongKe baoCao, string filePath, DateTime thoiGianXuat)
        {
            if (baoCao == null)
            {
                throw new ArgumentNullException("baoCao");
            }

            List<XlsxWorksheetBuilder> sheets = new List<XlsxWorksheetBuilder>();
            sheets.Add(TaoSheetChinh(baoCao, thoiGianXuat));

            if (baoCao.BangPhuPhuongThuc != null && baoCao.BangPhuPhuongThuc.Rows.Count > 0)
            {
                sheets.Add(TaoSheetPhuongThuc(baoCao, thoiGianXuat));
            }

            OoxmlXlsxWriter.SaveWorkbook(filePath, sheets);
        }

        private static XlsxWorksheetBuilder TaoSheetChinh(DuLieuBaoCaoThongKe baoCao, DateTime thoiGianXuat)
        {
            int colCount = Math.Max(6, baoCao.DanhSachCot.Count);
            XlsxWorksheetBuilder ws = new XlsxWorksheetBuilder("BaoCaoThongKe", true);

            double[] widths = new double[colCount];
            for (int i = 0; i < colCount; i++)
            {
                if (i < baoCao.DanhSachCot.Count)
                {
                    widths[i] = Math.Max(8.0, Math.Round(baoCao.DanhSachCot[i].ExcelWidth / 5.5, 1));
                }
                else
                {
                    widths[i] = 16.0;
                }
            }
            ws.SetColumnWidths(widths);

            // Tiêu đề đơn vị & Báo cáo
            ws.AddMergedStringRow(22, 1, colCount, XlsxStyle.TenDonVi, ThongKePrinter.TenDonVi);
            ws.AddMergedStringRow(18, 1, colCount, XlsxStyle.FooterItalic,
                ThongKePrinter.DiaChiDonVi + "  |  ĐT: 02253735931");
            ws.AddBlankRow(8);
            ws.AddMergedStringRow(28, 1, colCount, XlsxStyle.TieuDe, baoCao.TenBaoCao);
            ws.AddMergedStringRow(20, 1, colCount, XlsxStyle.SubTitle,
                string.Format("Thời gian lập báo cáo: {0:dd/MM/yyyy HH:mm}  |  Khoảng thời gian thống kê: {1}",
                    baoCao.ThoiGianLap,
                    baoCao.MoTaBoLoc.KhoangThoiGian));
            ws.AddBlankRow(8);

            // Khu vực I: Phạm vi & điều kiện lọc
            ws.AddMergedStringRow(22, 1, colCount, XlsxStyle.SectionHeader, "I. PHẠM VI & ĐIỀU KIỆN LỌC THỐNG KÊ");
            ThemDongMetaHaiCap(ws, colCount, "Khoa / Viện:", baoCao.MoTaBoLoc.TenKhoa, "Năm học:", baoCao.MoTaBoLoc.NamHoc);
            ThemDongMetaHaiCap(ws, colCount, "Ngành:", baoCao.MoTaBoLoc.TenNganh, "Học kỳ:", baoCao.MoTaBoLoc.TenHocKy);
            ThemDongMetaHaiCap(ws, colCount, "Chuyên ngành:", baoCao.MoTaBoLoc.TenChuyenNganh, "Trạng thái thanh toán:", baoCao.MoTaBoLoc.TrangThai);
            ThemDongMetaHaiCap(ws, colCount, "Phương thức TT:", baoCao.MoTaBoLoc.PhuongThuc, "Khoảng thời gian:", baoCao.MoTaBoLoc.KhoangThoiGian);
            ws.AddBlankRow(8);

            // Khu vực II: Chỉ số tổng quan KPI
            ws.AddMergedStringRow(22, 1, colCount, XlsxStyle.SectionHeader, "II. CHỈ SỐ TỔNG QUAN (KHÔNG ĐẾM TRÙNG SINH VIÊN GIỮA CÁC HỌC KỲ)");
            ThemDongMetaSoHaiCap(ws, colCount,
                "Tổng số sinh viên:", baoCao.TongQuan.TongSinhVien, XlsxStyle.KpiNumber,
                "Số hóa đơn đã thanh toán:", baoCao.TongQuan.SoHoaDonDaThanhToan, XlsxStyle.KpiNumber);
            ThemDongMetaChuoiVaSo(ws, colCount,
                "SV đã thanh toán:", string.Format("{0:N0} SV ({1:0.0}%)", baoCao.TongQuan.SoSVDaThanhToan, baoCao.TongQuan.TyLeDaThanhToan),
                "Số hóa đơn chưa thanh toán:", baoCao.TongQuan.SoHoaDonChuaThanhToan, XlsxStyle.KpiNumber);
            ThemDongMetaChuoiVaSo(ws, colCount,
                "SV chưa thanh toán:", string.Format("{0:N0} SV ({1:0.0}%)", baoCao.TongQuan.SoSVChuaThanhToan, baoCao.TongQuan.TyLeChuaThanhToan),
                "Số giao dịch thanh toán:", baoCao.TongQuan.SoGiaoDich, XlsxStyle.KpiNumber);
            ThemDongMetaChuoiVaSo(ws, colCount,
                "Tổng tiền bằng chữ:", TienBangChuHelper.ChuyenSangChu(baoCao.TongQuan.TongTienDaThu),
                "Tổng số tiền đã thu (VNĐ):", baoCao.TongQuan.TongTienDaThu, XlsxStyle.KpiMoney);
            ws.AddBlankRow(10);

            // Khu vực III: Bảng số liệu thống kê chi tiết
            ws.AddMergedStringRow(22, 1, colCount, XlsxStyle.SectionHeader, "III. BẢNG SỐ LIỆU THỐNG KÊ CHI TIẾT");

            XlsxRowData headerRow = ws.AddRow(28);
            for (int i = 0; i < baoCao.DanhSachCot.Count; i++)
            {
                ws.AddStringCell(headerRow, i + 1, XlsxStyle.TableHeader, baoCao.DanhSachCot[i].Header);
            }

            if (baoCao.DanhSachHang.Count == 0)
            {
                ws.AddMergedStringRow(24, 1, colCount, XlsxStyle.SubTitle, "Không có dữ liệu phù hợp với bộ lọc đã chọn.");
            }
            else
            {
                foreach (HangBaoCaoThongKe hang in baoCao.DanhSachHang)
                {
                    XlsxRowData row = ws.AddRow(hang.LaDongTongCong ? 24 : 22);
                    for (int i = 0; i < baoCao.DanhSachCot.Count; i++)
                    {
                        CotBaoCaoThongKe col = baoCao.DanhSachCot[i];
                        object raw = (hang.GiaTriGoc != null && i < hang.GiaTriGoc.Length) ? hang.GiaTriGoc[i] : "";
                        ThemCellDuLieu(ws, row, i + 1, col.LoaiGiaTri, raw, hang.LaDongTongCong, i == 0);
                    }
                }
            }

            // Chữ ký & Ngày xuất
            ws.AddBlankRow(14);
            int signStartCol = Math.Max(2, colCount - 2);

            XlsxRowData rDate = ws.AddRow(20);
            ws.AddMergedStringCells(rDate, signStartCol, colCount, XlsxStyle.SignItalic,
                string.Format("Hải Phòng, ngày {0:00} tháng {1:00} năm {2:0000}", baoCao.ThoiGianLap.Day, baoCao.ThoiGianLap.Month, baoCao.ThoiGianLap.Year));

            XlsxRowData rSignTitle = ws.AddRow(20);
            ws.AddMergedStringCells(rSignTitle, signStartCol, colCount, XlsxStyle.SignBold, "NGƯỜI LẬP BÁO CÁO");

            XlsxRowData rSignNote = ws.AddRow(18);
            ws.AddMergedStringCells(rSignNote, signStartCol, colCount, XlsxStyle.SignItalic, "(Ký, ghi rõ họ và tên)");

            ws.AddBlankRow(24);
            ws.AddMergedStringRow(18, 1, colCount, XlsxStyle.FooterItalic,
                string.Format("Ngày xuất file: {0:dd/MM/yyyy HH:mm}", thoiGianXuat));

            return ws;
        }

        private static XlsxWorksheetBuilder TaoSheetPhuongThuc(DuLieuBaoCaoThongKe baoCao, DateTime thoiGianXuat)
        {
            XlsxWorksheetBuilder ws = new XlsxWorksheetBuilder("PhuongThucThanhToan", false);
            ws.SetColumnWidths(8, 32, 18, 26);

            ws.AddMergedStringRow(26, 1, 4, XlsxStyle.TieuDe, "TỔNG HỢP THEO PHƯƠNG THỨC THANH TOÁN");
            ws.AddBlankRow(8);

            XlsxRowData header = ws.AddRow(26);
            ws.AddStringCell(header, 1, XlsxStyle.TableHeader, "STT");
            ws.AddStringCell(header, 2, XlsxStyle.TableHeader, "Phương thức thanh toán");
            ws.AddStringCell(header, 3, XlsxStyle.TableHeader, "Số giao dịch");
            ws.AddStringCell(header, 4, XlsxStyle.TableHeader, "Tổng tiền thu (VNĐ)");

            int stt = 1;
            int sumGD = 0;
            decimal sumTien = 0m;
            foreach (DataRow r in baoCao.BangPhuPhuongThuc.Rows)
            {
                int soGD = Convert.ToInt32(r["SoGiaoDich"]);
                decimal tien = Convert.ToDecimal(r["TongTienThu"]);
                sumGD += soGD;
                sumTien += tien;

                XlsxRowData row = ws.AddRow(22);
                ws.AddNumberCell(row, 1, XlsxStyle.CellCenter, stt++);
                ws.AddStringCell(row, 2, XlsxStyle.CellLeft, r["PhuongThuc"].ToString());
                ws.AddNumberCell(row, 3, XlsxStyle.CellInt, soGD);
                ws.AddNumberCell(row, 4, XlsxStyle.CellMoney, tien);
            }

            XlsxRowData total = ws.AddRow(24);
            ws.AddStringCell(total, 1, XlsxStyle.TotalCenter, "");
            ws.AddStringCell(total, 2, XlsxStyle.TotalLeft, "TỔNG CỘNG");
            ws.AddNumberCell(total, 3, XlsxStyle.TotalInt, sumGD);
            ws.AddNumberCell(total, 4, XlsxStyle.TotalMoney, sumTien);

            ws.AddBlankRow(12);
            ws.AddMergedStringRow(18, 1, 4, XlsxStyle.FooterItalic,
                string.Format("Ngày xuất file: {0:dd/MM/yyyy HH:mm}", thoiGianXuat));

            return ws;
        }

        private static void ThemCellDuLieu(
            XlsxWorksheetBuilder ws,
            XlsxRowData row,
            int colIdx,
            LoaiGiaTriCot loai,
            object raw,
            bool isTotal,
            bool isSttColumn)
        {
            if (raw == null || raw == DBNull.Value || (raw is string && string.IsNullOrEmpty((string)raw)))
            {
                ws.AddStringCell(row, colIdx, isTotal ? XlsxStyle.TotalCenter : XlsxStyle.CellCenter, "");
                return;
            }

            switch (loai)
            {
                case LoaiGiaTriCot.Integer:
                    ws.AddNumberCell(
                        row,
                        colIdx,
                        isTotal ? XlsxStyle.TotalInt : (isSttColumn ? XlsxStyle.CellCenter : XlsxStyle.CellInt),
                        Convert.ToDecimal(raw));
                    break;
                case LoaiGiaTriCot.DecimalMoney:
                    ws.AddNumberCell(row, colIdx, isTotal ? XlsxStyle.TotalMoney : XlsxStyle.CellMoney, Convert.ToDecimal(raw));
                    break;
                case LoaiGiaTriCot.Percent:
                    ws.AddNumberCell(row, colIdx, isTotal ? XlsxStyle.TotalPercent : XlsxStyle.CellPercent, Convert.ToDecimal(raw) / 100m);
                    break;
                case LoaiGiaTriCot.CenterText:
                    ws.AddStringCell(row, colIdx, isTotal ? XlsxStyle.TotalCenter : XlsxStyle.CellCenter, raw.ToString());
                    break;
                default:
                    ws.AddStringCell(row, colIdx, isTotal ? XlsxStyle.TotalLeft : XlsxStyle.CellLeft, raw.ToString());
                    break;
            }
        }

        private static void TinhKhoangCotMeta(
            int colCount,
            out int lLblEnd,
            out int lValStart,
            out int lValEnd,
            out int rLblStart,
            out int rLblEnd,
            out int rValStart)
        {
            int leftSplit = colCount / 2;
            lLblEnd = leftSplit >= 4 ? 2 : 1;
            lValStart = lLblEnd + 1;
            lValEnd = leftSplit;

            int rightSpan = colCount - leftSplit;
            rLblStart = leftSplit + 1;
            rLblEnd = leftSplit + (rightSpan >= 4 ? 2 : 1);
            rValStart = rLblEnd + 1;
        }

        private static void ThemDongMetaHaiCap(XlsxWorksheetBuilder ws, int colCount, string l1, string v1, string l2, string v2)
        {
            int lLblEnd, lValStart, lValEnd, rLblStart, rLblEnd, rValStart;
            TinhKhoangCotMeta(colCount, out lLblEnd, out lValStart, out lValEnd, out rLblStart, out rLblEnd, out rValStart);

            XlsxRowData row = ws.AddRow(22);
            ws.AddMergedStringCells(row, 1, lLblEnd, XlsxStyle.MetaLabel, l1);
            ws.AddMergedStringCells(row, lValStart, lValEnd, XlsxStyle.MetaValue, v1 ?? "");
            ws.AddMergedStringCells(row, rLblStart, rLblEnd, XlsxStyle.MetaLabel, l2);
            ws.AddMergedStringCells(row, rValStart, colCount, XlsxStyle.MetaValue, v2 ?? "");
        }

        private static void ThemDongMetaSoHaiCap(
            XlsxWorksheetBuilder ws,
            int colCount,
            string l1,
            decimal v1,
            XlsxStyle style1,
            string l2,
            decimal v2,
            XlsxStyle style2)
        {
            int lLblEnd, lValStart, lValEnd, rLblStart, rLblEnd, rValStart;
            TinhKhoangCotMeta(colCount, out lLblEnd, out lValStart, out lValEnd, out rLblStart, out rLblEnd, out rValStart);

            XlsxRowData row = ws.AddRow(22);
            ws.AddMergedStringCells(row, 1, lLblEnd, XlsxStyle.MetaLabel, l1);
            ws.AddMergedNumberCells(row, lValStart, lValEnd, style1, v1);
            ws.AddMergedStringCells(row, rLblStart, rLblEnd, XlsxStyle.MetaLabel, l2);
            ws.AddMergedNumberCells(row, rValStart, colCount, style2, v2);
        }

        private static void ThemDongMetaChuoiVaSo(
            XlsxWorksheetBuilder ws,
            int colCount,
            string l1,
            string v1,
            string l2,
            decimal v2,
            XlsxStyle style2)
        {
            int lLblEnd, lValStart, lValEnd, rLblStart, rLblEnd, rValStart;
            TinhKhoangCotMeta(colCount, out lLblEnd, out lValStart, out lValEnd, out rLblStart, out rLblEnd, out rValStart);

            XlsxRowData row = ws.AddRow(22);
            ws.AddMergedStringCells(row, 1, lLblEnd, XlsxStyle.MetaLabel, l1);
            ws.AddMergedStringCells(row, lValStart, lValEnd, XlsxStyle.MetaValue, v1 ?? "");
            ws.AddMergedStringCells(row, rLblStart, rLblEnd, XlsxStyle.MetaLabel, l2);
            ws.AddMergedNumberCells(row, rValStart, colCount, style2, v2);
        }
    }
}
