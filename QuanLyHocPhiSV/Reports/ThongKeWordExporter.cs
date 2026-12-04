using System;
using System.Data;
using System.Diagnostics;
using System.IO;
using System.Windows.Forms;

namespace QuanLyHocPhiSV.Reports
{
    /// <summary>
    /// Xuất phiếu báo cáo thống kê ra file Microsoft Word (.docx) chuẩn OOXML thuần .NET.
    /// </summary>
    public static class ThongKeWordExporter
    {
        public static bool XuatFileWord(DuLieuBaoCaoThongKe baoCao, IWin32Window owner)
        {
            if (baoCao == null)
            {
                MessageBox.Show(
                    owner,
                    "Chưa có dữ liệu báo cáo thống kê để xuất Word.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return false;
            }

            string tenFileMacDinh = ThongKePrinter.TaoTenFileAnToan(
                string.Format("{0}_{1:yyyyMMdd_HHmm}.docx", baoCao.MaFilePrefix, DateTime.Now));

            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Title = "Xuất phiếu thống kê ra file Word (.docx)";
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
                    GhiFileDocx(baoCao, duongDan, DateTime.Now);

                    DialogResult moFile = MessageBox.Show(
                        owner,
                        "Xuất file Word (.docx) phiếu thống kê thành công!\n\nĐường dẫn: " + duongDan + "\n\nBạn có muốn mở tệp Word ngay bây giờ không?",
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
                        "Lỗi khi xuất file Word.\n\nChi tiết: " + ex.Message,
                        "Lỗi xuất Word",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Error);
                    return false;
                }
            }
        }

        public static void GhiFileDocx(DuLieuBaoCaoThongKe baoCao, string filePath, DateTime thoiGianXuat)
        {
            if (baoCao == null)
            {
                throw new ArgumentNullException("baoCao");
            }

            OoxmlDocxBuilder doc = new OoxmlDocxBuilder(true, 640); // A4 Ngang
            int totalW = doc.ContentWidthTwips; // 16838 - 1280 = 15558 twips

            // 1. Đầu trang: Đơn vị bên trái + Quốc hiệu tiêu ngữ bên phải
            int leftW = (int)(totalW * 0.54);
            int rightW = totalW - leftW;
            DocxTable headerTbl = doc.AddTable(new[] { leftW, rightW }, false);
            headerTbl.CellPaddingTopBottom = 30;
            headerTbl.CellPaddingLeftRight = 60;

            DocxRow hRow = new DocxRow();
            DocxCell cLeft = new DocxCell(leftW, null, "top");
            cLeft.AddParagraph("left", 0, 20).AddRun(ThongKePrinter.TenDonVi, 11, true, false, "142341");
            cLeft.AddParagraph("left", 0, 15).AddRun(ThongKePrinter.DiaChiDonVi, 9.5);
            cLeft.AddParagraph("left", 0, 0).AddRun(ThongKePrinter.LienHeDonVi, 9.5);
            hRow.Cells.Add(cLeft);

            DocxCell cRight = new DocxCell(rightW, null, "top");
            cRight.AddParagraph("center", 0, 15).AddRun("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", 10.5, true);
            cRight.AddParagraph("center", 0, 25).AddRun("Độc lập - Tự do - Hạnh phúc", 10, true, false, "000000", true);
            cRight.AddParagraph("center", 0, 0).AddRun(
                string.Format("Hải Phòng, ngày {0:00} tháng {1:00} năm {2:0000}",
                    baoCao.ThoiGianLap.Day, baoCao.ThoiGianLap.Month, baoCao.ThoiGianLap.Year),
                9.5, false, true);
            hRow.Cells.Add(cRight);
            headerTbl.Rows.Add(hRow);

            doc.AddHorizontalRule("28384D");

            // 2. Tên báo cáo & thời gian lập
            doc.AddParagraph("center", 60, 25).AddRun(baoCao.TenBaoCao, 14.5, true, false, "142341");
            doc.AddParagraph("center", 0, 100).AddRun(
                string.Format("Thời gian lập báo cáo: {0:dd/MM/yyyy HH:mm}  |  Khoảng thời gian thống kê: {1}",
                    baoCao.ThoiGianLap,
                    baoCao.MoTaBoLoc.KhoangThoiGian),
                9.5, false, true, "333333");

            // 3. Khối phạm vi & điều kiện lọc (2 hàng x 3 cột)
            int fCol1 = totalW / 3;
            int fCol2 = totalW / 3;
            int fCol3 = totalW - fCol1 - fCol2;
            DocxTable filterTbl = doc.AddTable(new[] { fCol1, fCol2, fCol3 }, true, "B5C0D0", 4);
            filterTbl.CellPaddingTopBottom = 45;
            filterTbl.CellPaddingLeftRight = 80;

            DocxRow fRow1 = new DocxRow();
            fRow1.Cells.Add(TaoCellFilter(fCol1, "Khoa/Viện: ", baoCao.MoTaBoLoc.TenKhoa));
            fRow1.Cells.Add(TaoCellFilter(fCol2, "Ngành: ", baoCao.MoTaBoLoc.TenNganh));
            fRow1.Cells.Add(TaoCellFilter(fCol3, "Chuyên ngành: ", baoCao.MoTaBoLoc.TenChuyenNganh));
            filterTbl.Rows.Add(fRow1);

            DocxRow fRow2 = new DocxRow();
            fRow2.Cells.Add(TaoCellFilter(fCol1, "Năm học / Học kỳ: ",
                string.Format("{0} - {1}", baoCao.MoTaBoLoc.NamHoc, baoCao.MoTaBoLoc.TenHocKy)));
            fRow2.Cells.Add(TaoCellFilter(fCol2, "Trạng thái TT: ", baoCao.MoTaBoLoc.TrangThai));
            fRow2.Cells.Add(TaoCellFilter(fCol3, "Phương thức TT: ", baoCao.MoTaBoLoc.PhuongThuc));
            filterTbl.Rows.Add(fRow2);

            doc.AddParagraph("left", 40, 40);

            // 4. Khối 6 chỉ số tổng quan KPI
            int[] kpiWidths = ChiaCotDeu(totalW, 6);
            DocxTable kpiTbl = doc.AddTable(kpiWidths, true, "B5C0D0", 4);
            kpiTbl.CellPaddingTopBottom = 50;
            kpiTbl.CellPaddingLeftRight = 60;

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
                string.Format("{0:N0} SV", baoCao.TongQuan.TongSinhVien),
                string.Format("{0:N0} ({1:0.0}%)", baoCao.TongQuan.SoSVDaThanhToan, baoCao.TongQuan.TyLeDaThanhToan),
                string.Format("{0:N0} ({1:0.0}%)", baoCao.TongQuan.SoSVChuaThanhToan, baoCao.TongQuan.TyLeChuaThanhToan),
                string.Format("{0:N0} / {1:N0} HĐ", baoCao.TongQuan.SoHoaDonDaThanhToan, baoCao.TongQuan.SoHoaDonChuaThanhToan),
                string.Format("{0:N0} GD", baoCao.TongQuan.SoGiaoDich),
                string.Format("{0:N0} đ", baoCao.TongQuan.TongTienDaThu)
            };
            string[] kpiColors = { "191970", "228B22", "B22222", "2F4F4F", "4169E1", "8B0000" };

            DocxRow kRow = new DocxRow();
            for (int i = 0; i < 6; i++)
            {
                DocxCell kc = new DocxCell(kpiWidths[i], "F5F8FD", "center");
                kc.AddParagraph("center", 10, 20).AddRun(kpiTitles[i], 8.5, false, false, "333333");
                kc.AddParagraph("center", 0, 10).AddRun(kpiValues[i], 10.5, true, false, kpiColors[i]);
                kRow.Cells.Add(kc);
            }
            kpiTbl.Rows.Add(kRow);

            doc.AddParagraph("left", 50, 50);

            // 5. Bảng số liệu thống kê chi tiết
            int[] dataWidths = TinhDoRongCotTwips(baoCao, totalW);
            DocxTable dataTbl = doc.AddTable(dataWidths, true, "8D9DB0", 4);
            dataTbl.CellPaddingTopBottom = 55;
            dataTbl.CellPaddingLeftRight = 70;

            DocxRow dHead = new DocxRow(true);
            for (int i = 0; i < baoCao.DanhSachCot.Count; i++)
            {
                DocxCell hc = new DocxCell(dataWidths[i], "1E447A", "center");
                hc.AddParagraph("center", 20, 20).AddRun(baoCao.DanhSachCot[i].Header, 9.5, true, false, "FFFFFF");
                dHead.Cells.Add(hc);
            }
            dataTbl.Rows.Add(dHead);

            if (baoCao.DanhSachHang.Count == 0)
            {
                DocxRow emptyRow = new DocxRow();
                DocxCell ec = new DocxCell(totalW, null, "center", baoCao.DanhSachCot.Count);
                ec.AddParagraph("center", 40, 40).AddRun("Không có dữ liệu phù hợp với điều kiện lọc đã chọn.", 9.5, false, true, "555555");
                emptyRow.Cells.Add(ec);
                dataTbl.Rows.Add(emptyRow);
            }
            else
            {
                foreach (HangBaoCaoThongKe hang in baoCao.DanhSachHang)
                {
                    DocxRow dr = new DocxRow();
                    string rowBg = hang.LaDongTongCong ? "E8F0FA" : null;
                    string txtColor = hang.LaDongTongCong ? "142341" : "000000";

                    for (int i = 0; i < baoCao.DanhSachCot.Count; i++)
                    {
                        LoaiGiaTriCot loai = baoCao.DanhSachCot[i].LoaiGiaTri;
                        string align = "left";
                        if (loai == LoaiGiaTriCot.CenterText || (loai == LoaiGiaTriCot.Integer && i == 0))
                        {
                            align = "center";
                        }
                        else if (loai == LoaiGiaTriCot.DecimalMoney || loai == LoaiGiaTriCot.Percent || loai == LoaiGiaTriCot.Integer)
                        {
                            align = "right";
                        }

                        string val = (hang.GiaTriHienThi != null && i < hang.GiaTriHienThi.Length)
                            ? (hang.GiaTriHienThi[i] ?? "")
                            : "";

                        DocxCell dc = new DocxCell(dataWidths[i], rowBg, "center");
                        dc.AddParagraph(align, 15, 15).AddRun(val, 9.5, hang.LaDongTongCong, false, txtColor);
                        dr.Cells.Add(dc);
                    }
                    dataTbl.Rows.Add(dr);
                }
            }

            // Bảng phụ tổng hợp theo phương thức thanh toán (nếu có ở chế độ 5)
            if (baoCao.BangPhuPhuongThuc != null && baoCao.BangPhuPhuongThuc.Rows.Count > 0)
            {
                doc.AddParagraph("left", 100, 40).AddRun("Tổng hợp theo phương thức thanh toán:", 10.5, true, false, "142341");

                int[] ptWidths = { 900, 5600, 3200, totalW - 9700 };
                DocxTable ptTbl = doc.AddTable(ptWidths, true, "8D9DB0", 4);
                ptTbl.CellPaddingTopBottom = 50;
                ptTbl.CellPaddingLeftRight = 80;

                DocxRow ptHead = new DocxRow(true);
                string[] ptHeaders = { "STT", "Phương thức thanh toán", "Số giao dịch", "Tổng tiền thu (VNĐ)" };
                for (int i = 0; i < ptHeaders.Length; i++)
                {
                    DocxCell hc = new DocxCell(ptWidths[i], "1E447A", "center");
                    hc.AddParagraph("center", 15, 15).AddRun(ptHeaders[i], 9.5, true, false, "FFFFFF");
                    ptHead.Cells.Add(hc);
                }
                ptTbl.Rows.Add(ptHead);

                int stt = 1;
                int sumGD = 0;
                decimal sumTien = 0m;
                foreach (DataRow r in baoCao.BangPhuPhuongThuc.Rows)
                {
                    int soGD = Convert.ToInt32(r["SoGiaoDich"]);
                    decimal tien = Convert.ToDecimal(r["TongTienThu"]);
                    sumGD += soGD;
                    sumTien += tien;

                    DocxRow pr = new DocxRow();
                    pr.Cells.Add(TaoCellText(ptWidths[0], (stt++).ToString(), "center", false, null, "000000"));
                    pr.Cells.Add(TaoCellText(ptWidths[1], r["PhuongThuc"].ToString(), "left", false, null, "000000"));
                    pr.Cells.Add(TaoCellText(ptWidths[2], soGD.ToString("N0"), "right", false, null, "000000"));
                    pr.Cells.Add(TaoCellText(ptWidths[3], string.Format("{0:N0}", tien), "right", false, null, "000000"));
                    ptTbl.Rows.Add(pr);
                }

                DocxRow ptTotal = new DocxRow();
                ptTotal.Cells.Add(TaoCellText(ptWidths[0], "", "center", true, "E8F0FA", "142341"));
                ptTotal.Cells.Add(TaoCellText(ptWidths[1], "TỔNG CỘNG", "left", true, "E8F0FA", "142341"));
                ptTotal.Cells.Add(TaoCellText(ptWidths[2], sumGD.ToString("N0"), "right", true, "E8F0FA", "142341"));
                ptTotal.Cells.Add(TaoCellText(ptWidths[3], string.Format("{0:N0}", sumTien), "right", true, "E8F0FA", "8B0000"));
                ptTbl.Rows.Add(ptTotal);
            }

            // 6. Tổng số tiền bằng chữ
            DocxParagraph pBangChu = doc.AddParagraph("left", 100, 100);
            pBangChu.ShadingHex = "E8F0FA";
            pBangChu.AddRun("Tổng số tiền đã thu (viết bằng chữ): ", 10, true, false, "142341");
            pBangChu.AddRun(TienBangChuHelper.ChuyenSangChu(baoCao.TongQuan.TongTienDaThu), 10, true, true, "142341");

            // 7. Khu vực chữ ký Người lập báo cáo (căn phải, không chèn biểu đồ khi xuất file)
            int spacerColW = (int)(totalW * 0.62);
            int signColW = totalW - spacerColW;
            DocxTable bottomTbl = doc.AddTable(new[] { spacerColW, signColW }, false);
            bottomTbl.CellPaddingTopBottom = 40;
            bottomTbl.CellPaddingLeftRight = 60;

            DocxRow bRow = new DocxRow();
            bRow.Cells.Add(new DocxCell(spacerColW, null, "top"));

            DocxCell cSign = new DocxCell(signColW, null, "top");
            cSign.AddParagraph("center", 40, 25).AddRun(
                string.Format("Hải Phòng, ngày {0:00} tháng {1:00} năm {2:0000}",
                    baoCao.ThoiGianLap.Day, baoCao.ThoiGianLap.Month, baoCao.ThoiGianLap.Year),
                9.5, false, true);
            cSign.AddParagraph("center", 0, 20).AddRun("NGƯỜI LẬP BÁO CÁO", 10.5, true, false, "142341");
            cSign.AddParagraph("center", 0, 20).AddRun("(Ký, ghi rõ họ và tên)", 9.5, false, true);
            bRow.Cells.Add(cSign);

            bottomTbl.Rows.Add(bRow);

            // Chân trang ngày xuất
            doc.AddParagraph("left", 100, 0).AddRun(
                string.Format("Ngày xuất file: {0:dd/MM/yyyy HH:mm}", thoiGianXuat),
                9, false, true, "666666");

            doc.Save(filePath);
        }

        private static DocxCell TaoCellFilter(int width, string label, string value)
        {
            DocxCell cell = new DocxCell(width, "F5F8FD", "center");
            DocxParagraph p = cell.AddParagraph("left", 10, 10);
            p.AddRun(label, 9.5, true, false, "142341");
            p.AddRun(string.IsNullOrWhiteSpace(value) ? "---" : value, 9.5);
            return cell;
        }

        private static DocxCell TaoCellText(int width, string text, string align, bool bold, string bgHex, string colorHex)
        {
            DocxCell cell = new DocxCell(width, bgHex, "center");
            cell.AddParagraph(align, 15, 15).AddRun(text ?? "", 9.5, bold, false, colorHex);
            return cell;
        }

        private static int[] ChiaCotDeu(int totalWidth, int count)
        {
            int[] arr = new int[count];
            int each = totalWidth / count;
            int used = 0;
            for (int i = 0; i < count; i++)
            {
                if (i == count - 1)
                {
                    arr[i] = totalWidth - used;
                }
                else
                {
                    arr[i] = each;
                    used += each;
                }
            }
            return arr;
        }

        private static int[] TinhDoRongCotTwips(DuLieuBaoCaoThongKe baoCao, int totalWidth)
        {
            float sumWeight = 0f;
            foreach (CotBaoCaoThongKe col in baoCao.DanhSachCot)
            {
                sumWeight += col.Weight;
            }
            if (sumWeight <= 0f)
            {
                sumWeight = 1f;
            }

            int[] widths = new int[baoCao.DanhSachCot.Count];
            int used = 0;
            for (int i = 0; i < baoCao.DanhSachCot.Count; i++)
            {
                if (i == baoCao.DanhSachCot.Count - 1)
                {
                    widths[i] = totalWidth - used;
                }
                else
                {
                    widths[i] = (int)Math.Floor(totalWidth * (baoCao.DanhSachCot[i].Weight / sumWeight));
                    used += widths[i];
                }
            }
            return widths;
        }
    }
}
