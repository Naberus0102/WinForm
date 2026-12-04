using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.IO;
using System.Windows.Forms.DataVisualization.Charting;
using QuanLyHocPhiSV.DataAccess;

namespace QuanLyHocPhiSV.Reports
{
    public enum LoaiGiaTriCot
    {
        Text,
        CenterText,
        Integer,
        DecimalMoney,
        Percent
    }

    public class CotBaoCaoThongKe
    {
        public string Key { get; set; }
        public string Header { get; set; }
        public float Weight { get; set; }
        public double ExcelWidth { get; set; }
        public LoaiGiaTriCot LoaiGiaTri { get; set; }

        public CotBaoCaoThongKe(string key, string header, float weight, double excelWidth, LoaiGiaTriCot loaiGiaTri)
        {
            Key = key;
            Header = header;
            Weight = weight;
            ExcelWidth = excelWidth;
            LoaiGiaTri = loaiGiaTri;
        }
    }

    public class HangBaoCaoThongKe
    {
        public string[] GiaTriHienThi { get; set; }
        public object[] GiaTriGoc { get; set; }
        public bool LaDongTongCong { get; set; }
    }

    public class MoTaBoLocBaoCao
    {
        public string TenKhoa { get; set; }
        public string TenNganh { get; set; }
        public string TenChuyenNganh { get; set; }
        public string NamHoc { get; set; }
        public string TenHocKy { get; set; }
        public string TrangThai { get; set; }
        public string PhuongThuc { get; set; }
        public string KhoangThoiGian { get; set; }
    }

    public class DuLieuBaoCaoThongKe : IDisposable
    {
        public int CheDoXem { get; set; }
        public string TenBaoCao { get; set; }
        public string MaFilePrefix { get; set; }
        public DateTime ThoiGianLap { get; set; }
        public BoLocThongKe BoLoc { get; set; }
        public MoTaBoLocBaoCao MoTaBoLoc { get; set; }
        public ChiSoTongQuanThongKe TongQuan { get; set; }
        public List<CotBaoCaoThongKe> DanhSachCot { get; set; }
        public List<HangBaoCaoThongKe> DanhSachHang { get; set; }
        public DataTable BangPhuPhuongThuc { get; set; }
        public Image AnhBieuDo { get; set; }

        public DuLieuBaoCaoThongKe()
        {
            ThoiGianLap = DateTime.Now;
            BoLoc = new BoLocThongKe();
            MoTaBoLoc = new MoTaBoLocBaoCao();
            TongQuan = new ChiSoTongQuanThongKe();
            DanhSachCot = new List<CotBaoCaoThongKe>();
            DanhSachHang = new List<HangBaoCaoThongKe>();
        }

        public void Dispose()
        {
            if (AnhBieuDo != null)
            {
                AnhBieuDo.Dispose();
                AnhBieuDo = null;
            }
        }
    }

    public static class ThongKeReportBuilder
    {
        public static Image ChupAnhBieuDo(Chart chart)
        {
            if (chart == null || chart.Width <= 0 || chart.Height <= 0 || chart.Series.Count == 0)
            {
                return null;
            }

            try
            {
                using (MemoryStream ms = new MemoryStream())
                {
                    chart.SaveImage(ms, ChartImageFormat.Png);
                    ms.Position = 0;
                    using (Image temp = Image.FromStream(ms))
                    {
                        return new Bitmap(temp);
                    }
                }
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// Tạo toàn bộ dữ liệu phiếu thống kê trực tiếp từ SQL Server theo bộ lọc đã chọn.
        /// Không lấy dữ liệu tạm trên DataGridView.
        /// </summary>
        public static DuLieuBaoCaoThongKe TaoDuLieuBaoCao(
            BoLocThongKe loc,
            MoTaBoLocBaoCao moTaBoLoc,
            int cheDoXem,
            Image anhBieuDo)
        {
            if (loc == null)
            {
                loc = new BoLocThongKe();
            }

            if (moTaBoLoc == null)
            {
                moTaBoLoc = new MoTaBoLocBaoCao
                {
                    TenKhoa = "Tất cả khoa",
                    TenNganh = "Tất cả ngành",
                    TenChuyenNganh = "Tất cả chuyên ngành",
                    NamHoc = "Tất cả năm học",
                    TenHocKy = "Tất cả học kỳ",
                    TrangThai = "Tất cả",
                    PhuongThuc = "Tất cả",
                    KhoangThoiGian = loc.LocTheoNgay
                        ? string.Format("Từ {0:dd/MM/yyyy} đến {1:dd/MM/yyyy}", loc.TuNgay, loc.DenNgay)
                        : "Tất cả thời gian"
                };
            }

            DuLieuBaoCaoThongKe baoCao = new DuLieuBaoCaoThongKe
            {
                CheDoXem = cheDoXem,
                ThoiGianLap = DateTime.Now,
                BoLoc = loc,
                MoTaBoLoc = moTaBoLoc,
                TongQuan = ThongKeRepository.LayChiSoTongQuan(loc),
                AnhBieuDo = anhBieuDo != null ? new Bitmap(anhBieuDo) : null
            };

            switch (cheDoXem)
            {
                case 0:
                    NapBaoCaoTheoChuyenNganh(baoCao, loc);
                    break;
                case 1:
                    NapBaoCaoTheoKhoa(baoCao, loc);
                    break;
                case 2:
                    NapBaoCaoTrangThaiSinhVien(baoCao, loc);
                    break;
                case 3:
                    NapBaoCaoGiaoDichTheoNgay(baoCao, loc);
                    break;
                case 4:
                    NapBaoCaoChiTietGiaoDich(baoCao, loc);
                    break;
                default:
                    NapBaoCaoTheoChuyenNganh(baoCao, loc);
                    break;
            }

            return baoCao;
        }

        private static void NapBaoCaoTheoChuyenNganh(DuLieuBaoCaoThongKe bc, BoLocThongKe loc)
        {
            bc.TenBaoCao = "BÁO CÁO THỐNG KÊ THU HỌC PHÍ THEO KHOA / NGÀNH / CHUYÊN NGÀNH";
            bc.MaFilePrefix = "BaoCao_ThongKe_ChuyenNganh";

            bc.DanhSachCot.AddRange(new[]
            {
                new CotBaoCaoThongKe("STT", "STT", 5F, 42, LoaiGiaTriCot.Integer),
                new CotBaoCaoThongKe("Khoa", "Khoa / Viện", 19F, 155, LoaiGiaTriCot.Text),
                new CotBaoCaoThongKe("ChuyenNganh", "Chuyên ngành", 23F, 185, LoaiGiaTriCot.Text),
                new CotBaoCaoThongKe("HeDT", "Hệ ĐT", 9F, 72, LoaiGiaTriCot.CenterText),
                new CotBaoCaoThongKe("TongSV", "Tổng SV", 8F, 68, LoaiGiaTriCot.Integer),
                new CotBaoCaoThongKe("DaTT", "SV Đã TT", 8F, 72, LoaiGiaTriCot.Integer),
                new CotBaoCaoThongKe("ChuaTT", "SV Chưa TT", 9F, 78, LoaiGiaTriCot.Integer),
                new CotBaoCaoThongKe("TyLe", "Tỷ lệ HT", 8F, 72, LoaiGiaTriCot.Percent),
                new CotBaoCaoThongKe("TongThu", "Tổng tiền đã thu (VNĐ)", 16F, 135, LoaiGiaTriCot.DecimalMoney)
            });

            DataTable dt = ThongKeRepository.LayThongKeTheoChuyenNganh(loc);
            int stt = 1;
            int sumTongSV = 0;
            int sumDaTT = 0;
            int sumChuaTT = 0;
            decimal sumTien = 0m;

            foreach (DataRow r in dt.Rows)
            {
                int tongSV = Convert.ToInt32(r["TongSV"]);
                int daTT = Convert.ToInt32(r["SVDaTT"]);
                int chuaTT = Convert.ToInt32(r["SVChuaTT"]);
                double tyLe = Convert.ToDouble(r["TyLeHoanThanh"]);
                decimal tien = Convert.ToDecimal(r["TongTienDaThu"]);

                sumTongSV += tongSV;
                sumDaTT += daTT;
                sumChuaTT += chuaTT;
                sumTien += tien;

                bc.DanhSachHang.Add(new HangBaoCaoThongKe
                {
                    GiaTriHienThi = new[]
                    {
                        stt.ToString(),
                        r["TenKhoa"].ToString(),
                        r["TenChuyenNganh"].ToString(),
                        r["TenHeDaoTao"].ToString(),
                        tongSV.ToString("N0"),
                        daTT.ToString("N0"),
                        chuaTT.ToString("N0"),
                        string.Format("{0:0.0}%", tyLe),
                        string.Format("{0:N0}", tien)
                    },
                    GiaTriGoc = new object[]
                    {
                        stt,
                        r["TenKhoa"].ToString(),
                        r["TenChuyenNganh"].ToString(),
                        r["TenHeDaoTao"].ToString(),
                        tongSV,
                        daTT,
                        chuaTT,
                        tyLe,
                        tien
                    }
                });
                stt++;
            }

            if (dt.Rows.Count > 0)
            {
                double tyLeTong = sumTongSV > 0 ? Math.Round(sumDaTT * 100.0 / sumTongSV, 1) : 0.0;
                bc.DanhSachHang.Add(new HangBaoCaoThongKe
                {
                    LaDongTongCong = true,
                    GiaTriHienThi = new[]
                    {
                        "",
                        "TỔNG CỘNG",
                        "",
                        "",
                        sumTongSV.ToString("N0"),
                        sumDaTT.ToString("N0"),
                        sumChuaTT.ToString("N0"),
                        string.Format("{0:0.0}%", tyLeTong),
                        string.Format("{0:N0}", sumTien)
                    },
                    GiaTriGoc = new object[]
                    {
                        "",
                        "TỔNG CỘNG",
                        "",
                        "",
                        sumTongSV,
                        sumDaTT,
                        sumChuaTT,
                        tyLeTong,
                        sumTien
                    }
                });
            }
        }

        private static void NapBaoCaoTheoKhoa(DuLieuBaoCaoThongKe bc, BoLocThongKe loc)
        {
            bc.TenBaoCao = "BÁO CÁO THỐNG KÊ TỔNG HỢP THU HỌC PHÍ THEO KHOA / VIỆN";
            bc.MaFilePrefix = "BaoCao_ThongKe_TheoKhoa";

            bc.DanhSachCot.AddRange(new[]
            {
                new CotBaoCaoThongKe("STT", "STT", 6F, 42, LoaiGiaTriCot.Integer),
                new CotBaoCaoThongKe("MaKhoa", "Mã khoa", 11F, 80, LoaiGiaTriCot.CenterText),
                new CotBaoCaoThongKe("TenKhoa", "Tên khoa / viện", 29F, 210, LoaiGiaTriCot.Text),
                new CotBaoCaoThongKe("TongSV", "Tổng SV", 10F, 72, LoaiGiaTriCot.Integer),
                new CotBaoCaoThongKe("DaTT", "SV Đã TT", 10F, 76, LoaiGiaTriCot.Integer),
                new CotBaoCaoThongKe("ChuaTT", "SV Chưa TT", 11F, 82, LoaiGiaTriCot.Integer),
                new CotBaoCaoThongKe("TyLe", "Hoàn thành", 11F, 82, LoaiGiaTriCot.Percent),
                new CotBaoCaoThongKe("TongThu", "Tổng tiền đã thu (VNĐ)", 18F, 145, LoaiGiaTriCot.DecimalMoney)
            });

            DataTable dt = ThongKeRepository.LayThongKeTheoKhoa(loc);
            int stt = 1;
            int sumTongSV = 0;
            int sumDaTT = 0;
            int sumChuaTT = 0;
            decimal sumTien = 0m;

            foreach (DataRow r in dt.Rows)
            {
                int tongSV = Convert.ToInt32(r["TongSV"]);
                int daTT = Convert.ToInt32(r["SVDaTT"]);
                int chuaTT = Convert.ToInt32(r["SVChuaTT"]);
                double tyLe = Convert.ToDouble(r["TyLeHoanThanh"]);
                decimal tien = Convert.ToDecimal(r["TongTienDaThu"]);

                sumTongSV += tongSV;
                sumDaTT += daTT;
                sumChuaTT += chuaTT;
                sumTien += tien;

                bc.DanhSachHang.Add(new HangBaoCaoThongKe
                {
                    GiaTriHienThi = new[]
                    {
                        stt.ToString(),
                        r["MaKhoa"].ToString(),
                        r["TenKhoa"].ToString(),
                        tongSV.ToString("N0"),
                        daTT.ToString("N0"),
                        chuaTT.ToString("N0"),
                        string.Format("{0:0.0}%", tyLe),
                        string.Format("{0:N0}", tien)
                    },
                    GiaTriGoc = new object[]
                    {
                        stt,
                        r["MaKhoa"].ToString(),
                        r["TenKhoa"].ToString(),
                        tongSV,
                        daTT,
                        chuaTT,
                        tyLe,
                        tien
                    }
                });
                stt++;
            }

            if (dt.Rows.Count > 0)
            {
                double tyLeTong = sumTongSV > 0 ? Math.Round(sumDaTT * 100.0 / sumTongSV, 1) : 0.0;
                bc.DanhSachHang.Add(new HangBaoCaoThongKe
                {
                    LaDongTongCong = true,
                    GiaTriHienThi = new[]
                    {
                        "",
                        "",
                        "TỔNG CỘNG",
                        sumTongSV.ToString("N0"),
                        sumDaTT.ToString("N0"),
                        sumChuaTT.ToString("N0"),
                        string.Format("{0:0.0}%", tyLeTong),
                        string.Format("{0:N0}", sumTien)
                    },
                    GiaTriGoc = new object[]
                    {
                        "",
                        "",
                        "TỔNG CỘNG",
                        sumTongSV,
                        sumDaTT,
                        sumChuaTT,
                        tyLeTong,
                        sumTien
                    }
                });
            }
        }

        private static void NapBaoCaoTrangThaiSinhVien(DuLieuBaoCaoThongKe bc, BoLocThongKe loc)
        {
            bc.TenBaoCao = "DANH SÁCH TRẠNG THÁI THANH TOÁN HỌC PHÍ SINH VIÊN";
            bc.MaFilePrefix = "BaoCao_TrangThai_SinhVien";

            bc.DanhSachCot.AddRange(new[]
            {
                new CotBaoCaoThongKe("STT", "STT", 5F, 42, LoaiGiaTriCot.Integer),
                new CotBaoCaoThongKe("MaSV", "Mã SV", 10F, 80, LoaiGiaTriCot.CenterText),
                new CotBaoCaoThongKe("HoTen", "Họ và tên", 21F, 165, LoaiGiaTriCot.Text),
                new CotBaoCaoThongKe("ChuyenNganh", "Chuyên ngành", 21F, 175, LoaiGiaTriCot.Text),
                new CotBaoCaoThongKe("HDDaTT", "HĐ Đã TT", 8F, 68, LoaiGiaTriCot.Integer),
                new CotBaoCaoThongKe("HDChuaTT", "HĐ Chưa TT", 9F, 76, LoaiGiaTriCot.Integer),
                new CotBaoCaoThongKe("DaDong", "Số tiền đã đóng (VNĐ)", 15F, 130, LoaiGiaTriCot.DecimalMoney),
                new CotBaoCaoThongKe("TrangThai", "Trạng thái", 13F, 115, LoaiGiaTriCot.CenterText)
            });

            DataTable dt = ThongKeRepository.LayDanhSachTrangThaiSinhVien(loc);
            int stt = 1;
            int sumHDDaTT = 0;
            int sumHDChuaTT = 0;
            decimal sumDaDong = 0m;

            foreach (DataRow r in dt.Rows)
            {
                int hdDaTT = Convert.ToInt32(r["SoHDDaTT"]);
                int hdChuaTT = Convert.ToInt32(r["SoHDChuaTT"]);
                decimal daDong = Convert.ToDecimal(r["TongDaDong"]);

                sumHDDaTT += hdDaTT;
                sumHDChuaTT += hdChuaTT;
                sumDaDong += daDong;

                bc.DanhSachHang.Add(new HangBaoCaoThongKe
                {
                    GiaTriHienThi = new[]
                    {
                        stt.ToString(),
                        r["MaSV"].ToString(),
                        r["HoTen"].ToString(),
                        r["TenChuyenNganh"].ToString(),
                        hdDaTT.ToString("N0"),
                        hdChuaTT.ToString("N0"),
                        string.Format("{0:N0}", daDong),
                        r["TrangThai"].ToString()
                    },
                    GiaTriGoc = new object[]
                    {
                        stt,
                        r["MaSV"].ToString(),
                        r["HoTen"].ToString(),
                        r["TenChuyenNganh"].ToString(),
                        hdDaTT,
                        hdChuaTT,
                        daDong,
                        r["TrangThai"].ToString()
                    }
                });
                stt++;
            }

            if (dt.Rows.Count > 0)
            {
                bc.DanhSachHang.Add(new HangBaoCaoThongKe
                {
                    LaDongTongCong = true,
                    GiaTriHienThi = new[]
                    {
                        "",
                        "",
                        string.Format("TỔNG CỘNG ({0:N0} SV)", dt.Rows.Count),
                        "",
                        sumHDDaTT.ToString("N0"),
                        sumHDChuaTT.ToString("N0"),
                        string.Format("{0:N0}", sumDaDong),
                        ""
                    },
                    GiaTriGoc = new object[]
                    {
                        "",
                        "",
                        string.Format("TỔNG CỘNG ({0:N0} SV)", dt.Rows.Count),
                        "",
                        sumHDDaTT,
                        sumHDChuaTT,
                        sumDaDong,
                        ""
                    }
                });
            }
        }

        private static void NapBaoCaoGiaoDichTheoNgay(DuLieuBaoCaoThongKe bc, BoLocThongKe loc)
        {
            bc.TenBaoCao = "BÁO CÁO THỐNG KÊ GIAO DỊCH & DOANH THU HỌC PHÍ THEO NGÀY";
            bc.MaFilePrefix = "BaoCao_DoanhThu_TheoNgay";

            bc.DanhSachCot.AddRange(new[]
            {
                new CotBaoCaoThongKe("STT", "STT", 8F, 45, LoaiGiaTriCot.Integer),
                new CotBaoCaoThongKe("Ngay", "Ngày thanh toán", 18F, 120, LoaiGiaTriCot.CenterText),
                new CotBaoCaoThongKe("SoGD", "Số giao dịch", 15F, 95, LoaiGiaTriCot.Integer),
                new CotBaoCaoThongKe("CK", "Chuyển khoản", 15F, 100, LoaiGiaTriCot.Integer),
                new CotBaoCaoThongKe("TM", "Tiền mặt", 15F, 90, LoaiGiaTriCot.Integer),
                new CotBaoCaoThongKe("TongThu", "Tổng tiền thu trong ngày (VNĐ)", 29F, 165, LoaiGiaTriCot.DecimalMoney)
            });

            DataTable dt = ThongKeRepository.LayThongKeGiaoDichTheoNgay(loc);
            int stt = 1;
            int sumGD = 0;
            int sumCK = 0;
            int sumTM = 0;
            decimal sumTien = 0m;

            foreach (DataRow r in dt.Rows)
            {
                DateTime ngay = Convert.ToDateTime(r["NgayTT"]);
                int soGD = Convert.ToInt32(r["SoGiaoDich"]);
                int ck = Convert.ToInt32(r["SoChuyenKhoan"]);
                int tm = Convert.ToInt32(r["SoTienMat"]);
                decimal tien = Convert.ToDecimal(r["TongTienThu"]);

                sumGD += soGD;
                sumCK += ck;
                sumTM += tm;
                sumTien += tien;

                bc.DanhSachHang.Add(new HangBaoCaoThongKe
                {
                    GiaTriHienThi = new[]
                    {
                        stt.ToString(),
                        ngay.ToString("dd/MM/yyyy"),
                        soGD.ToString("N0"),
                        ck.ToString("N0"),
                        tm.ToString("N0"),
                        string.Format("{0:N0}", tien)
                    },
                    GiaTriGoc = new object[]
                    {
                        stt,
                        ngay.ToString("dd/MM/yyyy"),
                        soGD,
                        ck,
                        tm,
                        tien
                    }
                });
                stt++;
            }

            if (dt.Rows.Count > 0)
            {
                bc.DanhSachHang.Add(new HangBaoCaoThongKe
                {
                    LaDongTongCong = true,
                    GiaTriHienThi = new[]
                    {
                        "",
                        "TỔNG CỘNG",
                        sumGD.ToString("N0"),
                        sumCK.ToString("N0"),
                        sumTM.ToString("N0"),
                        string.Format("{0:N0}", sumTien)
                    },
                    GiaTriGoc = new object[]
                    {
                        "",
                        "TỔNG CỘNG",
                        sumGD,
                        sumCK,
                        sumTM,
                        sumTien
                    }
                });
            }
        }

        private static void NapBaoCaoChiTietGiaoDich(DuLieuBaoCaoThongKe bc, BoLocThongKe loc)
        {
            bc.TenBaoCao = "BÁO CÁO CHI TIẾT LỊCH SỬ GIAO DỊCH & PHƯƠNG THỨC THANH TOÁN";
            bc.MaFilePrefix = "BaoCao_ChiTiet_GiaoDich";

            bc.DanhSachCot.AddRange(new[]
            {
                new CotBaoCaoThongKe("STT", "STT", 5F, 42, LoaiGiaTriCot.Integer),
                new CotBaoCaoThongKe("MaGD", "Mã GD", 11F, 88, LoaiGiaTriCot.CenterText),
                new CotBaoCaoThongKe("MaHD", "Mã hóa đơn", 11F, 92, LoaiGiaTriCot.CenterText),
                new CotBaoCaoThongKe("MaSV", "Mã SV", 9F, 76, LoaiGiaTriCot.CenterText),
                new CotBaoCaoThongKe("HoTen", "Họ và tên", 20F, 155, LoaiGiaTriCot.Text),
                new CotBaoCaoThongKe("HocKy", "Học kỳ", 14F, 125, LoaiGiaTriCot.CenterText),
                new CotBaoCaoThongKe("NgayGio", "Ngày giờ TT", 13F, 112, LoaiGiaTriCot.CenterText),
                new CotBaoCaoThongKe("PhuongThuc", "Phương thức", 11F, 100, LoaiGiaTriCot.CenterText),
                new CotBaoCaoThongKe("SoTien", "Số tiền (VNĐ)", 14F, 120, LoaiGiaTriCot.DecimalMoney)
            });

            DataTable dt = ThongKeRepository.LayChiTietGiaoDich(loc);
            bc.BangPhuPhuongThuc = ThongKeRepository.LayThongKeTheoPhuongThuc(loc);

            int stt = 1;
            decimal sumTien = 0m;

            foreach (DataRow r in dt.Rows)
            {
                decimal tien = Convert.ToDecimal(r["SoTienThanhToan"]);
                string ngayGio = string.Format("{0} {1}", r["NgayTT"], r["GioTT"]).Trim();
                sumTien += tien;

                bc.DanhSachHang.Add(new HangBaoCaoThongKe
                {
                    GiaTriHienThi = new[]
                    {
                        stt.ToString(),
                        r["MaThanhToan"].ToString(),
                        r["MaHoaDon"].ToString(),
                        r["MaSV"].ToString(),
                        r["HoTen"].ToString(),
                        r["HocKy"].ToString(),
                        ngayGio,
                        r["PhuongThuc"].ToString(),
                        string.Format("{0:N0}", tien)
                    },
                    GiaTriGoc = new object[]
                    {
                        stt,
                        r["MaThanhToan"].ToString(),
                        r["MaHoaDon"].ToString(),
                        r["MaSV"].ToString(),
                        r["HoTen"].ToString(),
                        r["HocKy"].ToString(),
                        ngayGio,
                        r["PhuongThuc"].ToString(),
                        tien
                    }
                });
                stt++;
            }

            if (dt.Rows.Count > 0)
            {
                bc.DanhSachHang.Add(new HangBaoCaoThongKe
                {
                    LaDongTongCong = true,
                    GiaTriHienThi = new[]
                    {
                        "",
                        "",
                        "",
                        "",
                        string.Format("TỔNG CỘNG ({0:N0} GD)", dt.Rows.Count),
                        "",
                        "",
                        "",
                        string.Format("{0:N0}", sumTien)
                    },
                    GiaTriGoc = new object[]
                    {
                        "",
                        "",
                        "",
                        "",
                        string.Format("TỔNG CỘNG ({0:N0} GD)", dt.Rows.Count),
                        "",
                        "",
                        "",
                        sumTien
                    }
                });
            }
        }
    }
}
