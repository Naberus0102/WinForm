using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using QLHocPhiSV;

namespace QuanLyHocPhiSV.DataAccess
{
    public class TrangThaiHocKyInfo
    {
        public string MaHocKy { get; set; }
        public string TenHocKyHienThi { get; set; }
        public bool DaMoHocKy { get; set; }
        public bool ChuaHocDen { get; set; }
        public bool CoHoaDon { get; set; }
        public string MaHoaDon { get; set; }
        public string TrangThai { get; set; }
        public string NgayDong { get; set; }
        public decimal TongPhaiThu { get; set; }

        public TrangThaiHocKyInfo()
        {
            MaHocKy = "";
            TenHocKyHienThi = "";
            MaHoaDon = "";
            TrangThai = "Chưa học đến";
            NgayDong = "";
        }
    }

    public class ChiTietMonHocItem
    {
        public string MaMon { get; set; }
        public string TenMon { get; set; }
        public int SoTinChi { get; set; }
        public decimal DonGia { get; set; }
        public decimal ThanhTien { get; set; }
    }

    public class ChiTietPhuPhiItem
    {
        public string MaKhoanPhi { get; set; }
        public string TenPhuPhi { get; set; }
        public decimal DonGia { get; set; }
        public int SoLuong { get; set; }
        public decimal ThanhTien { get; set; }
        public bool BatBuoc { get; set; }
    }

    public class ThongTinHocPhiHocKy
    {
        public QuanLyHocPhi SinhVien { get; set; }
        public int SoHocKy { get; set; }
        public string MaHocKy { get; set; }
        public string TenHocKy { get; set; }
        public string NamHoc { get; set; }
        public string TenHocKyHienThi { get; set; }

        public bool ChuaHocDen { get; set; }
        public bool CoHoaDon { get; set; }
        public string MaHoaDon { get; set; }
        public DateTime? NgayLapHoaDon { get; set; }
        public string TrangThai { get; set; }
        public string MaThanhToan { get; set; }
        public DateTime? NgayThanhToan { get; set; }
        public string NgayDong { get; set; }
        public decimal SoTienDaThanhToan { get; set; }
        public string PhuongThucThanhToan { get; set; }

        public decimal DonGiaTinChi { get; set; }
        public int TongTinChi { get; set; }
        public decimal TongHocPhi { get; set; }
        public decimal TongPhuPhi { get; set; }
        public decimal TongPhaiThu { get; set; }

        public List<ChiTietMonHocItem> DanhSachMonHoc { get; set; }
        public List<ChiTietPhuPhiItem> DanhSachPhuPhi { get; set; }

        public ThongTinHocPhiHocKy()
        {
            SinhVien = new QuanLyHocPhi();
            MaHocKy = "";
            TenHocKy = "";
            NamHoc = "";
            TenHocKyHienThi = "";
            MaHoaDon = "";
            TrangThai = "Chưa học đến";
            MaThanhToan = "";
            NgayDong = "";
            PhuongThucThanhToan = "";
            DanhSachMonHoc = new List<ChiTietMonHocItem>();
            DanhSachPhuPhi = new List<ChiTietPhuPhiItem>();
        }
    }

    public static class HocPhiRepository
    {
        public static string TinhMaHocKy(int namNhapHoc, int soHocKy)
        {
            int namBatDau = namNhapHoc + (soHocKy - 1) / 2;
            int kyTrongNam = ((soHocKy - 1) % 2) + 1;
            return string.Format("HK{0}_{1}_{2}", kyTrongNam, namBatDau, namBatDau + 1);
        }

        public static QuanLyHocPhi LayThongTinSinhVien(string maSV)
        {
            if (string.IsNullOrWhiteSpace(maSV))
            {
                return null;
            }

            const string sql = @"
                SELECT sv.MaSV,
                       sv.HoTen,
                       ISNULL(sv.GioiTinh, N'') AS GioiTinh,
                       sv.NgaySinh,
                       ISNULL(sv.Email, '') AS Email,
                       sv.NamNhapHoc,
                       ISNULL(l.TenLop, ISNULL(sv.MaLop, '')) AS TenLop,
                       sv.MaHeDaoTao,
                       hdt.TenHeDaoTao,
                       k.TenKhoa,
                       n.TenNganh,
                       ISNULL(sv.MaChuyenNganh, '') AS MaChuyenNganh,
                       ISNULL(cn.TenChuyenNganh, N'') AS TenChuyenNganh
                FROM dbo.SinhVien sv
                INNER JOIN dbo.HeDaoTao hdt ON sv.MaHeDaoTao = hdt.MaHeDaoTao
                INNER JOIN dbo.Khoa k ON sv.MaKhoa = k.MaKhoa
                INNER JOIN dbo.Nganh n ON sv.MaNganh = n.MaNganh
                LEFT JOIN dbo.ChuyenNganh cn ON sv.MaChuyenNganh = cn.MaChuyenNganh
                LEFT JOIN dbo.Lop l ON sv.MaLop = l.MaLop
                WHERE sv.MaSV = @MaSV";

            DataTable dt = DatabaseHelper.ExecuteQuery(
                sql,
                new SqlParameter("@MaSV", SqlDbType.VarChar, 15) { Value = maSV.Trim() });

            if (dt.Rows.Count == 0)
            {
                return null;
            }

            DataRow row = dt.Rows[0];
            DateTime ngaySinh = Convert.ToDateTime(row["NgaySinh"]);

            return new QuanLyHocPhi
            {
                MaSV = row["MaSV"].ToString(),
                HoTen = row["HoTen"].ToString(),
                GioiTinh = row["GioiTinh"].ToString(),
                NgaySinh = ngaySinh.ToString("dd/MM/yyyy"),
                Email = row["Email"].ToString(),
                Lop = row["TenLop"].ToString(),
                MaHeDaoTao = row["MaHeDaoTao"].ToString(),
                HeDaoTao = row["TenHeDaoTao"].ToString(),
                Khoa = row["TenKhoa"].ToString(),
                Nganh = row["TenNganh"].ToString(),
                MaChuyenNganh = row["MaChuyenNganh"].ToString(),
                ChuyenNganh = row["TenChuyenNganh"].ToString(),
                NamNhapHoc = Convert.ToInt32(row["NamNhapHoc"])
            };
        }

        public static TrangThaiHocKyInfo LayTrangThaiHocKy(string maSV, int namNhapHoc, int soHocKy, string tenHocKyMacDinh)
        {
            if (soHocKy < 1)
            {
                soHocKy = 1;
            }

            string maHocKy = TinhMaHocKy(namNhapHoc, soHocKy);
            string tenMacDinh = string.IsNullOrWhiteSpace(tenHocKyMacDinh)
                ? "Học kỳ " + soHocKy
                : tenHocKyMacDinh.Trim();

            TrangThaiHocKyInfo info = new TrangThaiHocKyInfo
            {
                MaHocKy = maHocKy,
                TenHocKyHienThi = string.Format("{0} ({1})", tenMacDinh, maHocKy)
            };

            bool daMoHocKy;
            string tenHocKy;
            string namHoc;
            string tenHienThi;
            KiemTraHocKyTrongDB(maHocKy, tenMacDinh, out daMoHocKy, out tenHocKy, out namHoc, out tenHienThi);
            info.DaMoHocKy = daMoHocKy;
            info.TenHocKyHienThi = tenHienThi;

            const string sqlHoaDon = @"
                SELECT hd.MaHoaDon,
                       hd.TrangThai,
                       hd.TongPhaiThu,
                       tt.NgayThanhToan
                FROM dbo.HoaDon hd
                LEFT JOIN dbo.ThanhToan tt ON hd.MaHoaDon = tt.MaHoaDon
                WHERE hd.MaSV = @MaSV AND hd.MaHocKy = @MaHocKy";

            DataTable dt = DatabaseHelper.ExecuteQuery(
                sqlHoaDon,
                new SqlParameter("@MaSV", SqlDbType.VarChar, 15) { Value = maSV.Trim() },
                new SqlParameter("@MaHocKy", SqlDbType.VarChar, 15) { Value = maHocKy });

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];
                info.CoHoaDon = true;
                info.ChuaHocDen = false;
                info.MaHoaDon = row["MaHoaDon"].ToString();
                info.TrangThai = row["TrangThai"].ToString();
                info.TongPhaiThu = Convert.ToDecimal(row["TongPhaiThu"]);
                info.NgayDong = row["NgayThanhToan"] == DBNull.Value
                    ? ""
                    : Convert.ToDateTime(row["NgayThanhToan"]).ToString("dd/MM/yyyy HH:mm");
                return info;
            }

            info.CoHoaDon = false;
            info.ChuaHocDen = !daMoHocKy;
            info.TrangThai = info.ChuaHocDen ? "Chưa học đến" : "Chưa có hóa đơn";
            info.NgayDong = "";
            info.TongPhaiThu = 0m;
            return info;
        }

        public static ThongTinHocPhiHocKy LayChiTietHocPhiHocKy(string maSV, int soHocKy, string tenHocKyMacDinh)
        {
            QuanLyHocPhi sv = LayThongTinSinhVien(maSV);
            if (sv == null)
            {
                return null;
            }

            if (soHocKy < 1)
            {
                soHocKy = 1;
            }

            string maHocKy = TinhMaHocKy(sv.NamNhapHoc, soHocKy);
            sv.SoHocKy = soHocKy;
            sv.MaHocKy = maHocKy;
            sv.HocKy = string.IsNullOrWhiteSpace(tenHocKyMacDinh)
                ? "Học kỳ " + soHocKy
                : tenHocKyMacDinh.Trim();

            bool daMoHocKy;
            string tenHocKy;
            string namHoc;
            string tenHocKyHienThi;
            KiemTraHocKyTrongDB(maHocKy, sv.HocKy, out daMoHocKy, out tenHocKy, out namHoc, out tenHocKyHienThi);

            ThongTinHocPhiHocKy result = new ThongTinHocPhiHocKy
            {
                SinhVien = sv,
                SoHocKy = soHocKy,
                MaHocKy = maHocKy,
                TenHocKy = tenHocKy,
                NamHoc = namHoc,
                TenHocKyHienThi = tenHocKyHienThi
            };

            // 1. Kiểm tra hóa đơn và giao dịch thanh toán thực tế trong DB
            const string sqlHoaDon = @"
                SELECT hd.MaHoaDon,
                       hd.HocPhiTinChi,
                       hd.TongPhuPhi,
                       hd.TongPhaiThu,
                       hd.NgayLap,
                       hd.TrangThai,
                       tt.MaThanhToan,
                       tt.SoTienThanhToan,
                       tt.NgayThanhToan,
                       tt.PhuongThuc
                FROM dbo.HoaDon hd
                LEFT JOIN dbo.ThanhToan tt ON hd.MaHoaDon = tt.MaHoaDon
                WHERE hd.MaSV = @MaSV AND hd.MaHocKy = @MaHocKy";

            DataTable dtHoaDon = DatabaseHelper.ExecuteQuery(
                sqlHoaDon,
                new SqlParameter("@MaSV", SqlDbType.VarChar, 15) { Value = sv.MaSV },
                new SqlParameter("@MaHocKy", SqlDbType.VarChar, 15) { Value = maHocKy });

            // Nếu học kỳ chưa học đến hoặc chưa phát sinh hóa đơn trong DB:
            // KHÔNG tự tạo/hiển thị các khoản thanh toán giả định.
            if (dtHoaDon.Rows.Count == 0)
            {
                result.CoHoaDon = false;
                result.ChuaHocDen = !daMoHocKy;
                result.TrangThai = result.ChuaHocDen ? "Chưa học đến" : "Chưa có hóa đơn";
                result.NgayDong = "";
                result.TongTinChi = 0;
                result.DonGiaTinChi = 0m;
                result.TongHocPhi = 0m;
                result.TongPhuPhi = 0m;
                result.TongPhaiThu = 0m;

                sv.MaHoaDon = "";
                sv.TrangThai = result.TrangThai;
                sv.NgayDong = "";
                sv.TongThanhToan = 0m;
                return result;
            }

            DataRow hdRow = dtHoaDon.Rows[0];
            result.CoHoaDon = true;
            result.ChuaHocDen = false;
            result.MaHoaDon = hdRow["MaHoaDon"].ToString();
            result.NgayLapHoaDon = hdRow["NgayLap"] == DBNull.Value
                ? (DateTime?)null
                : Convert.ToDateTime(hdRow["NgayLap"]);
            result.TrangThai = hdRow["TrangThai"].ToString();
            result.TongHocPhi = Convert.ToDecimal(hdRow["HocPhiTinChi"]);
            result.TongPhuPhi = Convert.ToDecimal(hdRow["TongPhuPhi"]);
            result.TongPhaiThu = Convert.ToDecimal(hdRow["TongPhaiThu"]);
            result.MaThanhToan = hdRow["MaThanhToan"] == DBNull.Value
                ? ""
                : hdRow["MaThanhToan"].ToString();
            result.SoTienDaThanhToan = hdRow["SoTienThanhToan"] == DBNull.Value
                ? 0m
                : Convert.ToDecimal(hdRow["SoTienThanhToan"]);
            result.NgayThanhToan = hdRow["NgayThanhToan"] == DBNull.Value
                ? (DateTime?)null
                : Convert.ToDateTime(hdRow["NgayThanhToan"]);
            result.NgayDong = result.NgayThanhToan.HasValue
                ? result.NgayThanhToan.Value.ToString("dd/MM/yyyy HH:mm")
                : "";
            result.PhuongThucThanhToan = hdRow["PhuongThuc"] == DBNull.Value
                ? ""
                : hdRow["PhuongThuc"].ToString();

            sv.MaHoaDon = result.MaHoaDon;
            sv.TrangThai = result.TrangThai;
            sv.NgayDong = result.NgayDong;
            sv.TongThanhToan = result.TongPhaiThu;

            // 2. Đọc chi tiết hóa đơn đã chốt cứng trong ChiTietHoaDon (snapshot không bị đổi khi sửa biểu giá)
            const string sqlCTHD = @"
                SELECT cthd.MaKhoanPhi,
                       cthd.TenKhoanThu,
                       cthd.SoLuong,
                       cthd.DonGia,
                       cthd.ThanhTien,
                       ISNULL(kp.BatBuoc, 0) AS BatBuoc
                FROM dbo.ChiTietHoaDon cthd
                LEFT JOIN dbo.KhoanPhi kp ON cthd.MaKhoanPhi = kp.MaKhoanPhi
                WHERE cthd.MaHoaDon = @MaHoaDon
                ORDER BY CASE WHEN cthd.MaKhoanPhi IS NULL THEN 0 ELSE 1 END, cthd.MaCTHD";

            DataTable dtCTHD = DatabaseHelper.ExecuteQuery(
                sqlCTHD,
                new SqlParameter("@MaHoaDon", SqlDbType.VarChar, 20) { Value = result.MaHoaDon });

            int soTinChiTheoHoaDon = 0;
            decimal donGiaTheoHoaDon = 0m;

            foreach (DataRow row in dtCTHD.Rows)
            {
                bool laHocPhiTinChi = row["MaKhoanPhi"] == DBNull.Value || string.IsNullOrWhiteSpace(row["MaKhoanPhi"].ToString());
                if (laHocPhiTinChi)
                {
                    soTinChiTheoHoaDon += Convert.ToInt32(row["SoLuong"]);
                    donGiaTheoHoaDon = Convert.ToDecimal(row["DonGia"]);
                }
                else
                {
                    result.DanhSachPhuPhi.Add(new ChiTietPhuPhiItem
                    {
                        MaKhoanPhi = row["MaKhoanPhi"].ToString(),
                        TenPhuPhi = row["TenKhoanThu"].ToString(),
                        SoLuong = Convert.ToInt32(row["SoLuong"]),
                        DonGia = Convert.ToDecimal(row["DonGia"]),
                        ThanhTien = Convert.ToDecimal(row["ThanhTien"]),
                        BatBuoc = Convert.ToBoolean(row["BatBuoc"])
                    });
                }
            }

            result.DonGiaTinChi = donGiaTheoHoaDon > 0m
                ? donGiaTheoHoaDon
                : LayDonGiaTinChi(sv.MaHeDaoTao, maHocKy);

            // 3. Lấy danh sách môn học theo DangKyHocPhan (nếu có) hoặc ChuongTrinhChuyenNganh
            result.DanhSachMonHoc = LayDanhSachMonHoc(sv.MaSV, sv.MaChuyenNganh, maHocKy, soHocKy, result.DonGiaTinChi);

            int tongTinChiMonHoc = 0;
            decimal tongTienMonHoc = 0m;
            foreach (ChiTietMonHocItem mon in result.DanhSachMonHoc)
            {
                tongTinChiMonHoc += mon.SoTinChi;
                tongTienMonHoc += mon.ThanhTien;
            }

            result.TongTinChi = soTinChiTheoHoaDon > 0 ? soTinChiTheoHoaDon : tongTinChiMonHoc;

            decimal chenhLechTien = result.TongHocPhi - tongTienMonHoc;
            int chenhLechTinChi = result.TongTinChi - tongTinChiMonHoc;
            if (chenhLechTien != 0m || chenhLechTinChi != 0)
            {
                result.DanhSachMonHoc.Add(new ChiTietMonHocItem
                {
                    MaMon = "",
                    TenMon = chenhLechTinChi > 0
                        ? "Học phần bổ sung theo hóa đơn"
                        : "Điều chỉnh học phí theo hóa đơn",
                    SoTinChi = chenhLechTinChi,
                    DonGia = result.DonGiaTinChi,
                    ThanhTien = chenhLechTien
                });
            }

            return result;
        }

        private static void KiemTraHocKyTrongDB(
            string maHocKy,
            string tenHocKyMacDinh,
            out bool daMoHocKy,
            out string tenHocKy,
            out string namHoc,
            out string tenHocKyHienThi)
        {
            const string sql = @"
                SELECT TenHocKy, NamHoc, NgayBatDau
                FROM dbo.HocKy
                WHERE MaHocKy = @MaHocKy";

            DataTable dt = DatabaseHelper.ExecuteQuery(
                sql,
                new SqlParameter("@MaHocKy", SqlDbType.VarChar, 15) { Value = maHocKy });

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];
                tenHocKy = row["TenHocKy"].ToString();
                namHoc = row["NamHoc"].ToString();
                DateTime ngayBatDau = Convert.ToDateTime(row["NgayBatDau"]);

                daMoHocKy = ngayBatDau.Date <= DateTime.Today;
                tenHocKyHienThi = string.Format("{0} ({1})", tenHocKy, namHoc);
                return;
            }

            daMoHocKy = false;
            tenHocKy = tenHocKyMacDinh;
            namHoc = TachNamHocTuMaHocKy(maHocKy);
            tenHocKyHienThi = string.Format("{0} ({1})", tenHocKyMacDinh, maHocKy);
        }

        private static string TachNamHocTuMaHocKy(string maHocKy)
        {
            if (string.IsNullOrWhiteSpace(maHocKy))
            {
                return "";
            }

            string[] parts = maHocKy.Split('_');
            if (parts.Length >= 3)
            {
                return parts[1] + "-" + parts[2];
            }

            return "";
        }

        private static decimal LayDonGiaTinChi(string maHeDaoTao, string maHocKy)
        {
            if (string.IsNullOrWhiteSpace(maHeDaoTao))
            {
                return 0m;
            }

            const string sql = @"
                SELECT TOP 1 DonGia
                FROM dbo.DonGiaTinChi
                WHERE MaHeDaoTao = @MaHeDaoTao
                ORDER BY CASE
                             WHEN MaHocKy = @MaHocKy THEN 0
                             WHEN MaHocKy IS NULL THEN 1
                             ELSE 2
                         END,
                         NgayApDung DESC";

            DataTable dt = DatabaseHelper.ExecuteQuery(
                sql,
                new SqlParameter("@MaHeDaoTao", SqlDbType.VarChar, 10) { Value = maHeDaoTao },
                new SqlParameter("@MaHocKy", SqlDbType.VarChar, 15) { Value = maHocKy });

            if (dt.Rows.Count > 0 && dt.Rows[0]["DonGia"] != DBNull.Value)
            {
                return Convert.ToDecimal(dt.Rows[0]["DonGia"]);
            }

            return 0m;
        }

        private static List<ChiTietMonHocItem> LayDanhSachMonHoc(
            string maSV,
            string maChuyenNganh,
            string maHocKy,
            int soHocKy,
            decimal donGiaTinChi)
        {
            List<ChiTietMonHocItem> danhSach = new List<ChiTietMonHocItem>();

            const string sqlDangKy = @"
                SELECT mh.MaMon, mh.TenMon, mh.SoTinChi
                FROM dbo.DangKyHocPhan dk
                INNER JOIN dbo.MonHoc mh ON dk.MaMon = mh.MaMon
                WHERE dk.MaSV = @MaSV AND dk.MaHocKy = @MaHocKy
                ORDER BY mh.MaMon";

            DataTable dtMon = DatabaseHelper.ExecuteQuery(
                sqlDangKy,
                new SqlParameter("@MaSV", SqlDbType.VarChar, 15) { Value = maSV },
                new SqlParameter("@MaHocKy", SqlDbType.VarChar, 15) { Value = maHocKy });

            if (dtMon.Rows.Count == 0 && !string.IsNullOrWhiteSpace(maChuyenNganh))
            {
                const string sqlCTDT = @"
                    SELECT mh.MaMon, mh.TenMon, mh.SoTinChi
                    FROM dbo.ChuongTrinhChuyenNganh ct
                    INNER JOIN dbo.MonHoc mh ON ct.MaMon = mh.MaMon
                    WHERE ct.MaChuyenNganh = @MaChuyenNganh
                      AND ct.HocKyDuKien = @HocKyDuKien
                    ORDER BY mh.MaMon";

                dtMon = DatabaseHelper.ExecuteQuery(
                    sqlCTDT,
                    new SqlParameter("@MaChuyenNganh", SqlDbType.VarChar, 10) { Value = maChuyenNganh },
                    new SqlParameter("@HocKyDuKien", SqlDbType.Int) { Value = soHocKy });
            }

            foreach (DataRow row in dtMon.Rows)
            {
                int soTinChi = Convert.ToInt32(row["SoTinChi"]);
                danhSach.Add(new ChiTietMonHocItem
                {
                    MaMon = row["MaMon"].ToString(),
                    TenMon = row["TenMon"].ToString(),
                    SoTinChi = soTinChi,
                    DonGia = donGiaTinChi,
                    ThanhTien = soTinChi * donGiaTinChi
                });
            }

            return danhSach;
        }
    }
}
