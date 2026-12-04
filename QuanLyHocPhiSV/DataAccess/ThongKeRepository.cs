using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;

namespace QuanLyHocPhiSV.DataAccess
{
    public class DanhMucItem
    {
        public string Ma { get; set; }
        public string Ten { get; set; }

        public override string ToString()
        {
            return Ten;
        }
    }

    public class BoLocThongKe
    {
        public string MaKhoa { get; set; }
        public string MaNganh { get; set; }
        public string MaChuyenNganh { get; set; }
        public string NamHoc { get; set; }
        public string MaHocKy { get; set; }
        public string TrangThaiThanhToan { get; set; }
        public string PhuongThucThanhToan { get; set; }
        public bool LocTheoNgay { get; set; }
        public DateTime TuNgay { get; set; }
        public DateTime DenNgay { get; set; }

        public BoLocThongKe()
        {
            MaKhoa = "";
            MaNganh = "";
            MaChuyenNganh = "";
            NamHoc = "";
            MaHocKy = "";
            TrangThaiThanhToan = "";
            PhuongThucThanhToan = "";
            LocTheoNgay = false;
            TuNgay = DateTime.Today.AddMonths(-6);
            DenNgay = DateTime.Today;
        }
    }

    public class ChiSoTongQuanThongKe
    {
        public int TongSinhVien { get; set; }
        public int SoSVDaThanhToan { get; set; }
        public int SoSVChuaThanhToan { get; set; }
        public double TyLeDaThanhToan { get; set; }
        public double TyLeChuaThanhToan { get; set; }
        public int SoHoaDonDaThanhToan { get; set; }
        public int SoHoaDonChuaThanhToan { get; set; }
        public int SoGiaoDich { get; set; }
        public decimal TongTienDaThu { get; set; }
    }

    public static class ThongKeRepository
    {
        public static DataTable LayDanhSachDonGiaTinChi(string maHeDaoTao)
        {
            const string sql = @"
                SELECT dg.MaHeDaoTao,
                       hdt.TenHeDaoTao,
                       ISNULL(dg.MaHocKy, N'Mặc định') AS MaHocKy,
                       dg.DonGia,
                       dg.NgayApDung
                FROM dbo.DonGiaTinChi dg
                INNER JOIN dbo.HeDaoTao hdt ON dg.MaHeDaoTao = hdt.MaHeDaoTao
                WHERE (@MaHeDaoTao = '' OR dg.MaHeDaoTao = @MaHeDaoTao)
                ORDER BY dg.NgayApDung DESC, dg.MaDonGia DESC";

            return DatabaseHelper.ExecuteQuery(
                sql,
                new SqlParameter("@MaHeDaoTao", SqlDbType.VarChar, 10) { Value = maHeDaoTao ?? "" });
        }

        public static DataTable LayDanhSachKhoanPhi()
        {
            const string sql = @"
                SELECT MaKhoanPhi,
                       TenKhoanPhi,
                       SoTienMacDinh,
                       BatBuoc,
                       ISNULL(MoTa, N'') AS MoTa
                FROM dbo.KhoanPhi
                ORDER BY BatBuoc DESC, MaKhoanPhi ASC";

            return DatabaseHelper.ExecuteQuery(sql);
        }

        public static List<DanhMucItem> LayDanhMucKhoa()
        {
            return DocDanhMuc("SELECT MaKhoa, TenKhoa FROM dbo.Khoa ORDER BY TenKhoa");
        }

        public static List<DanhMucItem> LayDanhMucHeDaoTao()
        {
            return DocDanhMuc("SELECT MaHeDaoTao, TenHeDaoTao FROM dbo.HeDaoTao ORDER BY TenHeDaoTao");
        }

        public static List<DanhMucItem> LayDanhMucNganh(string maKhoa)
        {
            const string sql = @"
                SELECT MaNganh, TenNganh
                FROM dbo.Nganh
                WHERE (@MaKhoa = '' OR MaKhoa = @MaKhoa)
                ORDER BY TenNganh";

            return DocDanhMuc(
                sql,
                new SqlParameter("@MaKhoa", SqlDbType.VarChar, 10) { Value = maKhoa ?? "" });
        }

        public static List<DanhMucItem> LayDanhMucChuyenNganh(string maKhoa, string maNganh)
        {
            const string sql = @"
                SELECT cn.MaChuyenNganh, cn.TenChuyenNganh
                FROM dbo.ChuyenNganh cn
                INNER JOIN dbo.Nganh n ON cn.MaNganh = n.MaNganh
                WHERE (@MaKhoa = '' OR n.MaKhoa = @MaKhoa)
                  AND (@MaNganh = '' OR cn.MaNganh = @MaNganh)
                ORDER BY cn.TenChuyenNganh";

            return DocDanhMuc(
                sql,
                new SqlParameter("@MaKhoa", SqlDbType.VarChar, 10) { Value = maKhoa ?? "" },
                new SqlParameter("@MaNganh", SqlDbType.VarChar, 10) { Value = maNganh ?? "" });
        }

        public static List<string> LayDanhSachNamHoc()
        {
            List<string> list = new List<string>();
            DataTable dt = DatabaseHelper.ExecuteQuery("SELECT DISTINCT NamHoc FROM dbo.HocKy ORDER BY NamHoc DESC");
            foreach (DataRow row in dt.Rows)
            {
                list.Add(row[0].ToString());
            }
            return list;
        }

        public static List<DanhMucItem> LayDanhMucHocKy(string namHoc)
        {
            const string sql = @"
                SELECT MaHocKy, TenHocKy + N' (' + NamHoc + N')' AS TenHienThi
                FROM dbo.HocKy
                WHERE (@NamHoc = '' OR NamHoc = @NamHoc)
                ORDER BY NgayBatDau DESC, MaHocKy DESC";

            return DocDanhMuc(
                sql,
                new SqlParameter("@NamHoc", SqlDbType.VarChar, 20) { Value = namHoc ?? "" });
        }

        public static List<string> LayDanhSachPhuongThuc()
        {
            List<string> list = new List<string>();
            DataTable dt = DatabaseHelper.ExecuteQuery("SELECT DISTINCT PhuongThuc FROM dbo.ThanhToan WHERE PhuongThuc IS NOT NULL ORDER BY PhuongThuc");
            foreach (DataRow row in dt.Rows)
            {
                string val = row[0].ToString().Trim();
                if (!string.IsNullOrEmpty(val) && !list.Contains(val))
                {
                    list.Add(val);
                }
            }
            if (!list.Contains("Chuyển khoản")) list.Add("Chuyển khoản");
            if (!list.Contains("Tiền mặt")) list.Add("Tiền mặt");
            return list;
        }

        private static List<DanhMucItem> DocDanhMuc(string sql, params SqlParameter[] parameters)
        {
            List<DanhMucItem> list = new List<DanhMucItem>();
            DataTable dt = DatabaseHelper.ExecuteQuery(sql, parameters);
            foreach (DataRow row in dt.Rows)
            {
                list.Add(new DanhMucItem
                {
                    Ma = row[0].ToString(),
                    Ten = row[1].ToString()
                });
            }
            return list;
        }

        private static SqlParameter[] TaoThamSoBoLoc(BoLocThongKe loc)
        {
            DateTime tuNgay = loc.TuNgay.Date;
            DateTime denNgayTiep = loc.DenNgay.Date.AddDays(1);
            bool coLocGiaoDich = !string.IsNullOrEmpty(loc.PhuongThucThanhToan) || loc.LocTheoNgay;

            return new[]
            {
                new SqlParameter("@MaKhoa", SqlDbType.VarChar, 10) { Value = loc.MaKhoa ?? "" },
                new SqlParameter("@MaNganh", SqlDbType.VarChar, 10) { Value = loc.MaNganh ?? "" },
                new SqlParameter("@MaChuyenNganh", SqlDbType.VarChar, 10) { Value = loc.MaChuyenNganh ?? "" },
                new SqlParameter("@NamHoc", SqlDbType.VarChar, 20) { Value = loc.NamHoc ?? "" },
                new SqlParameter("@MaHocKy", SqlDbType.VarChar, 15) { Value = loc.MaHocKy ?? "" },
                new SqlParameter("@TrangThai", SqlDbType.NVarChar, 30) { Value = loc.TrangThaiThanhToan ?? "" },
                new SqlParameter("@PhuongThuc", SqlDbType.NVarChar, 50) { Value = loc.PhuongThucThanhToan ?? "" },
                new SqlParameter("@LocTheoNgay", SqlDbType.Bit) { Value = loc.LocTheoNgay ? 1 : 0 },
                new SqlParameter("@CoLocGiaoDich", SqlDbType.Bit) { Value = coLocGiaoDich ? 1 : 0 },
                new SqlParameter("@TuNgay", SqlDbType.DateTime) { Value = tuNgay },
                new SqlParameter("@DenNgayTiep", SqlDbType.DateTime) { Value = denNgayTiep }
            };
        }

        /// <summary>
        /// CTE dùng chung đảm bảo:
        /// - Không đếm trùng sinh viên khi một sinh viên có nhiều hóa đơn ở các học kỳ khác nhau.
        /// - Tách biệt rõ 3 chỉ số: Số sinh viên, Số hóa đơn, Số giao dịch thanh toán.
        /// - Khi chưa bật bộ lọc Phương thức / Ngày TT: sinh viên chưa có hóa đơn Đã thanh toán trong kỳ đang xét đều tính vào Chưa thanh toán.
        /// - Khi bật bộ lọc Phương thức hoặc Ngày TT: lọc đúng tập giao dịch và sinh viên phát sinh giao dịch khớp điều kiện đó.
        /// </summary>
        private const string CteCoSo = @"
            WITH HoaDonPhamVi AS (
                SELECT hd.MaHoaDon,
                       hd.MaSV,
                       hd.MaHocKy,
                       hk.TenHocKy,
                       hk.NamHoc,
                       hd.TongPhaiThu,
                       hd.TrangThai AS TrangThaiHoaDon,
                       tt.MaThanhToan,
                       tt.SoTienThanhToan,
                       tt.NgayThanhToan,
                       tt.PhuongThuc,
                       CASE
                           WHEN hd.TrangThai = N'Đã thanh toán'
                                AND tt.MaThanhToan IS NOT NULL
                                AND (@PhuongThuc = N'' OR tt.PhuongThuc = @PhuongThuc)
                                AND (@LocTheoNgay = 0 OR (tt.NgayThanhToan >= @TuNgay AND tt.NgayThanhToan < @DenNgayTiep))
                           THEN 1
                           ELSE 0
                       END AS HopLeDaTT,
                       CASE
                           WHEN hd.TrangThai <> N'Đã thanh toán' AND @CoLocGiaoDich = 0
                           THEN 1
                           ELSE 0
                       END AS HopLeChuaTT
                FROM dbo.HoaDon hd
                INNER JOIN dbo.HocKy hk ON hd.MaHocKy = hk.MaHocKy
                LEFT JOIN dbo.ThanhToan tt ON hd.MaHoaDon = tt.MaHoaDon
                WHERE (@NamHoc = '' OR hk.NamHoc = @NamHoc)
                  AND (@MaHocKy = '' OR hd.MaHocKy = @MaHocKy)
            ),
            TongHopTheoSV AS (
                SELECT sv.MaSV,
                       sv.HoTen,
                       sv.MaKhoa,
                       k.TenKhoa,
                       sv.MaNganh,
                       n.TenNganh,
                       ISNULL(sv.MaChuyenNganh, '') AS MaChuyenNganh,
                       ISNULL(cn.TenChuyenNganh, N'Chưa phân chuyên ngành') AS TenChuyenNganh,
                       sv.MaHeDaoTao,
                       hdt.TenHeDaoTao,
                       SUM(CASE WHEN hdpv.HopLeDaTT = 1 THEN 1 ELSE 0 END) AS SoHDDaTT,
                       SUM(CASE WHEN hdpv.HopLeChuaTT = 1 THEN 1 ELSE 0 END) AS SoHDChuaTT,
                       SUM(CASE WHEN hdpv.HopLeDaTT = 1 AND hdpv.MaThanhToan IS NOT NULL THEN 1 ELSE 0 END) AS SoGiaoDich,
                       SUM(CASE WHEN hdpv.HopLeDaTT = 1 OR hdpv.HopLeChuaTT = 1 THEN ISNULL(hdpv.TongPhaiThu, 0) ELSE 0 END) AS TongPhaiThu,
                       SUM(CASE WHEN hdpv.HopLeDaTT = 1 THEN ISNULL(hdpv.SoTienThanhToan, 0) ELSE 0 END) AS TongDaDong,
                       CASE WHEN SUM(CASE WHEN hdpv.HopLeDaTT = 1 THEN 1 ELSE 0 END) > 0 THEN 1 ELSE 0 END AS DaThanhToan
                FROM dbo.SinhVien sv
                INNER JOIN dbo.Khoa k ON sv.MaKhoa = k.MaKhoa
                INNER JOIN dbo.Nganh n ON sv.MaNganh = n.MaNganh
                INNER JOIN dbo.HeDaoTao hdt ON sv.MaHeDaoTao = hdt.MaHeDaoTao
                LEFT JOIN dbo.ChuyenNganh cn ON sv.MaChuyenNganh = cn.MaChuyenNganh
                LEFT JOIN HoaDonPhamVi hdpv ON sv.MaSV = hdpv.MaSV
                WHERE (@MaKhoa = '' OR sv.MaKhoa = @MaKhoa)
                  AND (@MaNganh = '' OR sv.MaNganh = @MaNganh)
                  AND (@MaChuyenNganh = '' OR sv.MaChuyenNganh = @MaChuyenNganh)
                GROUP BY sv.MaSV, sv.HoTen, sv.MaKhoa, k.TenKhoa,
                         sv.MaNganh, n.TenNganh, sv.MaChuyenNganh, cn.TenChuyenNganh,
                         sv.MaHeDaoTao, hdt.TenHeDaoTao
            ),
            SinhVienKetQua AS (
                SELECT *
                FROM TongHopTheoSV
                WHERE (@CoLocGiaoDich = 0 OR DaThanhToan = 1)
                  AND (@TrangThai = N''
                       OR (@TrangThai = N'Đã thanh toán' AND DaThanhToan = 1)
                       OR (@TrangThai = N'Chưa thanh toán' AND DaThanhToan = 0))
            )
        ";

        public static ChiSoTongQuanThongKe LayChiSoTongQuan(BoLocThongKe loc)
        {
            string sql = CteCoSo + @"
                SELECT COUNT(MaSV) AS TongSV,
                       ISNULL(SUM(CASE WHEN DaThanhToan = 1 THEN 1 ELSE 0 END), 0) AS SVDaTT,
                       ISNULL(SUM(CASE WHEN DaThanhToan = 0 THEN 1 ELSE 0 END), 0) AS SVChuaTT,
                       ISNULL(SUM(CASE WHEN @TrangThai = N'Chưa thanh toán' THEN 0 ELSE SoHDDaTT END), 0) AS HDDaTT,
                       ISNULL(SUM(CASE WHEN @TrangThai = N'Đã thanh toán' THEN 0 ELSE SoHDChuaTT END), 0) AS HDChuaTT,
                       ISNULL(SUM(CASE WHEN @TrangThai = N'Chưa thanh toán' THEN 0 ELSE SoGiaoDich END), 0) AS SoGD,
                       ISNULL(SUM(CASE WHEN @TrangThai = N'Chưa thanh toán' THEN 0 ELSE TongDaDong END), 0) AS TongThu
                FROM SinhVienKetQua;";

            DataTable dt = DatabaseHelper.ExecuteQuery(sql, TaoThamSoBoLoc(loc));
            ChiSoTongQuanThongKe kq = new ChiSoTongQuanThongKe();
            if (dt.Rows.Count == 0)
            {
                return kq;
            }

            DataRow r = dt.Rows[0];
            kq.TongSinhVien = Convert.ToInt32(r["TongSV"]);
            kq.SoSVDaThanhToan = Convert.ToInt32(r["SVDaTT"]);
            kq.SoSVChuaThanhToan = Convert.ToInt32(r["SVChuaTT"]);
            kq.SoHoaDonDaThanhToan = Convert.ToInt32(r["HDDaTT"]);
            kq.SoHoaDonChuaThanhToan = Convert.ToInt32(r["HDChuaTT"]);
            kq.SoGiaoDich = Convert.ToInt32(r["SoGD"]);
            kq.TongTienDaThu = Convert.ToDecimal(r["TongThu"]);

            if (kq.TongSinhVien > 0)
            {
                kq.TyLeDaThanhToan = Math.Round(kq.SoSVDaThanhToan * 100.0 / kq.TongSinhVien, 1);
                kq.TyLeChuaThanhToan = Math.Round(kq.SoSVChuaThanhToan * 100.0 / kq.TongSinhVien, 1);
            }

            return kq;
        }

        public static DataTable LayThongKeTheoChuyenNganh(BoLocThongKe loc)
        {
            string sql = CteCoSo + @"
                SELECT TenKhoa,
                       TenNganh,
                       TenChuyenNganh,
                       TenHeDaoTao,
                       COUNT(MaSV) AS TongSV,
                       SUM(CASE WHEN DaThanhToan = 1 THEN 1 ELSE 0 END) AS SVDaTT,
                       SUM(CASE WHEN DaThanhToan = 0 THEN 1 ELSE 0 END) AS SVChuaTT,
                       CAST(ROUND(SUM(CASE WHEN DaThanhToan = 1 THEN 1.0 ELSE 0.0 END) * 100.0 / NULLIF(COUNT(MaSV), 0), 1) AS DECIMAL(5, 1)) AS TyLeHoanThanh,
                       SUM(CASE WHEN @TrangThai = N'Chưa thanh toán' THEN 0 ELSE TongDaDong END) AS TongTienDaThu
                FROM SinhVienKetQua
                GROUP BY TenKhoa, TenNganh, TenChuyenNganh, TenHeDaoTao
                ORDER BY TenKhoa, TenNganh, TenChuyenNganh;";

            return DatabaseHelper.ExecuteQuery(sql, TaoThamSoBoLoc(loc));
        }

        public static DataTable LayThongKeTheoKhoa(BoLocThongKe loc)
        {
            string sql = CteCoSo + @"
                SELECT MaKhoa,
                       TenKhoa,
                       COUNT(MaSV) AS TongSV,
                       SUM(CASE WHEN DaThanhToan = 1 THEN 1 ELSE 0 END) AS SVDaTT,
                       SUM(CASE WHEN DaThanhToan = 0 THEN 1 ELSE 0 END) AS SVChuaTT,
                       CAST(ROUND(SUM(CASE WHEN DaThanhToan = 1 THEN 1.0 ELSE 0.0 END) * 100.0 / NULLIF(COUNT(MaSV), 0), 1) AS DECIMAL(5, 1)) AS TyLeHoanThanh,
                       SUM(CASE WHEN @TrangThai = N'Chưa thanh toán' THEN 0 ELSE TongDaDong END) AS TongTienDaThu
                FROM SinhVienKetQua
                GROUP BY MaKhoa, TenKhoa
                ORDER BY TenKhoa;";

            return DatabaseHelper.ExecuteQuery(sql, TaoThamSoBoLoc(loc));
        }

        public static DataTable LayDanhSachTrangThaiSinhVien(BoLocThongKe loc)
        {
            string sql = CteCoSo + @"
                SELECT MaSV,
                       HoTen,
                       TenKhoa,
                       TenChuyenNganh,
                       TenHeDaoTao,
                       SoHDDaTT,
                       SoHDChuaTT,
                       TongDaDong,
                       CASE WHEN DaThanhToan = 1 THEN N'Đã thanh toán' ELSE N'Chưa thanh toán' END AS TrangThai
                FROM SinhVienKetQua
                ORDER BY MaSV;";

            return DatabaseHelper.ExecuteQuery(sql, TaoThamSoBoLoc(loc));
        }

        public static DataTable LayThongKeGiaoDichTheoNgay(BoLocThongKe loc)
        {
            const string sql = @"
                SELECT CAST(tt.NgayThanhToan AS DATE) AS NgayTT,
                       COUNT(tt.MaThanhToan) AS SoGiaoDich,
                       SUM(CASE WHEN tt.PhuongThuc = N'Chuyển khoản' THEN 1 ELSE 0 END) AS SoChuyenKhoan,
                       SUM(CASE WHEN tt.PhuongThuc = N'Tiền mặt' THEN 1 ELSE 0 END) AS SoTienMat,
                       SUM(tt.SoTienThanhToan) AS TongTienThu
                FROM dbo.ThanhToan tt
                INNER JOIN dbo.HoaDon hd ON tt.MaHoaDon = hd.MaHoaDon
                INNER JOIN dbo.HocKy hk ON hd.MaHocKy = hk.MaHocKy
                INNER JOIN dbo.SinhVien sv ON hd.MaSV = sv.MaSV
                WHERE hd.TrangThai = N'Đã thanh toán'
                  AND (@TrangThai <> N'Chưa thanh toán')
                  AND (@MaKhoa = '' OR sv.MaKhoa = @MaKhoa)
                  AND (@MaNganh = '' OR sv.MaNganh = @MaNganh)
                  AND (@MaChuyenNganh = '' OR sv.MaChuyenNganh = @MaChuyenNganh)
                  AND (@NamHoc = '' OR hk.NamHoc = @NamHoc)
                  AND (@MaHocKy = '' OR hd.MaHocKy = @MaHocKy)
                  AND (@PhuongThuc = N'' OR tt.PhuongThuc = @PhuongThuc)
                  AND (@LocTheoNgay = 0 OR (tt.NgayThanhToan >= @TuNgay AND tt.NgayThanhToan < @DenNgayTiep))
                GROUP BY CAST(tt.NgayThanhToan AS DATE)
                ORDER BY CAST(tt.NgayThanhToan AS DATE) ASC;";

            return DatabaseHelper.ExecuteQuery(sql, TaoThamSoBoLoc(loc));
        }

        public static DataTable LayChiTietGiaoDich(BoLocThongKe loc)
        {
            const string sql = @"
                SELECT tt.MaThanhToan,
                       hd.MaHoaDon,
                       sv.MaSV,
                       sv.HoTen,
                       hk.TenHocKy + N' (' + hk.NamHoc + N')' AS HocKy,
                       CONVERT(VARCHAR(10), tt.NgayThanhToan, 103) AS NgayTT,
                       CONVERT(VARCHAR(5), tt.NgayThanhToan, 108) AS GioTT,
                       tt.PhuongThuc,
                       tt.SoTienThanhToan
                FROM dbo.ThanhToan tt
                INNER JOIN dbo.HoaDon hd ON tt.MaHoaDon = hd.MaHoaDon
                INNER JOIN dbo.HocKy hk ON hd.MaHocKy = hk.MaHocKy
                INNER JOIN dbo.SinhVien sv ON hd.MaSV = sv.MaSV
                WHERE hd.TrangThai = N'Đã thanh toán'
                  AND (@TrangThai <> N'Chưa thanh toán')
                  AND (@MaKhoa = '' OR sv.MaKhoa = @MaKhoa)
                  AND (@MaNganh = '' OR sv.MaNganh = @MaNganh)
                  AND (@MaChuyenNganh = '' OR sv.MaChuyenNganh = @MaChuyenNganh)
                  AND (@NamHoc = '' OR hk.NamHoc = @NamHoc)
                  AND (@MaHocKy = '' OR hd.MaHocKy = @MaHocKy)
                  AND (@PhuongThuc = N'' OR tt.PhuongThuc = @PhuongThuc)
                  AND (@LocTheoNgay = 0 OR (tt.NgayThanhToan >= @TuNgay AND tt.NgayThanhToan < @DenNgayTiep))
                ORDER BY tt.NgayThanhToan DESC, tt.MaThanhToan DESC;";

            return DatabaseHelper.ExecuteQuery(sql, TaoThamSoBoLoc(loc));
        }

        public static DataTable LayThongKeTheoPhuongThuc(BoLocThongKe loc)
        {
            const string sql = @"
                SELECT tt.PhuongThuc,
                       COUNT(tt.MaThanhToan) AS SoGiaoDich,
                       SUM(tt.SoTienThanhToan) AS TongTienThu
                FROM dbo.ThanhToan tt
                INNER JOIN dbo.HoaDon hd ON tt.MaHoaDon = hd.MaHoaDon
                INNER JOIN dbo.HocKy hk ON hd.MaHocKy = hk.MaHocKy
                INNER JOIN dbo.SinhVien sv ON hd.MaSV = sv.MaSV
                WHERE hd.TrangThai = N'Đã thanh toán'
                  AND (@TrangThai <> N'Chưa thanh toán')
                  AND (@MaKhoa = '' OR sv.MaKhoa = @MaKhoa)
                  AND (@MaNganh = '' OR sv.MaNganh = @MaNganh)
                  AND (@MaChuyenNganh = '' OR sv.MaChuyenNganh = @MaChuyenNganh)
                  AND (@NamHoc = '' OR hk.NamHoc = @NamHoc)
                  AND (@MaHocKy = '' OR hd.MaHocKy = @MaHocKy)
                  AND (@PhuongThuc = N'' OR tt.PhuongThuc = @PhuongThuc)
                  AND (@LocTheoNgay = 0 OR (tt.NgayThanhToan >= @TuNgay AND tt.NgayThanhToan < @DenNgayTiep))
                GROUP BY tt.PhuongThuc
                ORDER BY TongTienThu DESC;";

            return DatabaseHelper.ExecuteQuery(sql, TaoThamSoBoLoc(loc));
        }
    }
}
