using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace QLHocPhiSV
{
    public class QuanLyHocPhi
    {
        public string MaSV { get; set; }
        public string HoTen { get; set; }
        public string GioiTinh { get; set; }
        public string NgaySinh { get; set; }
        public string Email { get; set; }
        public string Lop { get; set; }

        public string MaHeDaoTao { get; set; }
        public string HeDaoTao { get; set; }
        public string Khoa { get; set; }
        public string Nganh { get; set; }
        public string MaChuyenNganh { get; set; }
        public string ChuyenNganh { get; set; }
        public int NamNhapHoc { get; set; }

        public int SoHocKy { get; set; }
        public string MaHocKy { get; set; }
        public string HocKy { get; set; }
        public string MaHoaDon { get; set; }
        public string TrangThai { get; set; }
        public string NgayDong { get; set; }
        public decimal TongThanhToan { get; set; }

        public QuanLyHocPhi()
        {
            MaSV = "";
            HoTen = "";
            GioiTinh = "";
            NgaySinh = "";
            Email = "";
            Lop = "";
            MaHeDaoTao = "";
            HeDaoTao = "";
            Khoa = "";
            Nganh = "";
            MaChuyenNganh = "";
            ChuyenNganh = "";
            NamNhapHoc = 0;
            SoHocKy = 1;
            MaHocKy = "";
            HocKy = "";
            MaHoaDon = "";
            TrangThai = "";
            NgayDong = "";
            TongThanhToan = 0;
        }
    }
}
