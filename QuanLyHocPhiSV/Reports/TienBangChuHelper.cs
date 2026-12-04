using System;
using System.Text;

namespace QuanLyHocPhiSV.Reports
{
    public static class TienBangChuHelper
    {
        private static readonly string[] ChuSo =
        {
            "không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín"
        };

        private static readonly string[] DonViNhom =
        {
            "", "nghìn", "triệu", "tỷ", "nghìn tỷ", "triệu tỷ"
        };

        /// <summary>
        /// Chuyển số tiền (VNĐ) thành chuỗi tiếng Việt chuẩn tài chính.
        /// Ví dụ: 7050000 -> "Bảy triệu không trăm năm mươi nghìn đồng chẵn"
        /// </summary>
        public static string ChuyenSangChu(decimal soTien)
        {
            long giaTri = (long)Math.Round(Math.Abs(soTien), 0, MidpointRounding.AwayFromZero);
            if (giaTri == 0)
            {
                return "Không đồng";
            }

            string prefix = soTien < 0 ? "Âm " : "";

            int[] nhom = new int[6];
            int soNhom = 0;
            while (giaTri > 0 && soNhom < nhom.Length)
            {
                nhom[soNhom++] = (int)(giaTri % 1000);
                giaTri /= 1000;
            }

            StringBuilder sb = new StringBuilder();
            bool daDocNhomTruoc = false;

            for (int i = soNhom - 1; i >= 0; i--)
            {
                int baSo = nhom[i];
                if (baSo == 0)
                {
                    continue;
                }

                string docNhom = DocBaChuSo(baSo, daDocNhomTruoc);
                if (sb.Length > 0)
                {
                    sb.Append(" ");
                }

                sb.Append(docNhom);
                if (!string.IsNullOrEmpty(DonViNhom[i]))
                {
                    sb.Append(" ").Append(DonViNhom[i]);
                }

                daDocNhomTruoc = true;
            }

            string ketQua = sb.ToString().Trim();
            if (string.IsNullOrEmpty(ketQua))
            {
                return "Không đồng";
            }

            ketQua = prefix + ketQua + " đồng chẵn";
            return char.ToUpper(ketQua[0]) + ketQua.Substring(1);
        }

        private static string DocBaChuSo(int baSo, bool docDayDuTram)
        {
            int tram = baSo / 100;
            int chuc = (baSo % 100) / 10;
            int donVi = baSo % 10;

            StringBuilder sb = new StringBuilder();

            if (tram > 0 || docDayDuTram)
            {
                sb.Append(ChuSo[tram]).Append(" trăm");
                if (chuc == 0 && donVi > 0)
                {
                    sb.Append(" linh");
                }
            }

            if (chuc > 1)
            {
                if (sb.Length > 0) sb.Append(" ");
                sb.Append(ChuSo[chuc]).Append(" mươi");
            }
            else if (chuc == 1)
            {
                if (sb.Length > 0) sb.Append(" ");
                sb.Append("mười");
            }

            if (donVi > 0)
            {
                if (sb.Length > 0) sb.Append(" ");
                if (donVi == 1 && chuc > 1)
                {
                    sb.Append("mốt");
                }
                else if (donVi == 5 && chuc >= 1)
                {
                    sb.Append("lăm");
                }
                else
                {
                    sb.Append(ChuSo[donVi]);
                }
            }

            return sb.ToString();
        }
    }
}
