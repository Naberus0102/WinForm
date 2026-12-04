using System;
using System.Windows.Forms;
using QuanLyHocPhiSV.DataAccess;

namespace QuanLyHocPhiSV
{
    public partial class Form3 : Form
    {
        private readonly string _maSV;
        private readonly int _soHocKy;
        private readonly string _tenHocKy;

        public Form3()
            : this("", 1, "Học kỳ 1")
        {
        }

        public Form3(string maSV, int soHocKy, string tenHocKy)
        {
            InitializeComponent();
            _maSV = (maSV ?? "").Trim();
            _soHocKy = soHocKy > 0 ? soHocKy : 1;
            _tenHocKy = string.IsNullOrWhiteSpace(tenHocKy) ? "Học kỳ " + _soHocKy : tenHocKy.Trim();

            CauHinhBangChiTiet();
        }

        private void CauHinhBangChiTiet()
        {
            dgvChiTietHocPhi.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgvChiTietHocPhi.MultiSelect = false;
            dgvChiTietHocPhi.AllowUserToDeleteRows = false;
            dgvChiTietHocPhi.AllowUserToResizeRows = false;

            clnSTT.FillWeight = 10F;
            clnSTT.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            clnTenHP.FillWeight = 42F;
            clnSTC.FillWeight = 14F;
            clnSTC.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            clnDonGia.FillWeight = 17F;
            clnDonGia.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            clnThanhTien.FillWeight = 17F;
            clnThanhTien.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;

            dgvChiTietPhuPhi.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgvChiTietPhuPhi.MultiSelect = false;
            dgvChiTietPhuPhi.AllowUserToDeleteRows = false;
            dgvChiTietPhuPhi.AllowUserToResizeRows = false;

            dataGridViewTextBoxColumn1.FillWeight = 10F;
            dataGridViewTextBoxColumn1.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            clnTenPhuPhi.FillWeight = 42F;
            dataGridViewTextBoxColumn2.FillWeight = 17F;
            dataGridViewTextBoxColumn2.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            clnSoLuong.FillWeight = 14F;
            clnSoLuong.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
            dataGridViewTextBoxColumn3.FillWeight = 17F;
            dataGridViewTextBoxColumn3.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
        }

        private void Form3_Load(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(_maSV))
            {
                MessageBox.Show(
                    "Không có thông tin sinh viên để hiển thị chi tiết học phí.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                Close();
                return;
            }

            TaiChiTietHocPhi();
        }

        private void TaiChiTietHocPhi()
        {
            try
            {
                ThongTinHocPhiHocKy duLieu = HocPhiRepository.LayChiTietHocPhiHocKy(_maSV, _soHocKy, _tenHocKy);
                if (duLieu == null)
                {
                    MessageBox.Show(
                        "Không tìm thấy dữ liệu của sinh viên có mã: " + _maSV,
                        "Thông báo",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                    Close();
                    return;
                }

                if (!duLieu.CoHoaDon)
                {
                    dgvChiTietHocPhi.Rows.Clear();
                    dgvChiTietPhuPhi.Rows.Clear();
                    txtTongHocPhi.Text = "0 đ";
                    txtTongPhuPhi.Text = "0 đ";
                    txtTongPhaiThu.Text = "0 đ";

                    string thongBao = duLieu.ChuaHocDen
                        ? "Học kỳ này sinh viên chưa học đến, chưa có thông tin các khoản thanh toán."
                        : "Học kỳ này chưa có hóa đơn, chưa có thông tin các khoản thanh toán.";
                    MessageBox.Show(thongBao, "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    Close();
                    return;
                }

                Text = string.Format(
                    "Chi tiết học phí - {0} - {1} ({2})",
                    duLieu.SinhVien.MaSV,
                    duLieu.SinhVien.HoTen,
                    duLieu.TenHocKyHienThi);

                // 1. Nạp danh sách học phần và học phí tín chỉ
                dgvChiTietHocPhi.Rows.Clear();
                int sttMon = 1;
                foreach (ChiTietMonHocItem mon in duLieu.DanhSachMonHoc)
                {
                    string tenHienThi = string.IsNullOrWhiteSpace(mon.MaMon)
                        ? mon.TenMon
                        : string.Format("{0} - {1}", mon.MaMon, mon.TenMon);

                    dgvChiTietHocPhi.Rows.Add(
                        sttMon++,
                        tenHienThi,
                        mon.SoTinChi,
                        string.Format("{0:N0} đ", mon.DonGia),
                        string.Format("{0:N0} đ", mon.ThanhTien));
                }

                // 2. Nạp danh sách phụ phí
                dgvChiTietPhuPhi.Rows.Clear();
                int sttPhi = 1;
                foreach (ChiTietPhuPhiItem phi in duLieu.DanhSachPhuPhi)
                {
                    string tenPhi = phi.BatBuoc
                        ? phi.TenPhuPhi + " (Bắt buộc)"
                        : phi.TenPhuPhi + " (Tùy chọn)";

                    dgvChiTietPhuPhi.Rows.Add(
                        sttPhi++,
                        tenPhi,
                        string.Format("{0:N0} đ", phi.DonGia),
                        phi.SoLuong,
                        string.Format("{0:N0} đ", phi.ThanhTien));
                }

                txtTongHocPhi.Text = string.Format("{0:N0} đ", duLieu.TongHocPhi);
                txtTongPhuPhi.Text = string.Format("{0:N0} đ", duLieu.TongPhuPhi);
                txtTongPhaiThu.Text = string.Format("{0:N0} đ", duLieu.TongPhaiThu);

                dgvChiTietHocPhi.ClearSelection();
                dgvChiTietPhuPhi.ClearSelection();
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Lỗi khi tải chi tiết học phí từ cơ sở dữ liệu.\n\nChi tiết: " + ex.Message,
                    "Lỗi cơ sở dữ liệu",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                Close();
            }
        }

        private void btnDong_Click(object sender, EventArgs e)
        {
            Close();
        }
    }
}
