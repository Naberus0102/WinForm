using System;
using System.Windows.Forms;
using QuanLyHocPhiSV.DataAccess;

namespace QuanLyHocPhiSV
{
    public partial class Form2 : Form
    {
        private readonly string _maSV;
        private readonly int _soHocKy;
        private readonly string _tenHocKy;
        private ThongTinHocPhiHocKy _duLieu;

        public Form2()
            : this("", 1, "Học kỳ 1")
        {
        }

        public Form2(string maSV, int soHocKy, string tenHocKy)
        {
            InitializeComponent();
            _maSV = (maSV ?? "").Trim();
            _soHocKy = soHocKy > 0 ? soHocKy : 1;
            _tenHocKy = string.IsNullOrWhiteSpace(tenHocKy) ? "Học kỳ " + _soHocKy : tenHocKy.Trim();
            dgvChiTiet.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgvChiTiet.MultiSelect = false;
            dgvChiTiet.AllowUserToDeleteRows = false;
            dgvChiTiet.AllowUserToResizeRows = false;
        }

        private void Form2_Load(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(_maSV))
            {
                MessageBox.Show(
                    "Không có mã sinh viên để hiển thị thông tin học phí.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                Close();
                return;
            }

            TaiDuLieuHocPhi();
        }

        private void TaiDuLieuHocPhi()
        {
            try
            {
                _duLieu = HocPhiRepository.LayChiTietHocPhiHocKy(_maSV, _soHocKy, _tenHocKy);
                if (_duLieu == null)
                {
                    MessageBox.Show(
                        "Không tìm thấy dữ liệu của sinh viên có mã: " + _maSV,
                        "Thông báo",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                    Close();
                    return;
                }

                txtMaSV.Text = string.Format("{0} - {1}", _duLieu.SinhVien.MaSV, _duLieu.SinhVien.HoTen);

                string khoaNganh = string.Format("{0} / {1}", _duLieu.SinhVien.Khoa, _duLieu.SinhVien.Nganh);
                if (!string.IsNullOrWhiteSpace(_duLieu.SinhVien.ChuyenNganh)
                    && !string.Equals(_duLieu.SinhVien.ChuyenNganh, _duLieu.SinhVien.Nganh, StringComparison.OrdinalIgnoreCase))
                {
                    khoaNganh += " (" + _duLieu.SinhVien.ChuyenNganh + ")";
                }
                txtKhoaNganh.Text = khoaNganh;

                txtHocKy.Text = _duLieu.TenHocKyHienThi;
                txtTrangThai.Text = _duLieu.TrangThai;

                if (!_duLieu.CoHoaDon)
                {
                    txtNgayDong.Text = _duLieu.ChuaHocDen ? "Chưa phát sinh" : "Chưa thanh toán";
                    txtTong.Text = "0 đ";
                    dgvChiTiet.Rows.Clear();
                    btnXemChiTiet.Enabled = false;
                    btnXemTruoc.Enabled = false;
                }
                else
                {
                    txtNgayDong.Text = string.IsNullOrEmpty(_duLieu.NgayDong) ? "Chưa thanh toán" : _duLieu.NgayDong;
                    txtTong.Text = string.Format("{0:N0} đ", _duLieu.TongPhaiThu);
                    btnXemChiTiet.Enabled = true;
                    btnXemTruoc.Enabled = true;

                    dgvChiTiet.Rows.Clear();

                    // Dòng học phí tín chỉ
                    dgvChiTiet.Rows.Add(
                        "Học phí tín chỉ",
                        string.Format("{0} tín chỉ x {1:N0} đ", _duLieu.TongTinChi, _duLieu.DonGiaTinChi),
                        string.Format("{0:N0} đ", _duLieu.TongHocPhi));

                    // Các dòng phụ phí
                    foreach (ChiTietPhuPhiItem phi in _duLieu.DanhSachPhuPhi)
                    {
                        string nhomPhi = phi.BatBuoc ? "Phụ phí (Bắt buộc)" : "Phụ phí (Tùy chọn)";
                        string dienGiai = string.Format("{0} (SL: {1} x {2:N0} đ)", phi.TenPhuPhi, phi.SoLuong, phi.DonGia);
                        dgvChiTiet.Rows.Add(
                            nhomPhi,
                            dienGiai,
                            string.Format("{0:N0} đ", phi.ThanhTien));
                    }
                }

                Text = string.Format("Học phí - {0} ({1})", _duLieu.SinhVien.MaSV, _duLieu.TenHocKyHienThi);
                dgvChiTiet.ClearSelection();
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Lỗi khi tải thông tin học phí từ cơ sở dữ liệu.\n\nChi tiết: " + ex.Message,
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

        private void btnXemChiTiet_Click(object sender, EventArgs e)
        {
            if (_duLieu == null || string.IsNullOrEmpty(_duLieu.SinhVien.MaSV))
            {
                MessageBox.Show(
                    "Chưa có dữ liệu học phí để xem chi tiết.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return;
            }

            if (!_duLieu.CoHoaDon)
            {
                string thongBao = _duLieu.ChuaHocDen
                    ? "Học kỳ này sinh viên chưa học đến, chưa có thông tin các khoản thanh toán."
                    : "Học kỳ này chưa có hóa đơn, chưa có thông tin các khoản thanh toán.";
                MessageBox.Show(thongBao, "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            using (Form3 f = new Form3(_duLieu.SinhVien.MaSV, _duLieu.SoHocKy, _tenHocKy))
            {
                f.ShowDialog(this);
            }
        }

        private bool KiemTraCoHoaDonDeXuat()
        {
            if (_duLieu == null || string.IsNullOrEmpty(_duLieu.SinhVien.MaSV))
            {
                MessageBox.Show(
                    "Chưa có dữ liệu học phí để xử lý hóa đơn.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                return false;
            }

            if (!_duLieu.CoHoaDon)
            {
                string thongBao = _duLieu.ChuaHocDen
                    ? "Học kỳ này sinh viên chưa học đến, chưa có hóa đơn."
                    : "Học kỳ này chưa có hóa đơn để xem trước.";
                MessageBox.Show(thongBao, "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return false;
            }

            return true;
        }

        private void btnXemTruoc_Click(object sender, EventArgs e)
        {
            if (!KiemTraCoHoaDonDeXuat())
            {
                return;
            }

            using (FormHoaDon f = new FormHoaDon(_duLieu.SinhVien.MaSV, _duLieu.SoHocKy, _tenHocKy))
            {
                f.ShowDialog(this);
            }
        }
    }
}
