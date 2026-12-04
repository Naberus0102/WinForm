using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using QuanLyHocPhiSV.DataAccess;
using QuanLyHocPhiSV.Reports;

namespace QuanLyHocPhiSV
{
    public partial class FormHoaDon : Form
    {
        private readonly string _maSV;
        private readonly int _soHocKy;
        private readonly string _tenHocKy;
        private ThongTinHocPhiHocKy _duLieu;

        public FormHoaDon()
            : this("", 1, "Học kỳ 1")
        {
        }

        public FormHoaDon(string maSV, int soHocKy, string tenHocKy)
        {
            InitializeComponent();
            _maSV = (maSV ?? "").Trim();
            _soHocKy = soHocKy > 0 ? soHocKy : 1;
            _tenHocKy = string.IsNullOrWhiteSpace(tenHocKy) ? "Học kỳ " + _soHocKy : tenHocKy.Trim();

            CauHinhBangChiTiet();
            NapLogoTruong();
        }

        private void NapLogoTruong()
        {
            Bitmap logo = LogoTruongHelper.TaoBitmapLogoThuNho(180);
            if (logo != null)
            {
                picLogoTruong.Image = logo;
                FormClosed += (s, e) =>
                {
                    if (picLogoTruong.Image != null)
                    {
                        Image img = picLogoTruong.Image;
                        picLogoTruong.Image = null;
                        img.Dispose();
                    }
                };
            }
        }

        private void CauHinhBangChiTiet()
        {
            dgvChiTiet.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgvChiTiet.MultiSelect = false;
            dgvChiTiet.AllowUserToDeleteRows = false;
            dgvChiTiet.AllowUserToResizeRows = false;
            dgvChiTiet.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells;
            dgvChiTiet.EnableHeadersVisualStyles = false;
            dgvChiTiet.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(232, 240, 250);
            dgvChiTiet.ColumnHeadersDefaultCellStyle.ForeColor = Color.FromArgb(20, 35, 65);
            dgvChiTiet.ColumnHeadersDefaultCellStyle.Font = new Font("Microsoft Sans Serif", 8.5F, FontStyle.Bold);
            dgvChiTiet.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;

            colSTT.FillWeight = 8F;
            colSTT.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;

            colNoiDung.FillWeight = 44F;
            colNoiDung.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;

            colSoLuong.FillWeight = 12F;
            colSoLuong.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;

            colDonGia.FillWeight = 17F;
            colDonGia.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;

            colThanhTien.FillWeight = 19F;
            colThanhTien.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            colThanhTien.DefaultCellStyle.Font = new Font("Microsoft Sans Serif", 8.5F, FontStyle.Bold);
        }

        private void FormHoaDon_Load(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(_maSV))
            {
                MessageBox.Show(
                    "Không có mã sinh viên để hiển thị hóa đơn.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                Close();
                return;
            }

            TaiDuLieuHoaDon();
            CanGiuaKhungHoaDon();
        }

        private void pnlScroll_Resize(object sender, EventArgs e)
        {
            CanGiuaKhungHoaDon();
        }

        private void CanGiuaKhungHoaDon()
        {
            int x = Math.Max(16, (pnlScroll.ClientSize.Width - pnlVien.Width) / 2);
            pnlVien.Location = new Point(x, 14);
        }

        private void TaiDuLieuHoaDon()
        {
            try
            {
                // Luôn truy vấn trực tiếp từ SQL Server theo mã định danh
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

                if (!_duLieu.CoHoaDon)
                {
                    string thongBao = _duLieu.ChuaHocDen
                        ? "Học kỳ này sinh viên chưa học đến, chưa có hóa đơn để xem trước."
                        : "Học kỳ này chưa có hóa đơn để xem trước.";
                    MessageBox.Show(thongBao, "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    Close();
                    return;
                }

                Text = string.Format(
                    "Xem trước hóa đơn - {0} ({1} - {2})",
                    _duLieu.MaHoaDon,
                    _duLieu.SinhVien.MaSV,
                    _duLieu.SinhVien.HoTen);

                // 1. Phần thông tin hóa đơn & ngày lập
                lblMaHoaDonValue.Text = string.IsNullOrWhiteSpace(_duLieu.MaHoaDon) ? "---" : _duLieu.MaHoaDon;
                lblNgayLapValue.Text = _duLieu.NgayLapHoaDon.HasValue
                    ? _duLieu.NgayLapHoaDon.Value.ToString("dd/MM/yyyy")
                    : DateTime.Today.ToString("dd/MM/yyyy");
                lblNgayThangNam.Text = HoaDonPrinter.DinhDangNgayThangNam(HoaDonPrinter.LayNgayHienThiHoaDon(_duLieu));

                // 2. Thông tin sinh viên & học kỳ
                lblMaSVValue.Text = _duLieu.SinhVien.MaSV;
                lblHoTenValue.Text = _duLieu.SinhVien.HoTen;
                lblGioiTinhValue.Text = string.IsNullOrWhiteSpace(_duLieu.SinhVien.GioiTinh) ? "---" : _duLieu.SinhVien.GioiTinh;
                lblNgaySinhValue.Text = string.IsNullOrWhiteSpace(_duLieu.SinhVien.NgaySinh) ? "---" : _duLieu.SinhVien.NgaySinh;
                lblLopValue.Text = string.IsNullOrWhiteSpace(_duLieu.SinhVien.Lop) ? "---" : _duLieu.SinhVien.Lop;

                lblHocKyValue.Text = string.IsNullOrWhiteSpace(_duLieu.TenHocKy)
                    ? ("Học kỳ " + _duLieu.SoHocKy)
                    : _duLieu.TenHocKy;
                lblNamHocValue.Text = string.IsNullOrWhiteSpace(_duLieu.NamHoc) ? "---" : _duLieu.NamHoc;
                lblKhoaValue.Text = string.IsNullOrWhiteSpace(_duLieu.SinhVien.Khoa) ? "---" : _duLieu.SinhVien.Khoa;
                lblNganhValue.Text = string.IsNullOrWhiteSpace(_duLieu.SinhVien.Nganh) ? "---" : _duLieu.SinhVien.Nganh;
                lblChuyenNganhValue.Text = string.IsNullOrWhiteSpace(_duLieu.SinhVien.ChuyenNganh) ? "---" : _duLieu.SinhVien.ChuyenNganh;

                // 3. Bảng chi tiết khoản thu (1 dòng học phí tín chỉ + các dòng phụ phí)
                dgvChiTiet.Rows.Clear();
                List<DongChiTietHoaDon> dongChiTiet = HoaDonPrinter.TaoDanhSachDongHoaDon(_duLieu);
                foreach (DongChiTietHoaDon item in dongChiTiet)
                {
                    dgvChiTiet.Rows.Add(
                        item.STT,
                        item.NoiDung,
                        item.SoLuongHienThi,
                        string.Format("{0:N0} đ", item.DonGia),
                        string.Format("{0:N0} đ", item.ThanhTien));
                }
                dgvChiTiet.ClearSelection();

                // 4. Tổng cộng & số tiền bằng chữ
                string tongTienStr = string.Format("{0:N0} đ", _duLieu.TongPhaiThu);
                lblCongTienValue.Text = tongTienStr;
                lblTongThanhToanValue.Text = tongTienStr;
                lblBangChuValue.Text = TienBangChuHelper.ChuyenSangChu(_duLieu.TongPhaiThu);

                // 5. Chữ ký & khung xác nhận trạng thái thanh toán
                lblTenNguoiNop.Text = _duLieu.SinhVien.HoTen;

                bool daThanhToan = HoaDonPrinter.DaThanhToan(_duLieu);
                if (daThanhToan)
                {
                    pnlXacNhanTT.BackColor = Color.FromArgb(240, 252, 245);
                    lblTrangThaiTT.Text = "ĐÃ THANH TOÁN";
                    lblTrangThaiTT.ForeColor = Color.FromArgb(20, 125, 65);

                    decimal soTienTT = _duLieu.SoTienDaThanhToan > 0m ? _duLieu.SoTienDaThanhToan : _duLieu.TongPhaiThu;
                    lblMaGDValue.Text = string.IsNullOrWhiteSpace(_duLieu.MaThanhToan) ? "---" : _duLieu.MaThanhToan;
                    lblNgayTTValue.Text = string.IsNullOrWhiteSpace(_duLieu.NgayDong) ? "---" : _duLieu.NgayDong;
                    lblSoTienTTValue.Text = string.Format("{0:N0} đ", soTienTT);
                    lblPhuongThucTTValue.Text = string.IsNullOrWhiteSpace(_duLieu.PhuongThucThanhToan) ? "---" : _duLieu.PhuongThucThanhToan;
                }
                else
                {
                    pnlXacNhanTT.BackColor = Color.FromArgb(255, 246, 242);
                    lblTrangThaiTT.Text = "CHƯA THANH TOÁN";
                    lblTrangThaiTT.ForeColor = Color.FromArgb(190, 65, 35);

                    lblMaGDValue.Text = "---";
                    lblNgayTTValue.Text = "Chưa thanh toán";
                    lblSoTienTTValue.Text = "0 đ";
                    lblPhuongThucTTValue.Text = "Chưa thanh toán";
                }

                lblNgayInFooter.Text = string.Format("Ngày xuất: {0:dd/MM/yyyy HH:mm}", DateTime.Now);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Lỗi khi tải dữ liệu hóa đơn từ cơ sở dữ liệu.\n\nChi tiết: " + ex.Message,
                    "Lỗi cơ sở dữ liệu",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                Close();
            }
        }

        private void btnXuatPDF_Click(object sender, EventArgs e)
        {
            HoaDonPrinter.XuatFilePDF(_duLieu, this);
        }

        private void btnXuatExcel_Click(object sender, EventArgs e)
        {
            HoaDonOfficeExporter.XuatFileExcel(_duLieu, this);
        }

        private void btnXuatWord_Click(object sender, EventArgs e)
        {
            HoaDonOfficeExporter.XuatFileWord(_duLieu, this);
        }

        private void btnDong_Click(object sender, EventArgs e)
        {
            Close();
        }
    }
}
