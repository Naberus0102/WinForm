using System;
using System.Collections.Generic;
using System.Data;
using System.Drawing;
using System.Windows.Forms;
using System.Windows.Forms.DataVisualization.Charting;
using QLHocPhiSV;
using QuanLyHocPhiSV.DataAccess;
using QuanLyHocPhiSV.Reports;

namespace QuanLyHocPhiSV
{
    public partial class Form1 : Form
    {
        private QuanLyHocPhi _ql = new QuanLyHocPhi();
        private string _lastQueriedMaSV = "";
        private bool _choPhepThoat = true;
        private bool _dangCapNhatBoLocTK = false;

        public Form1()
        {
            InitializeComponent();
            cbbHocKy.SelectedIndex = 0;
            CauHinhBangTabBieuPhi();
            tabQuanLy.SelectedIndexChanged += tabQuanLy_SelectedIndexChanged;
        }

        private void CauHinhBangTabBieuPhi()
        {
            clnDGDonGia.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            clnDGNgayApDung.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;

            clnSoTienMacDinh.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            clnLoaiKhoanPhi.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
        }

        private void Form1_Load(object sender, EventArgs e)
        {
            string errorMessage;
            if (!DatabaseHelper.TestConnection(out errorMessage))
            {
                MessageBox.Show(
                    "Không thể kết nối đến cơ sở dữ liệu QuanLyHocPhiSinhVien.\n\nChi tiết: " + errorMessage,
                    "Lỗi kết nối SQL Server",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return;
            }

            TaiDanhMucComboBox();
            XoaThongTinSinhVien();
            _choPhepThoat = true;

            KhoiTaoTabBieuPhi();
            KhoiTaoTabThongKe();
        }

        private void tabQuanLy_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (tabQuanLy.SelectedTab == tabThongKe && !_dangCapNhatBoLocTK)
            {
                ThucHienThongKe(false);
            }
        }

        #region Tab 1 - Thông tin sinh viên & Tra cứu học phí

        private void TaiDanhMucComboBox()
        {
            try
            {
                NapItemsComboBox(cbbHeDaoTao, "SELECT TenHeDaoTao FROM dbo.HeDaoTao ORDER BY TenHeDaoTao");
                NapItemsComboBox(cbbKhoa, "SELECT TenKhoa FROM dbo.Khoa ORDER BY TenKhoa");
                NapItemsComboBox(cbbNganh, "SELECT TenNganh FROM dbo.Nganh ORDER BY TenNganh");
                NapItemsComboBox(cbbChuyenNganh, "SELECT TenChuyenNganh FROM dbo.ChuyenNganh ORDER BY TenChuyenNganh");
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Lỗi khi tải dữ liệu danh mục từ cơ sở dữ liệu.\n\nChi tiết: " + ex.Message,
                    "Lỗi truy vấn",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        private void NapItemsComboBox(ComboBox cbb, string sql)
        {
            DataTable dt = DatabaseHelper.ExecuteQuery(sql);
            cbb.Items.Clear();
            foreach (DataRow row in dt.Rows)
            {
                cbb.Items.Add(row[0].ToString());
            }
        }

        private void XoaThongTinSinhVien()
        {
            _ql = new QuanLyHocPhi();
            txtTen.Clear();
            txtGioiTinh.Clear();
            txtNgaySinh.Clear();
            txtLop.Clear();
            txtNamNhapHoc.Clear();
            txtEmail.Clear();

            cbbHeDaoTao.SelectedIndex = -1;
            cbbHeDaoTao.Text = "-- Hệ đào tạo --";
            cbbKhoa.SelectedIndex = -1;
            cbbKhoa.Text = "-- Khoa --";
            cbbNganh.SelectedIndex = -1;
            cbbNganh.Text = "-- Ngành --";
            cbbChuyenNganh.SelectedIndex = -1;
            cbbChuyenNganh.Text = "-- Chuyên ngành --";

            cbbTrangThaiThanhToan.SelectedIndex = -1;
            cbbTrangThaiThanhToan.Text = "";
        }

        private bool HienThiThongTin(bool showNotFoundMessage)
        {
            string maSV = txtMaSV.Text.Trim();
            if (string.IsNullOrEmpty(maSV))
            {
                _lastQueriedMaSV = "";
                XoaThongTinSinhVien();
                return false;
            }

            if (string.Equals(maSV, _lastQueriedMaSV, StringComparison.OrdinalIgnoreCase)
                && !string.IsNullOrEmpty(_ql.MaSV))
            {
                return true;
            }

            try
            {
                QuanLyHocPhi sv = HocPhiRepository.LayThongTinSinhVien(maSV);
                _lastQueriedMaSV = maSV;

                if (sv == null)
                {
                    XoaThongTinSinhVien();
                    if (showNotFoundMessage)
                    {
                        MessageBox.Show(
                            "Không tìm thấy sinh viên có mã: " + maSV,
                            "Thông báo",
                            MessageBoxButtons.OK,
                            MessageBoxIcon.Information);
                    }
                    return false;
                }

                sv.SoHocKy = cbbHocKy.SelectedIndex >= 0 ? cbbHocKy.SelectedIndex + 1 : 1;
                sv.HocKy = cbbHocKy.Text.Trim();
                _ql = sv;

                txtTen.Text = _ql.HoTen;
                txtGioiTinh.Text = _ql.GioiTinh;
                txtNgaySinh.Text = _ql.NgaySinh;
                txtLop.Text = _ql.Lop;
                txtNamNhapHoc.Text = _ql.NamNhapHoc.ToString();
                txtEmail.Text = _ql.Email;

                GanGiaTriComboBox(cbbHeDaoTao, _ql.HeDaoTao);
                GanGiaTriComboBox(cbbKhoa, _ql.Khoa);
                GanGiaTriComboBox(cbbNganh, _ql.Nganh);
                GanGiaTriComboBox(cbbChuyenNganh, _ql.ChuyenNganh);

                CapNhatTrangThaiThanhToan();
                return true;
            }
            catch (Exception ex)
            {
                _lastQueriedMaSV = "";
                XoaThongTinSinhVien();
                MessageBox.Show(
                    "Lỗi khi truy vấn thông tin sinh viên.\n\nChi tiết: " + ex.Message,
                    "Lỗi cơ sở dữ liệu",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                return false;
            }
        }

        private void GanGiaTriComboBox(ComboBox cbb, string value)
        {
            if (string.IsNullOrEmpty(value))
            {
                cbb.SelectedIndex = -1;
                cbb.Text = "";
                return;
            }

            int idx = cbb.FindStringExact(value);
            if (idx >= 0)
            {
                cbb.SelectedIndex = idx;
            }
            else
            {
                cbb.SelectedIndex = -1;
                cbb.Text = value;
            }
        }

        private void CapNhatTrangThaiThanhToan()
        {
            if (string.IsNullOrEmpty(_ql.MaSV) || _ql.NamNhapHoc <= 0 || cbbHocKy.SelectedIndex < 0)
            {
                cbbTrangThaiThanhToan.SelectedIndex = -1;
                cbbTrangThaiThanhToan.Text = "";
                return;
            }

            int soHocKy = cbbHocKy.SelectedIndex + 1;
            string tenHocKy = cbbHocKy.Text.Trim();
            _ql.SoHocKy = soHocKy;
            _ql.HocKy = tenHocKy;

            try
            {
                TrangThaiHocKyInfo info = HocPhiRepository.LayTrangThaiHocKy(_ql.MaSV, _ql.NamNhapHoc, soHocKy, tenHocKy);
                _ql.MaHocKy = info.MaHocKy;
                _ql.MaHoaDon = info.MaHoaDon;
                _ql.TrangThai = info.TrangThai;
                _ql.NgayDong = info.NgayDong;
                _ql.TongThanhToan = info.TongPhaiThu;

                GanGiaTriComboBox(cbbTrangThaiThanhToan, _ql.TrangThai);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Lỗi khi kiểm tra trạng thái thanh toán.\n\nChi tiết: " + ex.Message,
                    "Lỗi cơ sở dữ liệu",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        private void txtMaSV_TextChanged(object sender, EventArgs e)
        {
            _lastQueriedMaSV = "";
            _choPhepThoat = false;

            if (!string.IsNullOrEmpty(_ql.MaSV))
            {
                XoaThongTinSinhVien();
            }
        }

        private void txtMaSV_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                string maSV = txtMaSV.Text.Trim();
                if (string.IsNullOrEmpty(maSV))
                {
                    txtMaSV.Clear();
                    _lastQueriedMaSV = "";
                    XoaThongTinSinhVien();
                    _choPhepThoat = true;
                    return;
                }

                bool timThay = HienThiThongTin(true);
                _choPhepThoat = timThay;
                if (timThay)
                {
                    cbbHocKy.Focus();
                }
                else
                {
                    txtMaSV.Focus();
                    txtMaSV.SelectAll();
                }
            }
        }

        private void cbbHocKy_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (!string.IsNullOrEmpty(_ql.MaSV))
            {
                CapNhatTrangThaiThanhToan();
            }
        }

        private void btnThoat_Click(object sender, EventArgs e)
        {
            if (!_choPhepThoat)
            {
                MessageBox.Show(
                    "Vui lòng nhập mã sinh viên hợp lệ rồi nhấn Enter, hoặc xóa trống ô Mã SV rồi nhấn Enter trước khi thoát.",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                txtMaSV.Focus();
                txtMaSV.SelectAll();
                return;
            }

            DialogResult kq = MessageBox.Show("Bạn có muốn thoát chương trình không?", "Thông báo", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (kq == DialogResult.Yes)
                Close();
        }

        private void btnXemDS_Click(object sender, EventArgs e)
        {
            string maSV = txtMaSV.Text.Trim();
            if (string.IsNullOrEmpty(maSV))
            {
                MessageBox.Show(
                    "Vui lòng nhập mã sinh viên!",
                    "Thông báo",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                txtMaSV.Focus();
                return;
            }

            if (!string.Equals(maSV, _ql.MaSV, StringComparison.OrdinalIgnoreCase))
            {
                bool timThay = HienThiThongTin(true);
                _choPhepThoat = timThay;
                if (!timThay)
                {
                    txtMaSV.Focus();
                    txtMaSV.SelectAll();
                    return;
                }
            }

            int soHocKy = cbbHocKy.SelectedIndex >= 0 ? cbbHocKy.SelectedIndex + 1 : 1;
            using (Form2 f = new Form2(_ql.MaSV, soHocKy, cbbHocKy.Text.Trim()))
            {
                f.ShowDialog(this);
            }

            CapNhatTrangThaiThanhToan();
        }

        #endregion

        #region Tab 2 - Quản lý học phí (Chỉ xem biểu phí từ SQL Server)

        private void KhoiTaoTabBieuPhi()
        {
            try
            {
                List<DanhMucItem> dsHDT = ThongKeRepository.LayDanhMucHeDaoTao();
                cbbHDT.Items.Clear();
                foreach (DanhMucItem item in dsHDT)
                {
                    cbbHDT.Items.Add(item);
                }

                if (cbbHDT.Items.Count > 0)
                {
                    cbbHDT.SelectedIndex = 0;
                }
                else
                {
                    TaiBangDonGiaTinChi("");
                }

                TaiBangKhoanPhi();
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Lỗi khi tải thông tin biểu phí từ cơ sở dữ liệu.\n\nChi tiết: " + ex.Message,
                    "Lỗi cơ sở dữ liệu",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        private void cbbHDT_SelectedIndexChanged(object sender, EventArgs e)
        {
            DanhMucItem selected = cbbHDT.SelectedItem as DanhMucItem;
            string maHDT = selected != null ? selected.Ma : "";
            TaiBangDonGiaTinChi(maHDT);
        }

        private void TaiBangDonGiaTinChi(string maHeDaoTao)
        {
            DataTable dt = ThongKeRepository.LayDanhSachDonGiaTinChi(maHeDaoTao);
            dgvDonGiaTC.Rows.Clear();

            if (dt.Rows.Count == 0)
            {
                txtDonGiaTC.Text = "Chưa cấu hình";
                return;
            }

            decimal donGiaMoiNhat = Convert.ToDecimal(dt.Rows[0]["DonGia"]);
            txtDonGiaTC.Text = string.Format("{0:N0} đ", donGiaMoiNhat);

            foreach (DataRow row in dt.Rows)
            {
                decimal dg = Convert.ToDecimal(row["DonGia"]);
                string ngayApDung = Convert.ToDateTime(row["NgayApDung"]).ToString("dd/MM/yyyy");
                dgvDonGiaTC.Rows.Add(
                    row["TenHeDaoTao"].ToString(),
                    row["MaHocKy"].ToString(),
                    string.Format("{0:N0} đ", dg),
                    ngayApDung);
            }

            dgvDonGiaTC.ClearSelection();
        }

        private void TaiBangKhoanPhi()
        {
            DataTable dt = ThongKeRepository.LayDanhSachKhoanPhi();
            dgvKhoanPhi.Rows.Clear();

            foreach (DataRow row in dt.Rows)
            {
                decimal soTien = Convert.ToDecimal(row["SoTienMacDinh"]);
                bool batBuoc = Convert.ToBoolean(row["BatBuoc"]);
                dgvKhoanPhi.Rows.Add(
                    row["MaKhoanPhi"].ToString(),
                    row["TenKhoanPhi"].ToString(),
                    string.Format("{0:N0} đ", soTien),
                    batBuoc ? "Bắt buộc" : "Tùy chọn",
                    row["MoTa"].ToString());
            }

            dgvKhoanPhi.ClearSelection();
        }

        #endregion

        #region Tab 3 - Báo cáo thống kê

        private void KhoiTaoTabThongKe()
        {
            try
            {
                _dangCapNhatBoLocTK = true;

                NapDanhMucVaoCombo(cbbTKKhoa, "-- Tất cả khoa --", ThongKeRepository.LayDanhMucKhoa());
                NapDanhMucVaoCombo(cbbTKNganh, "-- Tất cả ngành --", ThongKeRepository.LayDanhMucNganh(""));
                NapDanhMucVaoCombo(cbbTKChuyenNganh, "-- Tất cả chuyên ngành --", ThongKeRepository.LayDanhMucChuyenNganh("", ""));

                cbbTKNamHoc.Items.Clear();
                cbbTKNamHoc.Items.Add("-- Tất cả năm học --");
                foreach (string nam in ThongKeRepository.LayDanhSachNamHoc())
                {
                    cbbTKNamHoc.Items.Add(nam);
                }
                cbbTKNamHoc.SelectedIndex = 0;

                NapDanhMucVaoCombo(cbbTKHocKy, "-- Tất cả học kỳ --", ThongKeRepository.LayDanhMucHocKy(""));

                cbbTKTrangThai.Items.Clear();
                cbbTKTrangThai.Items.AddRange(new object[] { "Tất cả", "Đã thanh toán", "Chưa thanh toán" });
                cbbTKTrangThai.SelectedIndex = 0;

                cbbTKPhuongThuc.Items.Clear();
                cbbTKPhuongThuc.Items.Add("Tất cả");
                foreach (string pt in ThongKeRepository.LayDanhSachPhuongThuc())
                {
                    cbbTKPhuongThuc.Items.Add(pt);
                }
                cbbTKPhuongThuc.SelectedIndex = 0;

                chkLocTheoNgay.Checked = false;
                dtpTuNgay.Enabled = false;
                dtpDenNgay.Enabled = false;

                DateTime mocDauNamHoc = new DateTime(DateTime.Today.Year, 9, 1);
                if (DateTime.Today < mocDauNamHoc)
                {
                    mocDauNamHoc = new DateTime(DateTime.Today.Year, 1, 1);
                }
                dtpTuNgay.Value = mocDauNamHoc;
                dtpDenNgay.Value = DateTime.Today;

                cbbCheDoXem.SelectedIndex = 0;
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Lỗi khi khởi tạo bộ lọc thống kê.\n\nChi tiết: " + ex.Message,
                    "Lỗi cơ sở dữ liệu",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
            finally
            {
                _dangCapNhatBoLocTK = false;
            }

            ThucHienThongKe(false);
        }

        private void NapDanhMucVaoCombo(ComboBox cbb, string tenTatCa, List<DanhMucItem> items)
        {
            cbb.Items.Clear();
            cbb.Items.Add(new DanhMucItem { Ma = "", Ten = tenTatCa });
            foreach (DanhMucItem item in items)
            {
                cbb.Items.Add(item);
            }
            cbb.SelectedIndex = 0;
        }

        private string LayMaDanhMuc(ComboBox cbb)
        {
            DanhMucItem item = cbb.SelectedItem as DanhMucItem;
            return item != null ? item.Ma : "";
        }

        private void cbbTKKhoa_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_dangCapNhatBoLocTK) return;

            try
            {
                _dangCapNhatBoLocTK = true;
                string maKhoa = LayMaDanhMuc(cbbTKKhoa);
                NapDanhMucVaoCombo(cbbTKNganh, "-- Tất cả ngành --", ThongKeRepository.LayDanhMucNganh(maKhoa));
                NapDanhMucVaoCombo(cbbTKChuyenNganh, "-- Tất cả chuyên ngành --", ThongKeRepository.LayDanhMucChuyenNganh(maKhoa, ""));
            }
            finally
            {
                _dangCapNhatBoLocTK = false;
            }
        }

        private void cbbTKNganh_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_dangCapNhatBoLocTK) return;

            try
            {
                _dangCapNhatBoLocTK = true;
                string maKhoa = LayMaDanhMuc(cbbTKKhoa);
                string maNganh = LayMaDanhMuc(cbbTKNganh);
                NapDanhMucVaoCombo(cbbTKChuyenNganh, "-- Tất cả chuyên ngành --", ThongKeRepository.LayDanhMucChuyenNganh(maKhoa, maNganh));
            }
            finally
            {
                _dangCapNhatBoLocTK = false;
            }
        }

        private void cbbTKNamHoc_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_dangCapNhatBoLocTK) return;

            try
            {
                _dangCapNhatBoLocTK = true;
                string namHoc = cbbTKNamHoc.SelectedIndex > 0 ? cbbTKNamHoc.Text : "";
                NapDanhMucVaoCombo(cbbTKHocKy, "-- Tất cả học kỳ --", ThongKeRepository.LayDanhMucHocKy(namHoc));
            }
            finally
            {
                _dangCapNhatBoLocTK = false;
            }
        }

        private void chkLocTheoNgay_CheckedChanged(object sender, EventArgs e)
        {
            bool bat = chkLocTheoNgay.Checked;
            dtpTuNgay.Enabled = bat;
            dtpDenNgay.Enabled = bat;
        }

        private void btnLocThongKe_Click(object sender, EventArgs e)
        {
            ThucHienThongKe(true);
        }

        private void btnLamMoiTK_Click(object sender, EventArgs e)
        {
            KhoiTaoTabThongKe();
        }

        private void cbbCheDoXem_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (_dangCapNhatBoLocTK) return;
            ThucHienThongKe(false);
        }

        private void dgvThongKe_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || !dgvThongKe.Columns.Contains("colMaSV"))
            {
                return;
            }

            object cellVal = dgvThongKe.Rows[e.RowIndex].Cells["colMaSV"].Value;
            string maSV = cellVal != null ? cellVal.ToString().Trim() : "";
            if (string.IsNullOrEmpty(maSV))
            {
                return;
            }

            ChuyenSinhVienSangTab1(maSV);
        }

        private void ChuyenSinhVienSangTab1(string maSV)
        {
            tabQuanLy.SelectedTab = tabQLSinhVien;
            txtMaSV.Text = maSV;

            bool timThay = HienThiThongTin(true);
            _choPhepThoat = timThay;
            if (timThay)
            {
                cbbHocKy.Focus();
            }
            else
            {
                txtMaSV.Focus();
                txtMaSV.SelectAll();
            }
        }

        private bool KiemTraBoLocNgayHopLe()
        {
            if (chkLocTheoNgay.Checked && dtpTuNgay.Value.Date > dtpDenNgay.Value.Date)
            {
                MessageBox.Show(
                    "Ngày bắt đầu không được lớn hơn ngày kết thúc!",
                    "Bộ lọc không hợp lệ",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
                dtpTuNgay.Focus();
                return false;
            }

            return true;
        }

        private static string LamSachNhanCombo(string text, string macDinh)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return macDinh;
            }

            string clean = text.Trim().Trim('-').Trim();
            return string.IsNullOrEmpty(clean) ? macDinh : clean;
        }

        private MoTaBoLocBaoCao DocMoTaBoLocHienTai()
        {
            return new MoTaBoLocBaoCao
            {
                TenKhoa = LamSachNhanCombo(cbbTKKhoa.Text, "Tất cả khoa"),
                TenNganh = LamSachNhanCombo(cbbTKNganh.Text, "Tất cả ngành"),
                TenChuyenNganh = LamSachNhanCombo(cbbTKChuyenNganh.Text, "Tất cả chuyên ngành"),
                NamHoc = LamSachNhanCombo(cbbTKNamHoc.Text, "Tất cả năm học"),
                TenHocKy = LamSachNhanCombo(cbbTKHocKy.Text, "Tất cả học kỳ"),
                TrangThai = LamSachNhanCombo(cbbTKTrangThai.Text, "Tất cả"),
                PhuongThuc = LamSachNhanCombo(cbbTKPhuongThuc.Text, "Tất cả"),
                KhoangThoiGian = chkLocTheoNgay.Checked
                    ? string.Format("Từ {0:dd/MM/yyyy} đến {1:dd/MM/yyyy}", dtpTuNgay.Value.Date, dtpDenNgay.Value.Date)
                    : "Tất cả thời gian"
            };
        }

        private void btnXemTruocBC_Click(object sender, EventArgs e)
        {
            if (!KiemTraBoLocNgayHopLe())
            {
                return;
            }

            ThucHienThongKe(false);
            int cheDo = cbbCheDoXem.SelectedIndex >= 0 ? cbbCheDoXem.SelectedIndex : 0;

            using (FormBaoCaoThongKe f = new FormBaoCaoThongKe(DocBoLocHienTai(), DocMoTaBoLocHienTai(), cheDo))
            {
                f.ShowDialog(this);
            }
        }

        private BoLocThongKe DocBoLocHienTai()
        {
            return new BoLocThongKe
            {
                MaKhoa = LayMaDanhMuc(cbbTKKhoa),
                MaNganh = LayMaDanhMuc(cbbTKNganh),
                MaChuyenNganh = LayMaDanhMuc(cbbTKChuyenNganh),
                NamHoc = cbbTKNamHoc.SelectedIndex > 0 ? cbbTKNamHoc.Text : "",
                MaHocKy = LayMaDanhMuc(cbbTKHocKy),
                TrangThaiThanhToan = cbbTKTrangThai.SelectedIndex > 0 ? cbbTKTrangThai.Text : "",
                PhuongThucThanhToan = cbbTKPhuongThuc.SelectedIndex > 0 ? cbbTKPhuongThuc.Text : "",
                LocTheoNgay = chkLocTheoNgay.Checked,
                TuNgay = dtpTuNgay.Value.Date,
                DenNgay = dtpDenNgay.Value.Date
            };
        }

        private void ThucHienThongKe(bool kiemTraHopLeNgay)
        {
            if (chkLocTheoNgay.Checked && dtpTuNgay.Value.Date > dtpDenNgay.Value.Date)
            {
                if (kiemTraHopLeNgay)
                {
                    MessageBox.Show(
                        "Ngày bắt đầu không được lớn hơn ngày kết thúc!",
                        "Bộ lọc không hợp lệ",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    dtpTuNgay.Focus();
                }
                return;
            }

            try
            {
                BoLocThongKe loc = DocBoLocHienTai();
                ChiSoTongQuanThongKe kpi = ThongKeRepository.LayChiSoTongQuan(loc);

                lblValTongSV.Text = string.Format("{0:N0} SV", kpi.TongSinhVien);
                lblValSVDaTT.Text = string.Format("{0:N0} SV ({1:0.0}%)", kpi.SoSVDaThanhToan, kpi.TyLeDaThanhToan);
                lblValSVChuaTT.Text = string.Format("{0:N0} SV ({1:0.0}%)", kpi.SoSVChuaThanhToan, kpi.TyLeChuaThanhToan);
                lblValHoaDon.Text = string.Format("{0:N0} / {1:N0} HĐ", kpi.SoHoaDonDaThanhToan, kpi.SoHoaDonChuaThanhToan);
                lblValGiaoDich.Text = string.Format("{0:N0} GD", kpi.SoGiaoDich);
                lblValTongThu.Text = string.Format("{0:N0} đ", kpi.TongTienDaThu);

                int cheDo = cbbCheDoXem.SelectedIndex >= 0 ? cbbCheDoXem.SelectedIndex : 0;
                lblGoiYClickDup.Visible = (cheDo == 2 || cheDo == 4);
                switch (cheDo)
                {
                    case 0:
                        HienThiThongKeChuyenNganh(loc);
                        break;
                    case 1:
                        HienThiThongKeKhoa(loc);
                        break;
                    case 2:
                        HienThiDanhSachTrangThaiSV(loc, kpi);
                        break;
                    case 3:
                        HienThiGiaoDichTheoNgay(loc);
                        break;
                    case 4:
                        HienThiChiTietGiaoDichVaPhuongThuc(loc);
                        break;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Lỗi khi truy vấn dữ liệu thống kê.\n\nChi tiết: " + ex.Message,
                    "Lỗi cơ sở dữ liệu",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        private void DatLaiBangThongKe(params DataGridViewColumn[] columns)
        {
            dgvThongKe.DataSource = null;
            dgvThongKe.Rows.Clear();
            dgvThongKe.Columns.Clear();
            dgvThongKe.Columns.AddRange(columns);
        }

        private DataGridViewTextBoxColumn TaoCot(string name, string header, float fillWeight, DataGridViewContentAlignment align)
        {
            DataGridViewTextBoxColumn col = new DataGridViewTextBoxColumn
            {
                Name = name,
                HeaderText = header,
                FillWeight = fillWeight,
                ReadOnly = true
            };
            col.DefaultCellStyle.Alignment = align;
            return col;
        }

        private void DatLaiBieuDo(string tieuDe)
        {
            chartThongKe.Series.Clear();
            chartThongKe.Titles.Clear();

            Title title = new Title(tieuDe, Docking.Top, new Font("Microsoft Sans Serif", 9.5F, FontStyle.Bold), Color.MidnightBlue);
            chartThongKe.Titles.Add(title);

            ChartArea area = chartThongKe.ChartAreas[0];
            area.AxisX.Interval = 1;
            area.AxisX.MajorGrid.LineColor = Color.Gainsboro;
            area.AxisY.MajorGrid.LineColor = Color.Gainsboro;
            area.AxisX.LabelStyle.Font = new Font("Microsoft Sans Serif", 8F);
            area.AxisY.LabelStyle.Font = new Font("Microsoft Sans Serif", 8F);
            area.AxisY.LabelStyle.Format = "N0";
        }

        private void HienThiThongKeChuyenNganh(BoLocThongKe loc)
        {
            DatLaiBangThongKe(
                TaoCot("colKhoa", "Khoa", 18F, DataGridViewContentAlignment.MiddleLeft),
                TaoCot("colChuyenNganh", "Chuyên ngành", 24F, DataGridViewContentAlignment.MiddleLeft),
                TaoCot("colHeDT", "Hệ ĐT", 11F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colTongSV", "Tổng SV", 10F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colDaTT", "Đã TT", 9F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colChuaTT", "Chưa TT", 10F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colTyLe", "Tỷ lệ", 10F, DataGridViewContentAlignment.MiddleRight),
                TaoCot("colTongThu", "Tổng tiền đã thu", 18F, DataGridViewContentAlignment.MiddleRight));

            DataTable dt = ThongKeRepository.LayThongKeTheoChuyenNganh(loc);
            foreach (DataRow r in dt.Rows)
            {
                dgvThongKe.Rows.Add(
                    r["TenKhoa"].ToString(),
                    r["TenChuyenNganh"].ToString(),
                    r["TenHeDaoTao"].ToString(),
                    Convert.ToInt32(r["TongSV"]),
                    Convert.ToInt32(r["SVDaTT"]),
                    Convert.ToInt32(r["SVChuaTT"]),
                    string.Format("{0:0.0}%", r["TyLeHoanThanh"]),
                    string.Format("{0:N0} đ", Convert.ToDecimal(r["TongTienDaThu"])));
            }
            dgvThongKe.ClearSelection();

            DatLaiBieuDo("Sinh viên Đã TT & Chưa TT theo Chuyên ngành");
            Series sDaTT = new Series("Đã thanh toán")
            {
                ChartType = SeriesChartType.Column,
                Color = Color.SeaGreen,
                IsValueShownAsLabel = true
            };
            Series sChuaTT = new Series("Chưa thanh toán")
            {
                ChartType = SeriesChartType.Column,
                Color = Color.IndianRed,
                IsValueShownAsLabel = true
            };

            foreach (DataRow r in dt.Rows)
            {
                string nhan = r["TenChuyenNganh"].ToString();
                sDaTT.Points.AddXY(nhan, Convert.ToInt32(r["SVDaTT"]));
                sChuaTT.Points.AddXY(nhan, Convert.ToInt32(r["SVChuaTT"]));
            }

            chartThongKe.Series.Add(sDaTT);
            chartThongKe.Series.Add(sChuaTT);
        }

        private void HienThiThongKeKhoa(BoLocThongKe loc)
        {
            DatLaiBangThongKe(
                TaoCot("colMaKhoa", "Mã khoa", 12F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colTenKhoa", "Tên khoa/viện", 28F, DataGridViewContentAlignment.MiddleLeft),
                TaoCot("colTongSV", "Tổng SV", 12F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colDaTT", "SV Đã TT", 12F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colChuaTT", "SV Chưa TT", 12F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colTyLe", "Hoàn thành", 12F, DataGridViewContentAlignment.MiddleRight),
                TaoCot("colTongThu", "Tổng tiền đã thu", 22F, DataGridViewContentAlignment.MiddleRight));

            DataTable dt = ThongKeRepository.LayThongKeTheoKhoa(loc);
            foreach (DataRow r in dt.Rows)
            {
                dgvThongKe.Rows.Add(
                    r["MaKhoa"].ToString(),
                    r["TenKhoa"].ToString(),
                    Convert.ToInt32(r["TongSV"]),
                    Convert.ToInt32(r["SVDaTT"]),
                    Convert.ToInt32(r["SVChuaTT"]),
                    string.Format("{0:0.0}%", r["TyLeHoanThanh"]),
                    string.Format("{0:N0} đ", Convert.ToDecimal(r["TongTienDaThu"])));
            }
            dgvThongKe.ClearSelection();

            DatLaiBieuDo("Số lượng sinh viên theo Khoa");
            Series sTong = new Series("Tổng SV")
            {
                ChartType = SeriesChartType.Column,
                Color = Color.SteelBlue,
                IsValueShownAsLabel = true
            };
            Series sDaTT = new Series("Đã thanh toán")
            {
                ChartType = SeriesChartType.Column,
                Color = Color.SeaGreen,
                IsValueShownAsLabel = true
            };

            foreach (DataRow r in dt.Rows)
            {
                string nhan = r["TenKhoa"].ToString();
                sTong.Points.AddXY(nhan, Convert.ToInt32(r["TongSV"]));
                sDaTT.Points.AddXY(nhan, Convert.ToInt32(r["SVDaTT"]));
            }

            chartThongKe.Series.Add(sTong);
            chartThongKe.Series.Add(sDaTT);
        }

        private void HienThiDanhSachTrangThaiSV(BoLocThongKe loc, ChiSoTongQuanThongKe kpi)
        {
            DatLaiBangThongKe(
                TaoCot("colMaSV", "Mã SV", 12F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colHoTen", "Họ tên", 22F, DataGridViewContentAlignment.MiddleLeft),
                TaoCot("colChuyenNganh", "Chuyên ngành", 22F, DataGridViewContentAlignment.MiddleLeft),
                TaoCot("colHDDaTT", "HĐ Đã TT", 10F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colHDChuaTT", "HĐ Chưa TT", 11F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colDaDong", "Số tiền đã đóng", 16F, DataGridViewContentAlignment.MiddleRight),
                TaoCot("colTrangThai", "Trạng thái", 15F, DataGridViewContentAlignment.MiddleCenter));

            DataTable dt = ThongKeRepository.LayDanhSachTrangThaiSinhVien(loc);
            foreach (DataRow r in dt.Rows)
            {
                dgvThongKe.Rows.Add(
                    r["MaSV"].ToString(),
                    r["HoTen"].ToString(),
                    r["TenChuyenNganh"].ToString(),
                    Convert.ToInt32(r["SoHDDaTT"]),
                    Convert.ToInt32(r["SoHDChuaTT"]),
                    string.Format("{0:N0} đ", Convert.ToDecimal(r["TongDaDong"])),
                    r["TrangThai"].ToString());
            }
            dgvThongKe.ClearSelection();

            DatLaiBieuDo("Tỷ lệ sinh viên Đã thanh toán & Chưa thanh toán");
            Series sPie = new Series("Trạng thái")
            {
                ChartType = SeriesChartType.Pie,
                IsValueShownAsLabel = true
            };

            if (kpi.SoSVDaThanhToan > 0)
            {
                int idx = sPie.Points.AddXY("Đã thanh toán", kpi.SoSVDaThanhToan);
                sPie.Points[idx].Color = Color.SeaGreen;
                sPie.Points[idx].Label = string.Format("Đã TT: {0} ({1:0.0}%)", kpi.SoSVDaThanhToan, kpi.TyLeDaThanhToan);
                sPie.Points[idx].LegendText = "Đã thanh toán";
            }

            if (kpi.SoSVChuaThanhToan > 0)
            {
                int idx = sPie.Points.AddXY("Chưa thanh toán", kpi.SoSVChuaThanhToan);
                sPie.Points[idx].Color = Color.IndianRed;
                sPie.Points[idx].Label = string.Format("Chưa TT: {0} ({1:0.0}%)", kpi.SoSVChuaThanhToan, kpi.TyLeChuaThanhToan);
                sPie.Points[idx].LegendText = "Chưa thanh toán";
            }

            chartThongKe.Series.Add(sPie);
        }

        private void HienThiGiaoDichTheoNgay(BoLocThongKe loc)
        {
            DatLaiBangThongKe(
                TaoCot("colNgay", "Ngày thanh toán", 20F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colSoGD", "Số giao dịch", 16F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colCK", "Chuyển khoản", 16F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colTM", "Tiền mặt", 16F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colTongThu", "Tổng tiền thu trong ngày", 32F, DataGridViewContentAlignment.MiddleRight));

            DataTable dt = ThongKeRepository.LayThongKeGiaoDichTheoNgay(loc);
            DatLaiBieuDo("Doanh thu học phí theo ngày (triệu đồng)");

            Series sDoanhThu = new Series("Doanh thu (triệu đ)")
            {
                ChartType = SeriesChartType.Column,
                Color = Color.RoyalBlue,
                IsValueShownAsLabel = true,
                LabelFormat = "0.##"
            };
            chartThongKe.ChartAreas[0].AxisY.LabelStyle.Format = "0.##";

            foreach (DataRow r in dt.Rows)
            {
                DateTime ngay = Convert.ToDateTime(r["NgayTT"]);
                decimal tongThu = Convert.ToDecimal(r["TongTienThu"]);
                string chuoiNgay = ngay.ToString("dd/MM/yyyy");

                dgvThongKe.Rows.Add(
                    chuoiNgay,
                    Convert.ToInt32(r["SoGiaoDich"]),
                    Convert.ToInt32(r["SoChuyenKhoan"]),
                    Convert.ToInt32(r["SoTienMat"]),
                    string.Format("{0:N0} đ", tongThu));

                decimal trieuDong = Math.Round(tongThu / 1000000m, 2);
                sDoanhThu.Points.AddXY(ngay.ToString("dd/MM"), trieuDong);
            }
            dgvThongKe.ClearSelection();

            chartThongKe.Series.Add(sDoanhThu);
        }

        private void HienThiChiTietGiaoDichVaPhuongThuc(BoLocThongKe loc)
        {
            DatLaiBangThongKe(
                TaoCot("colMaGD", "Mã GD", 13F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colMaSV", "Mã SV", 11F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colHoTen", "Họ tên", 22F, DataGridViewContentAlignment.MiddleLeft),
                TaoCot("colNgay", "Ngày TT", 13F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colGio", "Giờ", 9F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colPT", "Phương thức", 15F, DataGridViewContentAlignment.MiddleCenter),
                TaoCot("colSoTien", "Số tiền đã TT", 17F, DataGridViewContentAlignment.MiddleRight));

            DataTable dtChiTiet = ThongKeRepository.LayChiTietGiaoDich(loc);
            foreach (DataRow r in dtChiTiet.Rows)
            {
                dgvThongKe.Rows.Add(
                    r["MaThanhToan"].ToString(),
                    r["MaSV"].ToString(),
                    r["HoTen"].ToString(),
                    r["NgayTT"].ToString(),
                    r["GioTT"].ToString(),
                    r["PhuongThuc"].ToString(),
                    string.Format("{0:N0} đ", Convert.ToDecimal(r["SoTienThanhToan"])));
            }
            dgvThongKe.ClearSelection();

            DatLaiBieuDo("Số giao dịch theo Phương thức thanh toán");
            DataTable dtPT = ThongKeRepository.LayThongKeTheoPhuongThuc(loc);

            Series sPT = new Series("Phương thức")
            {
                ChartType = SeriesChartType.Pie,
                IsValueShownAsLabel = true
            };

            Color[] bangMau = { Color.DodgerBlue, Color.DarkOrange, Color.MediumSeaGreen, Color.MediumPurple };
            int colorIdx = 0;

            foreach (DataRow r in dtPT.Rows)
            {
                string pt = r["PhuongThuc"].ToString();
                int soGD = Convert.ToInt32(r["SoGiaoDich"]);
                decimal tien = Convert.ToDecimal(r["TongTienThu"]);

                if (soGD > 0)
                {
                    int pIdx = sPT.Points.AddXY(pt, soGD);
                    sPT.Points[pIdx].Color = bangMau[colorIdx % bangMau.Length];
                    sPT.Points[pIdx].Label = string.Format("{0}: {1} GD", pt, soGD);
                    sPT.Points[pIdx].LegendText = string.Format("{0} ({1:N0} đ)", pt, tien);
                    colorIdx++;
                }
            }

            chartThongKe.Series.Add(sPT);
        }

        #endregion
    }
}
