using System;
using System.Drawing;
using System.Windows.Forms;
using QuanLyHocPhiSV.DataAccess;
using QuanLyHocPhiSV.Reports;

namespace QuanLyHocPhiSV
{
    public partial class FormBaoCaoThongKe : Form
    {
        private readonly BoLocThongKe _boLoc;
        private readonly MoTaBoLocBaoCao _moTaBoLoc;
        private readonly int _cheDoXem;
        private DuLieuBaoCaoThongKe _baoCao;

        public FormBaoCaoThongKe()
            : this(new BoLocThongKe(), null, 0)
        {
        }

        public FormBaoCaoThongKe(BoLocThongKe boLoc, MoTaBoLocBaoCao moTaBoLoc, int cheDoXem)
        {
            InitializeComponent();
            _boLoc = boLoc ?? new BoLocThongKe();
            _moTaBoLoc = moTaBoLoc;
            _cheDoXem = cheDoXem;
        }

        public FormBaoCaoThongKe(BoLocThongKe boLoc, MoTaBoLocBaoCao moTaBoLoc, int cheDoXem, Image anhBieuDoNguon)
            : this(boLoc, moTaBoLoc, cheDoXem)
        {
        }

        private void FormBaoCaoThongKe_Load(object sender, EventArgs e)
        {
            TaiDuLieuBaoCao();
            CanGiuaKhungBaoCao();
        }

        private void FormBaoCaoThongKe_FormClosed(object sender, FormClosedEventArgs e)
        {
            if (_baoCao != null)
            {
                _baoCao.Dispose();
                _baoCao = null;
            }
        }

        private void pnlScroll_Resize(object sender, EventArgs e)
        {
            CanGiuaKhungBaoCao();
        }

        private void CanGiuaKhungBaoCao()
        {
            int x = Math.Max(16, (pnlScroll.ClientSize.Width - pnlVien.Width) / 2);
            pnlVien.Location = new Point(x, 14);
        }

        private void TaiDuLieuBaoCao()
        {
            try
            {
                _baoCao = ThongKeReportBuilder.TaoDuLieuBaoCao(_boLoc, _moTaBoLoc, _cheDoXem, null);

                Text = "Xem trước phiếu thống kê - " + _baoCao.TenBaoCao;
                lblNgayThangHeader.Text = string.Format(
                    "Hải Phòng, ngày {0:00} tháng {1:00} năm {2:0000}",
                    _baoCao.ThoiGianLap.Day,
                    _baoCao.ThoiGianLap.Month,
                    _baoCao.ThoiGianLap.Year);
                lblTenBaoCao.Text = _baoCao.TenBaoCao;
                lblThoiGianLap.Text = string.Format(
                    "Thời gian lập báo cáo: {0:dd/MM/yyyy HH:mm}   |   Khoảng thời gian thống kê: {1}",
                    _baoCao.ThoiGianLap,
                    _baoCao.MoTaBoLoc.KhoangThoiGian);

                // Điều kiện lọc
                lblLocKhoa.Text = "Khoa/Viện: " + _baoCao.MoTaBoLoc.TenKhoa;
                lblLocNganh.Text = "Ngành: " + _baoCao.MoTaBoLoc.TenNganh;
                lblLocChuyenNganh.Text = "Chuyên ngành: " + _baoCao.MoTaBoLoc.TenChuyenNganh;
                lblLocNamHocKy.Text = string.Format("Năm học / Học kỳ: {0} - {1}", _baoCao.MoTaBoLoc.NamHoc, _baoCao.MoTaBoLoc.TenHocKy);
                lblLocTrangThai.Text = "Trạng thái TT: " + _baoCao.MoTaBoLoc.TrangThai;
                lblLocPhuongThuc.Text = "Phương thức TT: " + _baoCao.MoTaBoLoc.PhuongThuc;

                // 6 chỉ số tổng quan KPI
                ChiSoTongQuanThongKe kpi = _baoCao.TongQuan;
                lblKpiTongSV.Text = string.Format("{0:N0} SV", kpi.TongSinhVien);
                lblKpiDaTT.Text = string.Format("{0:N0} ({1:0.0}%)", kpi.SoSVDaThanhToan, kpi.TyLeDaThanhToan);
                lblKpiChuaTT.Text = string.Format("{0:N0} ({1:0.0}%)", kpi.SoSVChuaThanhToan, kpi.TyLeChuaThanhToan);
                lblKpiHoaDon.Text = string.Format("{0:N0} / {1:N0} HĐ", kpi.SoHoaDonDaThanhToan, kpi.SoHoaDonChuaThanhToan);
                lblKpiGiaoDich.Text = string.Format("{0:N0} GD", kpi.SoGiaoDich);
                lblKpiTongThu.Text = string.Format("{0:N0} đ", kpi.TongTienDaThu);

                // Bảng số liệu chi tiết
                NapBangBaoCao();

                lblTongTienBangChu.Text = "Tổng số tiền đã thu (viết bằng chữ): " + TienBangChuHelper.ChuyenSangChu(kpi.TongTienDaThu);

                // Khu vực chữ ký
                lblNgayKy.Text = string.Format(
                    "Hải Phòng, ngày {0:00} tháng {1:00} năm {2:0000}",
                    _baoCao.ThoiGianLap.Day,
                    _baoCao.ThoiGianLap.Month,
                    _baoCao.ThoiGianLap.Year);

                lblNgayInFooter.Text = string.Format("Ngày xuất: {0:dd/MM/yyyy HH:mm}", DateTime.Now);
            }
            catch (Exception ex)
            {
                MessageBox.Show(
                    "Lỗi khi tạo dữ liệu xem trước phiếu thống kê từ cơ sở dữ liệu.\n\nChi tiết: " + ex.Message,
                    "Lỗi cơ sở dữ liệu",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
                Close();
            }
        }

        private void NapBangBaoCao()
        {
            dgvBaoCao.Rows.Clear();
            dgvBaoCao.Columns.Clear();
            dgvBaoCao.EnableHeadersVisualStyles = false;
            dgvBaoCao.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(30, 68, 122);
            dgvBaoCao.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            dgvBaoCao.ColumnHeadersDefaultCellStyle.Font = new Font("Microsoft Sans Serif", 8.5F, FontStyle.Bold);
            dgvBaoCao.ColumnHeadersDefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;

            for (int i = 0; i < _baoCao.DanhSachCot.Count; i++)
            {
                CotBaoCaoThongKe col = _baoCao.DanhSachCot[i];
                DataGridViewTextBoxColumn dgvCol = new DataGridViewTextBoxColumn
                {
                    Name = "col_" + col.Key,
                    HeaderText = col.Header,
                    FillWeight = col.Weight,
                    ReadOnly = true,
                    SortMode = DataGridViewColumnSortMode.NotSortable
                };

                if (col.LoaiGiaTri == LoaiGiaTriCot.CenterText || (col.LoaiGiaTri == LoaiGiaTriCot.Integer && i == 0))
                {
                    dgvCol.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;
                }
                else if (col.LoaiGiaTri == LoaiGiaTriCot.DecimalMoney || col.LoaiGiaTri == LoaiGiaTriCot.Percent || col.LoaiGiaTri == LoaiGiaTriCot.Integer)
                {
                    dgvCol.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                }
                else
                {
                    dgvCol.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
                }

                dgvBaoCao.Columns.Add(dgvCol);
            }

            foreach (HangBaoCaoThongKe hang in _baoCao.DanhSachHang)
            {
                int rowIdx = dgvBaoCao.Rows.Add(hang.GiaTriHienThi);
                if (hang.LaDongTongCong)
                {
                    DataGridViewRow r = dgvBaoCao.Rows[rowIdx];
                    r.DefaultCellStyle.BackColor = Color.FromArgb(232, 240, 250);
                    r.DefaultCellStyle.ForeColor = Color.FromArgb(20, 35, 65);
                    r.DefaultCellStyle.Font = new Font("Microsoft Sans Serif", 8.5F, FontStyle.Bold);
                }
            }

            dgvBaoCao.ClearSelection();
        }

        private void btnXuatPDF_Click(object sender, EventArgs e)
        {
            ThongKePrinter.XuatFilePDF(_baoCao, this);
        }

        private void btnXuatExcel_Click(object sender, EventArgs e)
        {
            ThongKeExcelExporter.XuatFileExcel(_baoCao, this);
        }

        private void btnXuatWord_Click(object sender, EventArgs e)
        {
            ThongKeWordExporter.XuatFileWord(_baoCao, this);
        }

        private void btnDong_Click(object sender, EventArgs e)
        {
            Close();
        }
    }
}
