namespace QuanLyHocPhiSV
{
    partial class Form3
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.groupBox2 = new System.Windows.Forms.GroupBox();
            this.dgvChiTietHocPhi = new System.Windows.Forms.DataGridView();
            this.dgvChiTietPhuPhi = new System.Windows.Forms.DataGridView();
            this.label1 = new System.Windows.Forms.Label();
            this.label2 = new System.Windows.Forms.Label();
            this.label3 = new System.Windows.Forms.Label();
            this.txtTongHocPhi = new System.Windows.Forms.TextBox();
            this.txtTongPhuPhi = new System.Windows.Forms.TextBox();
            this.txtTongPhaiThu = new System.Windows.Forms.TextBox();
            this.btnDong = new System.Windows.Forms.Button();
            this.clnSTT = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.clnTenHP = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.clnSTC = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.clnDonGia = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.clnThanhTien = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn1 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.clnTenPhuPhi = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn2 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.clnSoLuong = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.dataGridViewTextBoxColumn3 = new System.Windows.Forms.DataGridViewTextBoxColumn();
            this.groupBox1.SuspendLayout();
            this.groupBox2.SuspendLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvChiTietHocPhi)).BeginInit();
            ((System.ComponentModel.ISupportInitialize)(this.dgvChiTietPhuPhi)).BeginInit();
            this.SuspendLayout();
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.txtTongHocPhi);
            this.groupBox1.Controls.Add(this.label1);
            this.groupBox1.Controls.Add(this.dgvChiTietHocPhi);
            this.groupBox1.Location = new System.Drawing.Point(12, 12);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(553, 271);
            this.groupBox1.TabIndex = 0;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "Chi tiết học phí";
            // 
            // groupBox2
            // 
            this.groupBox2.Controls.Add(this.txtTongPhuPhi);
            this.groupBox2.Controls.Add(this.label2);
            this.groupBox2.Controls.Add(this.dgvChiTietPhuPhi);
            this.groupBox2.Location = new System.Drawing.Point(571, 12);
            this.groupBox2.Name = "groupBox2";
            this.groupBox2.Size = new System.Drawing.Size(553, 271);
            this.groupBox2.TabIndex = 1;
            this.groupBox2.TabStop = false;
            this.groupBox2.Text = "Chi tiết phụ phí";
            // 
            // dgvChiTietHocPhi
            // 
            this.dgvChiTietHocPhi.AllowUserToAddRows = false;
            this.dgvChiTietHocPhi.AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.AllCells;
            this.dgvChiTietHocPhi.BackgroundColor = System.Drawing.Color.White;
            this.dgvChiTietHocPhi.CellBorderStyle = System.Windows.Forms.DataGridViewCellBorderStyle.SingleHorizontal;
            this.dgvChiTietHocPhi.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvChiTietHocPhi.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.clnSTT,
            this.clnTenHP,
            this.clnSTC,
            this.clnDonGia,
            this.clnThanhTien});
            this.dgvChiTietHocPhi.Location = new System.Drawing.Point(15, 21);
            this.dgvChiTietHocPhi.Name = "dgvChiTietHocPhi";
            this.dgvChiTietHocPhi.ReadOnly = true;
            this.dgvChiTietHocPhi.RowHeadersVisible = false;
            this.dgvChiTietHocPhi.RowTemplate.Height = 24;
            this.dgvChiTietHocPhi.Size = new System.Drawing.Size(523, 203);
            this.dgvChiTietHocPhi.TabIndex = 0;
            // 
            // dgvChiTietPhuPhi
            // 
            this.dgvChiTietPhuPhi.AllowUserToAddRows = false;
            this.dgvChiTietPhuPhi.AutoSizeColumnsMode = System.Windows.Forms.DataGridViewAutoSizeColumnsMode.AllCells;
            this.dgvChiTietPhuPhi.BackgroundColor = System.Drawing.Color.White;
            this.dgvChiTietPhuPhi.CellBorderStyle = System.Windows.Forms.DataGridViewCellBorderStyle.SingleHorizontal;
            this.dgvChiTietPhuPhi.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgvChiTietPhuPhi.Columns.AddRange(new System.Windows.Forms.DataGridViewColumn[] {
            this.dataGridViewTextBoxColumn1,
            this.clnTenPhuPhi,
            this.dataGridViewTextBoxColumn2,
            this.clnSoLuong,
            this.dataGridViewTextBoxColumn3});
            this.dgvChiTietPhuPhi.Location = new System.Drawing.Point(16, 21);
            this.dgvChiTietPhuPhi.Name = "dgvChiTietPhuPhi";
            this.dgvChiTietPhuPhi.ReadOnly = true;
            this.dgvChiTietPhuPhi.RowHeadersVisible = false;
            this.dgvChiTietPhuPhi.RowTemplate.Height = 24;
            this.dgvChiTietPhuPhi.Size = new System.Drawing.Size(523, 203);
            this.dgvChiTietPhuPhi.TabIndex = 0;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(288, 230);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(91, 17);
            this.label1.TabIndex = 1;
            this.label1.Text = "Tổng học phí";
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(297, 230);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(92, 17);
            this.label2.TabIndex = 1;
            this.label2.Text = "Tổng phụ phí";
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(739, 299);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(96, 17);
            this.label3.TabIndex = 2;
            this.label3.Text = "Tổng phải thu";
            // 
            // txtTongHocPhi
            // 
            this.txtTongHocPhi.Location = new System.Drawing.Point(385, 230);
            this.txtTongHocPhi.Name = "txtTongHocPhi";
            this.txtTongHocPhi.ReadOnly = true;
            this.txtTongHocPhi.Size = new System.Drawing.Size(144, 22);
            this.txtTongHocPhi.TabIndex = 2;
            this.txtTongHocPhi.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            // 
            // txtTongPhuPhi
            // 
            this.txtTongPhuPhi.Location = new System.Drawing.Point(395, 230);
            this.txtTongPhuPhi.Name = "txtTongPhuPhi";
            this.txtTongPhuPhi.ReadOnly = true;
            this.txtTongPhuPhi.Size = new System.Drawing.Size(144, 22);
            this.txtTongPhuPhi.TabIndex = 2;
            this.txtTongPhuPhi.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            // 
            // txtTongPhaiThu
            // 
            this.txtTongPhaiThu.Location = new System.Drawing.Point(841, 299);
            this.txtTongPhaiThu.Name = "txtTongPhaiThu";
            this.txtTongPhaiThu.ReadOnly = true;
            this.txtTongPhaiThu.Size = new System.Drawing.Size(169, 22);
            this.txtTongPhaiThu.TabIndex = 3;
            this.txtTongPhaiThu.TextAlign = System.Windows.Forms.HorizontalAlignment.Right;
            // 
            // btnDong
            // 
            this.btnDong.Location = new System.Drawing.Point(1016, 289);
            this.btnDong.Name = "btnDong";
            this.btnDong.Size = new System.Drawing.Size(108, 44);
            this.btnDong.TabIndex = 4;
            this.btnDong.Text = "Đóng";
            this.btnDong.UseVisualStyleBackColor = true;
            this.btnDong.Click += new System.EventHandler(this.btnDong_Click);
            // 
            // clnSTT
            // 
            this.clnSTT.HeaderText = "STT";
            this.clnSTT.Name = "clnSTT";
            this.clnSTT.ReadOnly = true;
            // 
            // clnTenHP
            // 
            this.clnTenHP.HeaderText = "Tên học phần";
            this.clnTenHP.Name = "clnTenHP";
            this.clnTenHP.ReadOnly = true;
            // 
            // clnSTC
            // 
            this.clnSTC.HeaderText = "Số tín chỉ";
            this.clnSTC.Name = "clnSTC";
            this.clnSTC.ReadOnly = true;
            // 
            // clnDonGia
            // 
            this.clnDonGia.HeaderText = "Đơn giá";
            this.clnDonGia.Name = "clnDonGia";
            this.clnDonGia.ReadOnly = true;
            // 
            // clnThanhTien
            // 
            this.clnThanhTien.HeaderText = "Thành tiền";
            this.clnThanhTien.Name = "clnThanhTien";
            this.clnThanhTien.ReadOnly = true;
            // 
            // dataGridViewTextBoxColumn1
            // 
            this.dataGridViewTextBoxColumn1.HeaderText = "STT";
            this.dataGridViewTextBoxColumn1.Name = "dataGridViewTextBoxColumn1";
            this.dataGridViewTextBoxColumn1.ReadOnly = true;
            // 
            // clnTenPhuPhi
            // 
            this.clnTenPhuPhi.HeaderText = "Tên phụ phí";
            this.clnTenPhuPhi.Name = "clnTenPhuPhi";
            this.clnTenPhuPhi.ReadOnly = true;
            // 
            // dataGridViewTextBoxColumn2
            // 
            this.dataGridViewTextBoxColumn2.HeaderText = "Đơn giá";
            this.dataGridViewTextBoxColumn2.Name = "dataGridViewTextBoxColumn2";
            this.dataGridViewTextBoxColumn2.ReadOnly = true;
            // 
            // clnSoLuong
            // 
            this.clnSoLuong.HeaderText = "Số lượng";
            this.clnSoLuong.Name = "clnSoLuong";
            this.clnSoLuong.ReadOnly = true;
            // 
            // dataGridViewTextBoxColumn3
            // 
            this.dataGridViewTextBoxColumn3.HeaderText = "Thành tiền";
            this.dataGridViewTextBoxColumn3.Name = "dataGridViewTextBoxColumn3";
            this.dataGridViewTextBoxColumn3.ReadOnly = true;
            // 
            // Form3
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(8F, 16F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1142, 357);
            this.Controls.Add(this.btnDong);
            this.Controls.Add(this.txtTongPhaiThu);
            this.Controls.Add(this.label3);
            this.Controls.Add(this.groupBox2);
            this.Controls.Add(this.groupBox1);
            this.Name = "Form3";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterParent;
            this.Text = "Chi tiết học phí";
            this.Load += new System.EventHandler(this.Form3_Load);
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.groupBox2.ResumeLayout(false);
            this.groupBox2.PerformLayout();
            ((System.ComponentModel.ISupportInitialize)(this.dgvChiTietHocPhi)).EndInit();
            ((System.ComponentModel.ISupportInitialize)(this.dgvChiTietPhuPhi)).EndInit();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox1;
        private System.Windows.Forms.GroupBox groupBox2;
        private System.Windows.Forms.TextBox txtTongHocPhi;
        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.DataGridView dgvChiTietHocPhi;
        private System.Windows.Forms.TextBox txtTongPhuPhi;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.DataGridView dgvChiTietPhuPhi;
        private System.Windows.Forms.Label label3;
        private System.Windows.Forms.TextBox txtTongPhaiThu;
        private System.Windows.Forms.Button btnDong;
        private System.Windows.Forms.DataGridViewTextBoxColumn clnSTT;
        private System.Windows.Forms.DataGridViewTextBoxColumn clnTenHP;
        private System.Windows.Forms.DataGridViewTextBoxColumn clnSTC;
        private System.Windows.Forms.DataGridViewTextBoxColumn clnDonGia;
        private System.Windows.Forms.DataGridViewTextBoxColumn clnThanhTien;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn1;
        private System.Windows.Forms.DataGridViewTextBoxColumn clnTenPhuPhi;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn2;
        private System.Windows.Forms.DataGridViewTextBoxColumn clnSoLuong;
        private System.Windows.Forms.DataGridViewTextBoxColumn dataGridViewTextBoxColumn3;
    }
}