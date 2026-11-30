using BTLQuanLyBanOTo.Classes;
using BTLQuanLyBanOTo.HeThong;
using System;
using System.Data.SqlClient;
using System.Linq;
using System.Windows.Forms;

namespace BTLQuanLyBanOTo.NghiepVu
{
    public partial class frmDangKy : Form
    {
        public frmDangKy()
        {
            InitializeComponent();
            this.AcceptButton = btnDK;
            this.FormClosed += frmDangKy_FormClosed;
        }

        DataProcesser dt;
        private bool isSwitchingToLogin = false;

        private void frmDangKy_FormClosed(object sender, FormClosedEventArgs e)
        {
            dt?.Dispose();

            if (!frmMain.LoginSuccessful && !isSwitchingToLogin && e.CloseReason == CloseReason.UserClosing)
            {
                frmMain parentForm = this.MdiParent as frmMain;
                if (parentForm != null && !parentForm.IsDisposed)
                {
                    parentForm.BeginInvoke(new Action(() =>
                    {
                        if (!parentForm.IsDisposed && !frmMain.LoginSuccessful)
                        {
                            parentForm.mnuHTDangNhap_Click(this, EventArgs.Empty);
                        }
                    }));
                }
            }
        }

        private void lblDangNhap_Click(object sender, EventArgs e)
        {
            isSwitchingToLogin = true;
            frmMain parentForm = this.MdiParent as frmMain;

            if (parentForm != null)
            {
                parentForm.mnuHTDangNhap_Click(sender, e);
            }
            this.Close();
        }

        private void frmDangKy_Load(object sender, EventArgs e)
        {
            dt = new DataProcesser();

            LoadCBO();
            reset();
        }

        private void LoadCBO()
        {
            try
            {
                string sql = "SELECT MaCV, TenCV FROM CongViec WHERE MaCV = N'CV03' AND TrangThai = 1";
                cboChucVu.DataSource = dt.ExecuteQuery(sql);
                cboChucVu.DisplayMember = "TenCV";
                cboChucVu.ValueMember = "MaCV";
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi tải danh sách chức vụ: " + ex.Message, "Lỗi DB", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void reset()
        {
            txtMa.Text = "";
            txtMa.Focus();
            txtTen.Text = "";
            dtpNgaySinh.Value = DateTime.Today.AddYears(-18);
            radNam.Checked = false;
            radNu.Checked = false;
            txtDienThoai.Text = "";
            txtDiaChi.Text = "";
            txtMK.Text = "";
            txtXNMK.Text = "";
        }

        private void btnDK_Click(object sender, EventArgs e)
        {
            if (dt == null)
            {
                dt = new DataProcesser();
            }

            string maNV = txtMa.Text.Trim();
            string tenNV = txtTen.Text.Trim();
            string diaChi = txtDiaChi.Text.Trim();
            string mk = txtMK.Text;
            string xnMk = txtXNMK.Text;
            string sdt = txtDienThoai.Text.Trim();
            DateTime ngaySinh = dtpNgaySinh.Value;

            // Kiểm tra trống
            if (string.IsNullOrWhiteSpace(maNV) || string.IsNullOrWhiteSpace(tenNV) ||
                string.IsNullOrWhiteSpace(mk) || string.IsNullOrWhiteSpace(xnMk) ||
                string.IsNullOrWhiteSpace(sdt) || (!radNam.Checked && !radNu.Checked))
            {
                MessageBox.Show("Vui lòng nhập đầy đủ thông tin", "Lỗi Đăng ký", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                txtMa.Focus();
                return;
            }

            if (maNV.Length > 50 || tenNV.Length > 100 || diaChi.Length > 255 || mk.Length > 100)
            {
                MessageBox.Show("Độ dài dữ liệu vượt quá giới hạn cho phép (Mã <= 50, Tên/Mật khẩu <= 100, Địa chỉ <= 255 ký tự).", "Lỗi Đăng ký", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // ktra tuổi
            DateTime tuoiToiThieu = DateTime.Today.AddYears(-18);

            if (ngaySinh.Date > tuoiToiThieu)
            {
                MessageBox.Show("Bạn phải đủ 18 tuổi trở lên để đăng ký!", "Lỗi Đăng ký", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Kiểm tra mật khẩu khớp
            if (mk != xnMk)
            {
                MessageBox.Show("Mật khẩu và Xác nhận Mật khẩu không khớp!", "Lỗi Đăng ký", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                txtMK.Focus();
                return;
            }

            // Kiểm tra sdt chỉ có số và đủ 10 chữ số
            if (sdt.Length != 10 || !sdt.All(char.IsDigit))
            {
                MessageBox.Show("Số điện thoại phải là 10 chữ số. Vui lòng kiểm tra lại!", "Lỗi Đăng ký", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                txtDienThoai.Focus();
                return;
            }

            if (cboChucVu.SelectedValue == null || string.IsNullOrWhiteSpace(cboChucVu.SelectedValue.ToString()))
            {
                MessageBox.Show("Không tìm thấy chức vụ mặc định (CV03) đang hoạt động. Vui lòng liên hệ quản trị viên!", "Lỗi Đăng ký", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            try
            {
                //lọc trùng
                string sqlKT = "SELECT COUNT(*) FROM NhanVien WHERE MaNV = @ma";
                object scalar = dt.ExecuteScalar(sqlKT, new SqlParameter[] { new SqlParameter("@ma", maNV) });
                int count = scalar != null && scalar != DBNull.Value ? Convert.ToInt32(scalar) : 0;

                if (count > 0)
                {
                    MessageBox.Show("Tên đăng nhập đã tồn tại. Vui lòng chọn tên khác!", "Lỗi Đăng ký", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    txtMa.Focus();
                    return;
                }

                //lưu vào db
                string gioiTinh = radNam.Checked ? "Nam" : "Nữ";

                string sql = @"INSERT INTO NhanVien (MaNV, TenNV, GioiTinh, NgaySinh, DienThoai, DiaChi, MaCV, MatKhau)
                             VALUES (@ma, @ten, @gt, @ns, @dt, @dc, @maCV, @mk)";

                SqlParameter[] prms = new SqlParameter[]
                {
                    new SqlParameter("@ma", maNV),
                    new SqlParameter("@ten", tenNV),
                    new SqlParameter("@gt", gioiTinh),
                    new SqlParameter("@ns", ngaySinh),
                    new SqlParameter("@dt", sdt),
                    new SqlParameter("@dc", diaChi),
                    new SqlParameter("@maCV", cboChucVu.SelectedValue.ToString()),
                    new SqlParameter("@mk", mk)
                };

                int r = dt.ExecuteNonQuery(sql, prms);
                if (r > 0)
                {
                    MessageBox.Show("Đăng ký thành công! Bạn có thể đăng nhập ngay.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    frmDangNhap.TDN_DKy = maNV;
                    frmDangNhap.MK_DKy = mk;
                    lblDangNhap_Click(sender, e);
                }
                else
                {
                    MessageBox.Show("Đăng ký thất bại. Vui lòng kiểm tra lại thông tin!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi đăng ký tài khoản: " + ex.Message, "Lỗi DB", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnHuy_Click(object sender, EventArgs e)
        {
            reset();
        }

        private void lblTTMK_Click(object sender, EventArgs e)
        {
            if (txtMK.UseSystemPasswordChar == true)
            {
                txtMK.UseSystemPasswordChar = false;
                lblTTMK.Text = "( Ẩn )";
            }
            else
            {
                txtMK.UseSystemPasswordChar = true;
                lblTTMK.Text = "( Hiện )";
            }
        }

        private void lblTTXNMK_Click(object sender, EventArgs e)
        {
            if (txtXNMK.UseSystemPasswordChar == true)
            {
                txtXNMK.UseSystemPasswordChar = false;
                lblTTXNMK.Text = "( Ẩn )";
            }
            else
            {
                txtXNMK.UseSystemPasswordChar = true;
                lblTTXNMK.Text = "( Hiện )";
            }
        }
    }
}
