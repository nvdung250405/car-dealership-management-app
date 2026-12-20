using BTLQuanLyBanOTo.Classes;
using System;
using System.Data.SqlClient;
using System.Linq;
using System.Windows.Forms;

namespace BTLQuanLyBanOTo.DanhMuc
{
    public partial class frmNhanVien : Form
    {
        public frmNhanVien()
        {
            InitializeComponent();
        }

        DataProcesser dt;
        private string action = "";
        private int TrangThai_HienTai = 1;
        private void frmNhanVien_Load(object sender, EventArgs e)
        {
            dt = new DataProcesser();
            reset();
            LoadDGV();
            LoadCBO();
        }

        public void reset()
        {
            txtMa.Text = "";
            txtMa.Focus();
            txtTen.Text = "";
            cboChucVu.SelectedIndex = -1;
            radNam.Checked = false;
            radNu.Checked = false;
            dtpNgaySinh.Value = DateTime.Now;
            txtDienThoai.Text = "";
            txtDiaChi.Text = "";
            txtMK.Text = "";

            btnThem.Enabled = true;
            btnSua.Enabled = false;
            btnXoa.Enabled = false;
            btnLuu.Enabled = false;
            btnBoQua.Enabled = false;

            radHD.Checked = false;
            radKHD.Checked = false;
            TrangThai_HienTai = 1;

            action = "";
        }

        public void LoadDGV()
        {
            try
            {
                string sql = @"SELECT nv.MaNV, nv.TenNV, nv.GioiTinh, nv.NgaySinh, nv.DienThoai, nv.DiaChi, nv.MaCV, cv.TenCV, nv.TrangThai
                             FROM NhanVien nv JOIN CongViec cv ON cv.MaCV = nv.MaCV";
                dgvNhanVien.DataSource = dt.ExecuteQuery(sql);
                if (dgvNhanVien.Columns["MaCV"] != null)
                {
                    dgvNhanVien.Columns["MaCV"].Visible = false;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi tải dữ liệu:\n" + ex.Message,
                    "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void LoadCBO()
        {
            try
            {
                string sql = "SELECT * FROM CongViec where TrangThai = 1";
                var tbl = dt.ExecuteQuery(sql);
                cboChucVu.DataSource = tbl;
                cboChucVu.DisplayMember = "TenCV";
                cboChucVu.ValueMember = "MaCV";
                cboChucVu.SelectedIndex = -1;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi tải danh sách chức vụ:\n" + ex.Message,
                    "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnThem_Click(object sender, EventArgs e)
        {
            reset();
            try
            {
                txtMa.Text = TaoMaTuDong();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi tạo mã tự động:\n" + ex.Message,
                    "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            btnSua.Enabled = false;
            btnXoa.Enabled = false;
            btnLuu.Enabled = true;
            btnBoQua.Enabled = true;
            action = "add";
        }

        private void btnSua_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtMa.Text))
            {
                MessageBox.Show("Vui lòng chọn nhân viên cần sửa!",
                    "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            btnThem.Enabled = false;
            btnXoa.Enabled = false;
            btnLuu.Enabled = true;
            btnBoQua.Enabled = true;
            action = "edit";
        }

        private void btnXoa_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtMa.Text))
            {
                MessageBox.Show("Vui lòng chọn nhân viên cần xóa!",
                    "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (TrangThai_HienTai == 1)
            {
                // Trạng thái = 1: Đang hoạt động, KHÔNG CHO PHÉP XÓA VĨNH VIỄN
                MessageBox.Show("Nhân viên đang hoạt động (Trạng thái = 1). Vui lòng chuyển sang trạng thái 0 (Sửa -> Ngừng hoạt động) trước khi xóa vĩnh viễn.", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            btnThem.Enabled = false;
            btnSua.Enabled = false;
            btnLuu.Enabled = true;
            btnBoQua.Enabled = true;
            action = "delete";
        }

        private string TaoMaTuDong()
        {
            string prefix = "NV";
            int soThuTuMoi = 1;
            int soChuSo = 4;

            string sql = "SELECT MaNV FROM NhanVien WHERE MaNV LIKE @prefix";
            SqlParameter[] prms = new SqlParameter[] {
                new SqlParameter("@prefix", prefix + "%")
            };

            var tbl = dt.ExecuteQuery(sql, prms);
            int maxSo = 0;
            foreach (System.Data.DataRow row in tbl.Rows)
            {
                string ma = row[0]?.ToString() ?? "";
                if (ma.StartsWith(prefix) && int.TryParse(ma.Substring(prefix.Length), out int soHienTai) && soHienTai > maxSo)
                {
                    maxSo = soHienTai;
                }
            }
            soThuTuMoi = maxSo + 1;

            return prefix + soThuTuMoi.ToString("D" + soChuSo);
        }

        private void btnLuu_Click(object sender, EventArgs e)
        {
            if (action != "add" && action != "edit" && action != "delete") return;

            try
            {
                if (string.IsNullOrWhiteSpace(txtMa.Text))
                {
                    MessageBox.Show("Vui lòng nhập đầy đủ thông tin!",
                        "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (action == "delete")
                {
                    DialogResult dr = MessageBox.Show("Bạn có chắc muốn xóa nhân viên này?",
                        "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                    if (dr == DialogResult.No) return;

                    string sql = "DELETE FROM NhanVien WHERE MaNV=@ma";
                    int r = dt.ExecuteNonQuery(sql, new SqlParameter[]
                    {
                        new SqlParameter("@ma", txtMa.Text.Trim())
                    });
                    MessageBox.Show(r > 0 ? "Xóa thành công!" : "Xóa thất bại!",
                        "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    LoadDGV();
                    reset();
                    return;
                }

                // Kiểm tra trống
                if (string.IsNullOrWhiteSpace(txtTen.Text) ||
                    cboChucVu.SelectedIndex == -1 ||
                    cboChucVu.SelectedValue == null ||
                    (!radNam.Checked && !radNu.Checked) ||
                    string.IsNullOrWhiteSpace(txtDienThoai.Text) ||
                    string.IsNullOrWhiteSpace(txtDiaChi.Text) ||
                    (radHD.Checked == false && radKHD.Checked == false))
                {
                    MessageBox.Show("Vui lòng nhập đầy đủ thông tin!",
                        "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (action == "add" && string.IsNullOrWhiteSpace(txtMK.Text))
                {
                    MessageBox.Show("Vui lòng nhập mật khẩu cho nhân viên mới!",
                        "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    txtMK.Focus();
                    return;
                }

                // Kiểm tra tuổi
                if (dtpNgaySinh.Value.Date > DateTime.Today.AddYears(-18))
                {
                    MessageBox.Show("Nhân viên phải đủ 18 tuổi!",
                        "Lỗi dữ liệu", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // Kiểm tra SDT hợp lệ
                string sdt = txtDienThoai.Text.Trim();
                if (sdt.Length < 9 || sdt.Length > 11 || !sdt.All(char.IsDigit))
                {
                    MessageBox.Show("Số điện thoại không hợp lệ (9–11 chữ số)!",
                        "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    txtDienThoai.Focus();
                    return;
                }

                if (action == "add")
                {
                    // Kiểm tra trùng mã
                    string sqlKT = "SELECT COUNT(*) FROM NhanVien WHERE MaNV = @ma";
                    int rKT = Convert.ToInt32(dt.ExecuteScalar(sqlKT, new SqlParameter[]
                    {
                        new SqlParameter("@ma", txtMa.Text.Trim())
                    }));

                    if (rKT > 0)
                    {
                        MessageBox.Show("Đã có mã nhân viên này, vui lòng nhập mã khác!",
                            "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    string sql = "INSERT INTO NhanVien(MaNV, TenNV, GioiTinh, NgaySinh, DienThoai, DiaChi, MaCV, MatKhau, TrangThai) " +
                                 "VALUES(@ma, @ten, @gt, @ns, @dt, @dc, @macv, @mk, @tt)";
                    int r = dt.ExecuteNonQuery(sql, new SqlParameter[]
                    {
                        new SqlParameter("@ma", txtMa.Text.Trim()),
                        new SqlParameter("@ten", txtTen.Text.Trim()),
                        new SqlParameter("@gt", radNam.Checked ? "Nam" : "Nữ"),
                        new SqlParameter("@ns", dtpNgaySinh.Value),
                        new SqlParameter("@dt", txtDienThoai.Text.Trim()),
                        new SqlParameter("@dc", txtDiaChi.Text.Trim()),
                        new SqlParameter("@macv", cboChucVu.SelectedValue),
                        new SqlParameter("@mk", txtMK.Text.Trim()),
                        new SqlParameter("@tt", radHD.Checked==true? 1:0)
                    });

                    MessageBox.Show(r > 0 ? "Thêm nhân viên thành công!" : "Thêm thất bại!",
                        "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }

                if (action == "edit")
                {
                    bool hasNewPassword = !string.IsNullOrWhiteSpace(txtMK.Text);
                    string sql = hasNewPassword
                        ? "UPDATE NhanVien SET TenNV=@ten, GioiTinh=@gt, NgaySinh=@ns, DienThoai=@dt, DiaChi=@dc, MaCV=@macv, MatKhau=@mk, TrangThai=@tt WHERE MaNV=@ma"
                        : "UPDATE NhanVien SET TenNV=@ten, GioiTinh=@gt, NgaySinh=@ns, DienThoai=@dt, DiaChi=@dc, MaCV=@macv, TrangThai=@tt WHERE MaNV=@ma";

                    var prms = new System.Collections.Generic.List<SqlParameter>
                    {
                        new SqlParameter("@ma", txtMa.Text.Trim()),
                        new SqlParameter("@ten", txtTen.Text.Trim()),
                        new SqlParameter("@gt", radNam.Checked ? "Nam" : "Nữ"),
                        new SqlParameter("@ns", dtpNgaySinh.Value),
                        new SqlParameter("@dt", txtDienThoai.Text.Trim()),
                        new SqlParameter("@dc", txtDiaChi.Text.Trim()),
                        new SqlParameter("@macv", cboChucVu.SelectedValue),
                        new SqlParameter("@tt", radHD.Checked==true? 1:0)
                    };
                    if (hasNewPassword)
                    {
                        prms.Add(new SqlParameter("@mk", txtMK.Text.Trim()));
                    }

                    int r = dt.ExecuteNonQuery(sql, prms.ToArray());

                    MessageBox.Show(r > 0 ? "Sửa nhân viên thành công!" : "Sửa thất bại!",
                        "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }

                LoadDGV();
                reset();
            }
            catch (SqlException ex)
            {
                if (ex.Number == 547)
                    MessageBox.Show("Không thể xóa vì nhân viên này đang được sử dụng ở bảng khác!",
                        "Lỗi ràng buộc", MessageBoxButtons.OK, MessageBoxIcon.Error);
                else
                    MessageBox.Show("Lỗi SQL:\n" + ex.Message,
                        "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Đã xảy ra lỗi:\n" + ex.Message,
                    "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnBoQua_Click(object sender, EventArgs e)
        {
            if (action == "edit" || action == "delete")
            {
                btnThem.Enabled = false;
                btnLuu.Enabled = false;
                btnSua.Enabled = true;
                btnXoa.Enabled = true;
                btnBoQua.Enabled = true;
                action = "cell_click";
            }
            else
            {
                reset();
            }
        }

        private void dgvNhanVien_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= dgvNhanVien.Rows.Count || dgvNhanVien.Rows[e.RowIndex].IsNewRow) return;
            try
            {
                txtMa.Enabled = false;

                btnSua.Enabled = true;
                btnXoa.Enabled = true;
                btnBoQua.Enabled = true;
                btnThem.Enabled = false;
                btnLuu.Enabled = false;
                action = "cell_click";

                var row = dgvNhanVien.Rows[e.RowIndex];
                txtMa.Text = row.Cells["MaNV"].Value?.ToString();
                txtTen.Text = row.Cells["TenNV"].Value?.ToString();
                object maCvObj = row.Cells["MaCV"].Value;
                if (maCvObj != null && maCvObj != DBNull.Value)
                    cboChucVu.SelectedValue = maCvObj.ToString();
                else
                    cboChucVu.SelectedIndex = -1;
                string gt = row.Cells["GioiTinh"].Value?.ToString();
                radNam.Checked = gt == "Nam";
                radNu.Checked = gt == "Nữ";
                object ngaySinhObj = row.Cells["NgaySinh"].Value;
                dtpNgaySinh.Value = (ngaySinhObj != null && ngaySinhObj != DBNull.Value)
                    ? Convert.ToDateTime(ngaySinhObj)
                    : DateTime.Today.AddYears(-18);
                txtDienThoai.Text = row.Cells["DienThoai"].Value?.ToString();
                txtDiaChi.Text = row.Cells["DiaChi"].Value?.ToString();
                txtMK.Text = "";
                var trangThaiValue = row.Cells["TrangThai"].Value;
                TrangThai_HienTai = (trangThaiValue != null && trangThaiValue != DBNull.Value) ? Convert.ToInt32(trangThaiValue) : 1;
                radHD.Checked = (TrangThai_HienTai == 1);
                radKHD.Checked = (TrangThai_HienTai == 0);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi hiển thị dữ liệu:\n" + ex.Message,
                    "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnDong_Click(object sender, EventArgs e)
        {
            DialogResult r = MessageBox.Show("Bạn có chắc muốn thoát không?",
                "Xác nhận", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
            if (r == DialogResult.Yes)
            {
                this.Close();
            }
        }
    }
}
