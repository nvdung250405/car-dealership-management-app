using BTLQuanLyBanOTo.Classes;
using BTLQuanLyBanOTo.DanhMuc;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Reflection;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace BTLQuanLyBanOTo.NghiepVu
{
    public partial class frmNhapHang : Form
    {
        public frmNhapHang()
        {
            InitializeComponent();
        }

        private DataProcesser dt;
        private DataTable tblChiTietDonHang;
        private string action = "";
        private bool isLoadingForm = false;

        private void frmNhapHang_Load(object sender, EventArgs e)
        {
            dt = new DataProcesser();

            LoadAllCBO();
            LoadDGV();
            reset();
        }

        public void LoadDGV()
        {
            tblChiTietDonHang = new DataTable();

            tblChiTietDonHang.Columns.Add("MaHang", typeof(string));
            tblChiTietDonHang.Columns.Add("TenHang", typeof(string));
            tblChiTietDonHang.Columns.Add("SoLuong", typeof(int));
            tblChiTietDonHang.Columns.Add("DonGia", typeof(decimal));
            tblChiTietDonHang.Columns.Add("GiamGia", typeof(decimal));
            tblChiTietDonHang.Columns.Add("ThanhTien", typeof(decimal));

            dgvGioHang.DataSource = tblChiTietDonHang;

            dgvGioHang.AllowUserToAddRows = false;
            dgvGioHang.ReadOnly = true;
            dgvGioHang.SelectionMode = DataGridViewSelectionMode.FullRowSelect;

            dgvGioHang.Columns["MaHang"].HeaderText = "Mã hàng";
            dgvGioHang.Columns["TenHang"].HeaderText = "Tên hàng";
            dgvGioHang.Columns["SoLuong"].HeaderText = "Số lượng";
            dgvGioHang.Columns["DonGia"].HeaderText = "Đơn giá";
            dgvGioHang.Columns["GiamGia"].HeaderText = "Giảm giá (%)";
            dgvGioHang.Columns["ThanhTien"].HeaderText = "Thành tiền";
            dgvGioHang.Columns["DonGia"].DefaultCellStyle.Format = "N2";
            dgvGioHang.Columns["GiamGia"].DefaultCellStyle.Format = "N2";
            dgvGioHang.Columns["ThanhTien"].DefaultCellStyle.Format = "N2";
            dgvGioHang.Columns["TenHang"].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
        }

        public void LoadCBO(ComboBox cbo, string sql, string displayMember, string valueMember)
        {
            NghiepVuHelper.LoadComboBox(dt, cbo, sql, displayMember, valueMember);
        }

        public void LoadCBOTimKiem()
        {
            string sqlTim = "SELECT SoHDN FROM HoaDonNhap ORDER BY SoHDN DESC";
            LoadCBO(cboTimKiem, sqlTim, "SoHDN", "SoHDN");
        }

        public void LoadAllCBO()
        {
            LoadNhaCungCapCBO();
            LoadSanPhamCBO();
            LoadCBOTimKiem();
        }

        private void LoadNhaCungCapCBO()
        {
            LoadCBO(cboMaNCC, "SELECT MaNCC, TenNCC FROM NhaCungCap WHERE TrangThai = 1", "MaNCC", "MaNCC");
        }

        private void LoadSanPhamCBO(bool includeCartItemsForEdit = false)
        {
            if (includeCartItemsForEdit && tblChiTietDonHang != null && tblChiTietDonHang.Rows.Count > 0)
            {
                var paramList = new List<SqlParameter>();
                var inPlaceholders = new List<string>();
                int index = 0;
                foreach (DataRow row in tblChiTietDonHang.Rows)
                {
                    string paramName = "@cartMa" + index++;
                    inPlaceholders.Add(paramName);
                    paramList.Add(new SqlParameter(paramName, row["MaHang"].ToString()));
                }

                string sql = $@"SELECT MaHang, TenHang FROM DanhMucHang
                                WHERE TrangThai = 1 OR MaHang IN ({string.Join(", ", inPlaceholders)})";
                DataTable tbl = dt.ExecuteQuery(sql, paramList.ToArray());
                cboMaSP.DisplayMember = "MaHang";
                cboMaSP.ValueMember = "MaHang";
                cboMaSP.DataSource = tbl;
                cboMaSP.SelectedIndex = -1;
                return;
            }

            LoadCBO(cboMaSP, "SELECT MaHang, TenHang FROM DanhMucHang WHERE TrangThai = 1", "MaHang", "MaHang");
        }

        public void resetGrbTTC()
        {
            bool previousLoading = isLoadingForm;
            isLoadingForm = true;
            try
            {
                txtMa.Text = "";
                dtpNgayNhap.Enabled = true;
                dtpNgayNhap.Value = DateTime.Now;

                cboMaNV.DataSource = null;
                cboMaNV.Items.Clear();
                cboMaNV.Items.Add(frmMain.MaNV_DangNhap ?? "");
                cboMaNV.SelectedIndex = 0;
                cboMaNV.Enabled = false;

                txtTenNV.Text = frmMain.TenNV_DangNhap ?? "";
                txtTenNV.Enabled = false;

                cboMaNCC.Enabled = true;
                cboMaNCC.Text = "";
                cboMaNCC.SelectedIndex = -1;
                txtTenNCC.Text = "";
                txtDiaChi.Text = "";
                txtDienThoai.Text = "";

                cboTimKiem.Text = "";
                cboTimKiem.SelectedIndex = -1;
            }
            finally
            {
                isLoadingForm = previousLoading;
            }
        }

        public void resetGrbCTMH()
        {
            bool previousLoading = isLoadingForm;
            isLoadingForm = true;
            try
            {
                cboMaSP.Text = "";
                cboMaSP.SelectedIndex = -1;
                txtTenSP.Text = "";
                txtDGN.Text = "0";
                txtSLT.Text = "0";
                numSLN.Value = 0;
                txtGG.Text = "0";
                txtTT.Text = NghiepVuHelper.FormatMoney(0m);
            }
            finally
            {
                isLoadingForm = previousLoading;
            }
        }

        public void resetDGV()
        {
            if (tblChiTietDonHang != null)
            {
                tblChiTietDonHang.Clear();
            }
            txtTongTien.Text = NghiepVuHelper.FormatMoney(0m);
        }

        public void resetBtn()
        {
            btnSua.Enabled = false;
            btnXoa.Enabled = false;
            btnLuu.Enabled = false;
            btnBoQua.Enabled = false;
            btnIn.Enabled = false;
            btnTimKiem.Enabled = false;
            btnThemSP.Enabled = false;
            btnSuaSP.Enabled = false;
            btnXoaSP.Enabled = false;

            btnThem.Enabled = true;
        }

        public void reset()
        {
            resetGrbTTC();
            resetGrbCTMH();
            resetBtn();
            resetDGV();
            action = "";
        }

        private void btnThem_Click(object sender, EventArgs e)
        {
            reset();
            LoadSanPhamCBO();
            txtMa.Text = TaoMaDonHang();

            btnThem.Enabled = false;
            btnSua.Enabled = false;
            btnXoa.Enabled = false;
            btnIn.Enabled = false;

            btnThemSP.Enabled = true;
            btnLuu.Enabled = true;
            btnBoQua.Enabled = true;

            action = "add";
        }

        private void btnSua_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtMa.Text))
            {
                MessageBox.Show("Vui lòng chọn hóa đơn cần sửa!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            action = "edit";
            LoadSanPhamCBO(includeCartItemsForEdit: true);

            txtMa.Enabled = false;
            btnXoa.Enabled = false;
            btnThem.Enabled = false;
            btnSua.Enabled = false;
            btnIn.Enabled = false;

            btnThemSP.Enabled = true;
            btnLuu.Enabled = true;
            btnBoQua.Enabled = true;
        }

        private void btnXoa_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(txtMa.Text))
            {
                MessageBox.Show("Vui lòng chọn hóa đơn cần xóa!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            action = "delete";
            txtMa.Enabled = false;
            btnSua.Enabled = false;
            btnXoa.Enabled = false;
            btnThem.Enabled = false;
            btnIn.Enabled = false;
            btnThemSP.Enabled = false;
            btnSuaSP.Enabled = false;
            btnXoaSP.Enabled = false;

            btnLuu.Enabled = true;
            btnBoQua.Enabled = true;
        }

        private string TaoMaDonHang()
        {
            return NghiepVuHelper.GenerateOrderCode(dt, "HoaDonNhap", "SoHDN", "HĐN_");
        }

        private void cboMaNCC_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (isLoadingForm || cboMaNCC.SelectedIndex == -1 || cboMaNCC.SelectedValue == null || cboMaNCC.SelectedValue is DataRowView)
            {
                return;
            }

            string sql = "SELECT TenNCC, DiaChi, DienThoai FROM NhaCungCap WHERE MaNCC = @ma";
            SqlParameter[] prms = new SqlParameter[]
            {
                new SqlParameter("@ma", cboMaNCC.SelectedValue.ToString())
            };
            DataTable tblNCC = dt.ExecuteQuery(sql, prms);

            if (tblNCC.Rows.Count > 0)
            {
                txtTenNCC.Text = tblNCC.Rows[0]["TenNCC"].ToString();
                txtDiaChi.Text = tblNCC.Rows[0]["DiaChi"].ToString();
                txtDienThoai.Text = tblNCC.Rows[0]["DienThoai"].ToString();
            }
        }

        private void cboMaSP_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (isLoadingForm || cboMaSP.SelectedIndex == -1 || cboMaSP.SelectedValue == null || cboMaSP.SelectedValue is DataRowView)
            {
                return;
            }

            string sql = "SELECT TenHang, DonGiaNhap, SoLuong FROM DanhMucHang WHERE MaHang = @ma";
            SqlParameter[] prms = new SqlParameter[]
            {
                new SqlParameter("@ma", cboMaSP.SelectedValue.ToString())
            };
            DataTable tblSP = dt.ExecuteQuery(sql, prms);

            if (tblSP.Rows.Count > 0)
            {
                txtTenSP.Text = tblSP.Rows[0]["TenHang"].ToString();
                object donGiaNhapValue = tblSP.Rows[0]["DonGiaNhap"];
                if (donGiaNhapValue != DBNull.Value)
                {
                    decimal donGiaNhap = Convert.ToDecimal(donGiaNhapValue);
                    txtDGN.Text = donGiaNhap.ToString("N2", CultureInfo.CurrentCulture);
                }
                else
                {
                    txtDGN.Text = "0";
                }
                txtSLT.Text = tblSP.Rows[0]["SoLuong"].ToString();
                TinhThanhTien();
            }
        }

        public void TinhThanhTien()
        {
            int soLuongNhap = (int)numSLN.Value;
            NghiepVuHelper.TryParseOptionalNonNegative(txtDGN.Text, out decimal donGia);

            decimal giamGia = 0m;
            if (NghiepVuHelper.TryParseOptionalNonNegative(txtGG.Text, out decimal parsedDiscount))
            {
                giamGia = parsedDiscount > 100m ? 100m : parsedDiscount;
            }

            decimal thanhTien = NghiepVuHelper.CalculateLineTotal(soLuongNhap, donGia, giamGia);
            txtTT.Text = NghiepVuHelper.FormatMoney(thanhTien);
        }

        public void TinhTongTien()
        {
            if (tblChiTietDonHang == null)
            {
                return;
            }

            decimal tongCong = NghiepVuHelper.CalculateOrderTotal(tblChiTietDonHang, 0m, 0m, out _, out _);
            txtTongTien.Text = NghiepVuHelper.FormatMoney(tongCong);
        }

        private void txtDGN_TextChanged(object sender, EventArgs e)
        {
            if (!isLoadingForm) TinhThanhTien();
        }

        private void numSLN_ValueChanged(object sender, EventArgs e)
        {
            if (!isLoadingForm) TinhThanhTien();
        }

        private void txtGG_TextChanged(object sender, EventArgs e)
        {
            if (!isLoadingForm) TinhThanhTien();
        }

        private bool TryValidateLineInput(out string maHang, out string tenHang, out int soLuongNhap, out decimal donGia, out decimal giamGia, out decimal thanhTien)
        {
            maHang = "";
            tenHang = "";
            soLuongNhap = 0;
            donGia = 0m;
            giamGia = 0m;
            thanhTien = 0m;

            if (cboMaSP.SelectedIndex == -1 || cboMaSP.SelectedValue == null)
            {
                MessageBox.Show("Bạn chưa chọn sản phẩm!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            if (numSLN.Value <= 0)
            {
                MessageBox.Show("Số lượng nhập phải lớn hơn 0!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                numSLN.Focus();
                return false;
            }

            if (!NghiepVuHelper.TryParseOptionalNonNegative(txtDGN.Text, out donGia))
            {
                MessageBox.Show("Đơn giá nhập không hợp lệ!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            if (!NghiepVuHelper.TryParseOptionalNonNegative(txtGG.Text, out giamGia) || giamGia > 100m)
            {
                MessageBox.Show("Giảm giá (%) phải nằm trong khoảng từ 0 đến 100!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                txtGG.Focus();
                return false;
            }

            maHang = cboMaSP.SelectedValue.ToString();
            tenHang = txtTenSP.Text;
            soLuongNhap = (int)numSLN.Value;
            thanhTien = NghiepVuHelper.CalculateLineTotal(soLuongNhap, donGia, giamGia);
            return true;
        }

        private void btnThemSP_Click(object sender, EventArgs e)
        {
            if (!TryValidateLineInput(out string maHang, out string tenHang, out int soLuongNhap, out decimal donGia, out decimal giamGia, out decimal thanhTien))
            {
                return;
            }

            foreach (DataRow row in tblChiTietDonHang.Rows)
            {
                if (string.Equals(row["MaHang"].ToString(), maHang, StringComparison.OrdinalIgnoreCase))
                {
                    MessageBox.Show("Sản phẩm này đã có trong giỏ hàng!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }

            tblChiTietDonHang.Rows.Add(maHang, tenHang, soLuongNhap, donGia, giamGia, thanhTien);
            MessageBox.Show("Đã thêm sản phẩm vào giỏ!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
            TinhTongTien();
            resetGrbCTMH();
            btnSuaSP.Enabled = false;
            btnXoaSP.Enabled = false;
        }

        private void btnSuaSP_Click(object sender, EventArgs e)
        {
            if (dgvGioHang.CurrentRow == null || dgvGioHang.CurrentRow.Index < 0 || dgvGioHang.CurrentRow.IsNewRow)
            {
                MessageBox.Show("Vui lòng chọn sản phẩm trong giỏ hàng cần sửa!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (!TryValidateLineInput(out string maHang, out string tenHang, out int soLuongNhap, out decimal donGia, out decimal giamGia, out decimal thanhTien))
            {
                return;
            }

            int rowIndex = dgvGioHang.CurrentRow.Index;
            for (int i = 0; i < tblChiTietDonHang.Rows.Count; i++)
            {
                if (i != rowIndex && string.Equals(tblChiTietDonHang.Rows[i]["MaHang"].ToString(), maHang, StringComparison.OrdinalIgnoreCase))
                {
                    MessageBox.Show("Sản phẩm này đã tồn tại ở dòng khác trong giỏ hàng!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
            }

            DataRow row = tblChiTietDonHang.Rows[rowIndex];
            row["MaHang"] = maHang;
            row["TenHang"] = tenHang;
            row["SoLuong"] = soLuongNhap;
            row["DonGia"] = donGia;
            row["GiamGia"] = giamGia;
            row["ThanhTien"] = thanhTien;

            MessageBox.Show("Đã cập nhật sản phẩm trong giỏ hàng!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
            TinhTongTien();
            resetGrbCTMH();
            btnSuaSP.Enabled = false;
            btnXoaSP.Enabled = false;
        }

        private void dgvGioHang_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0 || e.RowIndex >= tblChiTietDonHang.Rows.Count) return;

            var row = dgvGioHang.Rows[e.RowIndex];
            if (row.IsNewRow || row.Cells["MaHang"].Value == null || string.IsNullOrWhiteSpace(row.Cells["MaHang"].Value.ToString()))
            {
                return;
            }

            if (action == "add" || action == "edit")
            {
                string maHang = row.Cells["MaHang"].Value.ToString();
                cboMaSP.SelectedValue = maHang;

                decimal donGia = Convert.ToDecimal(row.Cells["DonGia"].Value);
                txtDGN.Text = donGia.ToString("N2", CultureInfo.CurrentCulture);

                decimal soLuong = Convert.ToDecimal(row.Cells["SoLuong"].Value);
                numSLN.Value = Math.Min(numSLN.Maximum, Math.Max(numSLN.Minimum, soLuong));

                decimal giamGia = Convert.ToDecimal(row.Cells["GiamGia"].Value);
                txtGG.Text = giamGia.ToString("0.##", CultureInfo.CurrentCulture);

                TinhThanhTien();
                btnSuaSP.Enabled = true;
                btnXoaSP.Enabled = true;
            }
        }

        private void btnXoaSP_Click(object sender, EventArgs e)
        {
            if (dgvGioHang.CurrentRow == null || dgvGioHang.CurrentRow.Index < 0 || dgvGioHang.CurrentRow.IsNewRow)
            {
                MessageBox.Show("Vui lòng chọn sản phẩm cần xóa khỏi giỏ hàng!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string tenSP_dangChon = dgvGioHang.CurrentRow.Cells["TenHang"].Value?.ToString() ?? "";

            DialogResult r = MessageBox.Show(
                "Bạn có chắc muốn xóa sản phẩm '" + tenSP_dangChon + "' khỏi giỏ hàng không?",
                "Xác nhận",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question
            );

            if (r == DialogResult.Yes)
            {
                try
                {
                    int rowIndex = dgvGioHang.CurrentRow.Index;
                    tblChiTietDonHang.Rows.RemoveAt(rowIndex);

                    MessageBox.Show("Đã xóa sản phẩm khỏi giỏ hàng.", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    TinhTongTien();
                    resetGrbCTMH();
                    btnSuaSP.Enabled = false;
                    btnXoaSP.Enabled = false;
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Lỗi khi xóa khỏi giỏ: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void btnLuu_Click(object sender, EventArgs e)
        {
            if (action != "add" && action != "edit" && action != "delete")
            {
                return;
            }

            if (string.IsNullOrWhiteSpace(txtMa.Text))
            {
                MessageBox.Show("Không xác định được mã hóa đơn nhập!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            decimal tongTien = 0m;
            DateTime ngayNhap = dtpNgayNhap.Value;

            if (action == "add" || action == "edit")
            {
                if (cboMaNCC.SelectedIndex == -1 || cboMaNCC.SelectedValue == null)
                {
                    MessageBox.Show("Vui lòng chọn Nhà cung cấp!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (action == "add" && ngayNhap.Date < DateTime.Now.Date)
                {
                    MessageBox.Show("Thời gian nhập phải bằng hoặc ở sau thời gian hiện tại!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (tblChiTietDonHang.Rows.Count == 0)
                {
                    MessageBox.Show("Hóa đơn phải có ít nhất một sản phẩm!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                tongTien = NghiepVuHelper.CalculateOrderTotal(tblChiTietDonHang, 0m, 0m, out _, out _);
                txtTongTien.Text = NghiepVuHelper.FormatMoney(tongTien);
            }

            string connStr = DataProcesser.ConnectionString;
            using (SqlConnection conn = new SqlConnection(connStr))
            {
                conn.Open();
                using (SqlTransaction transaction = conn.BeginTransaction())
                {
                    try
                    {
                        string savedAction = action;
                        if (savedAction == "add" || savedAction == "edit")
                        {
                            if (savedAction == "edit")
                            {
                                HoanTraNCCVaXoaChiTietCu(conn, transaction);
                            }

                            string sqlDonHang = (savedAction == "add")
                                ? @"INSERT INTO HoaDonNhap(SoHDN, MaNV, MaNCC, NgayNhap, TongTien, TrangThai)
                                    VALUES(@soHDN, @maNV, @maNCC, @ngayNhap, @tongTien, @trangThai)"
                                : @"UPDATE HoaDonNhap
                                    SET MaNV = @maNV, MaNCC = @maNCC, NgayNhap = @ngayNhap,
                                        TongTien = @tongTien, TrangThai = @trangThai
                                    WHERE SoHDN = @soHDN";

                            using (SqlCommand cmdDonHang = new SqlCommand(sqlDonHang, conn, transaction))
                            {
                                cmdDonHang.Parameters.AddWithValue("@soHDN", txtMa.Text.Trim());
                                cmdDonHang.Parameters.AddWithValue("@maNV", frmMain.MaNV_DangNhap ?? "");
                                cmdDonHang.Parameters.AddWithValue("@maNCC", cboMaNCC.SelectedValue);
                                cmdDonHang.Parameters.AddWithValue("@ngayNhap", ngayNhap);
                                cmdDonHang.Parameters.AddWithValue("@tongTien", tongTien);
                                cmdDonHang.Parameters.AddWithValue("@trangThai", 0);
                                cmdDonHang.ExecuteNonQuery();
                            }

                            LuuChiTietVaCapNhatKho(conn, transaction);
                            transaction.Commit();

                            MessageBox.Show((savedAction == "add" ? "Thêm" : "Sửa") + " hóa đơn thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);

                            LoadSanPhamCBO();
                            LoadCBOTimKiem();

                            btnIn.Enabled = true;
                            btnLuu.Enabled = false;
                            btnThemSP.Enabled = false;
                            btnSuaSP.Enabled = false;
                            btnXoaSP.Enabled = false;
                            btnThem.Enabled = true;
                            btnSua.Enabled = true;
                            btnXoa.Enabled = true;
                            btnBoQua.Enabled = true;
                            action = "search";
                        }
                        else if (savedAction == "delete")
                        {
                            HoanTraNCCVaXoaChiTietCu(conn, transaction);

                            string sqlDeleteDonHang = "DELETE FROM HoaDonNhap WHERE SoHDN = @soHDN";
                            using (SqlCommand cmdDeleteDonHang = new SqlCommand(sqlDeleteDonHang, conn, transaction))
                            {
                                cmdDeleteDonHang.Parameters.AddWithValue("@soHDN", txtMa.Text.Trim());
                                cmdDeleteDonHang.ExecuteNonQuery();
                            }

                            transaction.Commit();
                            MessageBox.Show("Xóa hóa đơn thành công!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);

                            reset();
                            LoadSanPhamCBO();
                            LoadCBOTimKiem();
                        }
                    }
                    catch (Exception ex)
                    {
                        try { transaction.Rollback(); } catch { }
                        MessageBox.Show("Lưu hóa đơn thất bại! Lỗi: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
            resetGrbCTMH();
        }

        private void LuuChiTietVaCapNhatKho(SqlConnection conn, SqlTransaction transaction)
        {
            foreach (DataRow row in tblChiTietDonHang.Rows)
            {
                string sqlChiTiet = @"INSERT INTO ChiTietHoaDonNhap(SoHDN, MaHang, SoLuong, DonGia, GiamGia, ThanhTien)
                                      VALUES(@soHDN, @maHang, @soLuong, @donGia, @giamGia, @thanhTien)";

                using (SqlCommand cmdChiTiet = new SqlCommand(sqlChiTiet, conn, transaction))
                {
                    cmdChiTiet.Parameters.AddWithValue("@soHDN", txtMa.Text.Trim());
                    cmdChiTiet.Parameters.AddWithValue("@maHang", row["MaHang"]);
                    cmdChiTiet.Parameters.AddWithValue("@soLuong", row["SoLuong"]);
                    cmdChiTiet.Parameters.AddWithValue("@donGia", row["DonGia"]);
                    cmdChiTiet.Parameters.AddWithValue("@giamGia", Convert.ToDouble(row["GiamGia"]));
                    cmdChiTiet.Parameters.AddWithValue("@thanhTien", row["ThanhTien"]);
                    cmdChiTiet.ExecuteNonQuery();
                }

                string sqlCapNhatKho = @"UPDATE DanhMucHang SET SoLuong = SoLuong + @soLuongNhap WHERE MaHang = @maHang";

                using (SqlCommand cmdCapNhatKho = new SqlCommand(sqlCapNhatKho, conn, transaction))
                {
                    cmdCapNhatKho.Parameters.AddWithValue("@soLuongNhap", row["SoLuong"]);
                    cmdCapNhatKho.Parameters.AddWithValue("@maHang", row["MaHang"]);
                    cmdCapNhatKho.ExecuteNonQuery();
                }
            }
        }

        private void HoanTraNCCVaXoaChiTietCu(SqlConnection conn, SqlTransaction transaction)
        {
            NghiepVuHelper.ReverseDetailsAndRestoreStock(
                conn,
                transaction,
                "ChiTietHoaDonNhap",
                "SoHDN",
                txtMa.Text.Trim(),
                addBackToStock: false);
        }

        private void btnIn_Click(object sender, EventArgs e)
        {
            if (tblChiTietDonHang.Rows.Count == 0)
            {
                MessageBox.Show("Không có dữ liệu để xuất hóa đơn!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            SaveFileDialog sfd = new SaveFileDialog
            {
                Filter = "Excel Workbook|*.xlsx",
                Title = "Xuất hóa đơn nhập hàng ra Excel",
                FileName = "HoaDonNhap_" + txtMa.Text + "_" + DateTime.Now.ToString("yyyyMMdd_HHmm") + ".xlsx"
            };

            if (sfd.ShowDialog() != DialogResult.OK) return;

            NghiepVuHelper.TryParseMoney(txtTongTien.Text, out decimal tongCong);

            Excel.Application exApp = null;
            Excel.Workbooks exBooks = null;
            Excel.Workbook exBook = null;
            Excel.Sheets exSheets = null;
            Excel.Worksheet exSheet = null;
            var extraComObjects = new List<object>();
            bool exportSucceeded = false;

            try
            {
                exApp = new Excel.Application();
                exApp.Visible = false;
                exApp.DisplayAlerts = false;
                exBooks = exApp.Workbooks;
                exBook = exBooks.Add(Missing.Value);
                exSheets = exBook.Worksheets;
                exSheet = (Excel.Worksheet)exSheets.get_Item(1);
                exSheet.Name = "Hóa Đơn Nhập Hàng";

                NghiepVuHelper.StyleRange(exSheet, "A1:F1", merge: true, value: "HÓA ĐƠN NHẬP Ô TÔ", bold: true, fontSize: 16, horizontalAlignment: Excel.XlHAlign.xlHAlignCenter);

                NghiepVuHelper.SetCellValue(exSheet, "A3", "Mã HĐ:");
                NghiepVuHelper.SetCellValue(exSheet, "B3", txtMa.Text);
                NghiepVuHelper.SetCellValue(exSheet, "A4", "Ngày nhập:");
                NghiepVuHelper.SetCellValue(exSheet, "B4", dtpNgayNhap.Value.ToString("dd/MM/yyyy"));

                NghiepVuHelper.SetCellValue(exSheet, "A6", "Nhà cung cấp:");
                NghiepVuHelper.SetCellValue(exSheet, "B6", txtTenNCC.Text);
                NghiepVuHelper.SetCellValue(exSheet, "A7", "Địa chỉ:");
                NghiepVuHelper.SetCellValue(exSheet, "B7", txtDiaChi.Text);
                NghiepVuHelper.SetCellValue(exSheet, "A8", "Điện thoại:");
                NghiepVuHelper.SetCellValue(exSheet, "B8", txtDienThoai.Text);

                NghiepVuHelper.SetCellValue(exSheet, "D6", "Nhân viên:");
                NghiepVuHelper.SetCellValue(exSheet, "E6", txtTenNV.Text);

                NghiepVuHelper.SetCellValue(exSheet, "A10", "STT");
                NghiepVuHelper.SetCellValue(exSheet, "B10", "Tên hàng");
                NghiepVuHelper.SetCellValue(exSheet, "C10", "Số lượng");
                NghiepVuHelper.SetCellValue(exSheet, "D10", "Đơn giá");
                NghiepVuHelper.SetCellValue(exSheet, "E10", "Giảm giá (%)");
                NghiepVuHelper.SetCellValue(exSheet, "F10", "Thành tiền");
                NghiepVuHelper.StyleRange(exSheet, "A10:F10", bold: true, horizontalAlignment: Excel.XlHAlign.xlHAlignCenter);

                int startRow = 11;
                for (int i = 0; i < tblChiTietDonHang.Rows.Count; i++)
                {
                    DataRow row = tblChiTietDonHang.Rows[i];
                    int currentRow = startRow + i;
                    NghiepVuHelper.SetCellValue(exSheet, "A" + currentRow, i + 1);
                    NghiepVuHelper.SetCellValue(exSheet, "B" + currentRow, row["TenHang"]);
                    NghiepVuHelper.SetCellValue(exSheet, "C" + currentRow, row["SoLuong"]);
                    NghiepVuHelper.SetCellValue(exSheet, "D" + currentRow, row["DonGia"]);
                    NghiepVuHelper.SetCellValue(exSheet, "E" + currentRow, row["GiamGia"]);
                    NghiepVuHelper.SetCellValue(exSheet, "F" + currentRow, row["ThanhTien"]);
                }

                int lastDataRow = startRow + tblChiTietDonHang.Rows.Count - 1;
                int totalRow = lastDataRow + 2;

                NghiepVuHelper.SetNumberFormat(exSheet, "D" + startRow + ":D" + lastDataRow, "#,##0.00");
                NghiepVuHelper.SetNumberFormat(exSheet, "F" + startRow + ":F" + lastDataRow, "#,##0.00");

                NghiepVuHelper.SetCellValue(exSheet, "E" + totalRow, "Tổng tiền hàng:");
                NghiepVuHelper.SetFormula(exSheet, "F" + totalRow, "=SUM(F" + startRow + ":F" + lastDataRow + ")", "#,##0.00");

                NghiepVuHelper.SetCellValue(exSheet, "E" + (totalRow + 1), "TỔNG CỘNG:");
                NghiepVuHelper.SetCellValue(exSheet, "F" + (totalRow + 1), tongCong);
                NghiepVuHelper.SetNumberFormat(exSheet, "F" + (totalRow + 1), "#,##0.00");
                NghiepVuHelper.StyleRange(exSheet, "E" + (totalRow + 1) + ":F" + (totalRow + 1), bold: true);

                NghiepVuHelper.AutoFitAndBorder(exSheet, "A:F", "A10:F" + lastDataRow);

                exBook.SaveAs(sfd.FileName);
                exportSucceeded = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi xuất Excel: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                extraComObjects.Add(exSheets);
                extraComObjects.Add(exBooks);
                NghiepVuHelper.CleanupExcel(exApp, exBook, exSheet, extraComObjects.ToArray());
                exSheet = null;
                exSheets = null;
                exBook = null;
                exBooks = null;
                exApp = null;
            }

            if (exportSucceeded)
            {
                string sqlUpdateStatus = "UPDATE HoaDonNhap SET TrangThai = 1 WHERE SoHDN = @ma";
                dt.ExecuteNonQuery(sqlUpdateStatus, new SqlParameter[] { new SqlParameter("@ma", txtMa.Text.Trim()) });

                btnSua.Enabled = false;
                btnXoa.Enabled = false;
                btnThemSP.Enabled = false;
                btnSuaSP.Enabled = false;
                btnXoaSP.Enabled = false;
                btnLuu.Enabled = false;
                btnThem.Enabled = true;
                btnBoQua.Enabled = true;
                action = "search";

                MessageBox.Show("Đã xuất hóa đơn ra Excel thành công!\n" + System.IO.Path.GetFileName(sfd.FileName), "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private void cboTimKiem_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (isLoadingForm) return;
            btnTimKiem.Enabled = (cboTimKiem.SelectedIndex != -1 && cboTimKiem.SelectedValue != null && !(cboTimKiem.SelectedValue is DataRowView));
        }

        private void btnTimKiem_Click(object sender, EventArgs e)
        {
            if (cboTimKiem.SelectedIndex == -1 || cboTimKiem.SelectedValue == null || cboTimKiem.SelectedValue is DataRowView)
            {
                MessageBox.Show("Vui lòng chọn mã hóa đơn nhập cần tìm!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string soHDNCanTim = cboTimKiem.SelectedValue.ToString();
            LoadOrderByCode(soHDNCanTim);
        }

        private void LoadOrderByCode(string soHDNCanTim)
        {
            resetGrbTTC();
            resetGrbCTMH();
            resetDGV();

            bool previousLoading = isLoadingForm;
            isLoadingForm = true;
            try
            {
                string sqlDonHang = @"
                    SELECT dh.*, nv.TenNV, ncc.TenNCC, ncc.DiaChi, ncc.DienThoai
                    FROM HoaDonNhap dh
                    JOIN NhanVien nv ON dh.MaNV = nv.MaNV
                    JOIN NhaCungCap ncc ON ncc.MaNCC = dh.MaNCC
                    WHERE dh.SoHDN = @ma";

                DataTable tblDonHang = dt.ExecuteQuery(sqlDonHang, new SqlParameter[] { new SqlParameter("@ma", soHDNCanTim) });

                int trangThai = 0;
                decimal tongTienDb = 0m;

                if (tblDonHang.Rows.Count > 0)
                {
                    DataRow rowDH = tblDonHang.Rows[0];

                    txtMa.Text = rowDH["SoHDN"].ToString();
                    dtpNgayNhap.Value = (DateTime)rowDH["NgayNhap"];
                    cboMaNV.Items.Clear();
                    cboMaNV.Items.Add(rowDH["MaNV"].ToString());
                    cboMaNV.SelectedIndex = 0;
                    txtTenNV.Text = rowDH["TenNV"].ToString();
                    cboMaNCC.SelectedValue = rowDH["MaNCC"].ToString();
                    txtTenNCC.Text = rowDH["TenNCC"].ToString();
                    txtDiaChi.Text = rowDH["DiaChi"].ToString();
                    txtDienThoai.Text = rowDH["DienThoai"].ToString();

                    tongTienDb = Convert.ToDecimal(rowDH["TongTien"]);
                    trangThai = Convert.ToInt32(rowDH["TrangThai"]);
                }
                else
                {
                    MessageBox.Show("Không tìm thấy thông tin đơn hàng!", "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    reset();
                    return;
                }

                string sqlChiTiet = @"
                    SELECT ct.MaHang, dm.TenHang, ct.SoLuong, ct.DonGia, ct.GiamGia, ct.ThanhTien
                    FROM ChiTietHoaDonNhap AS ct
                    JOIN DanhMucHang AS dm ON ct.MaHang = dm.MaHang
                    WHERE ct.SoHDN = @ma";

                DataTable tblChiTiet = dt.ExecuteQuery(sqlChiTiet, new SqlParameter[] { new SqlParameter("@ma", soHDNCanTim) });

                foreach (DataRow rowCT in tblChiTiet.Rows)
                {
                    tblChiTietDonHang.Rows.Add(
                        rowCT["MaHang"],
                        rowCT["TenHang"],
                        rowCT["SoLuong"],
                        rowCT["DonGia"],
                        rowCT["GiamGia"],
                        rowCT["ThanhTien"]
                    );
                }

                txtTongTien.Text = NghiepVuHelper.FormatMoney(tongTienDb);

                if (trangThai == 0)
                {
                    btnSua.Enabled = true;
                    btnXoa.Enabled = true;
                }
                else
                {
                    btnSua.Enabled = false;
                    btnXoa.Enabled = false;
                }

                btnBoQua.Enabled = true;
                btnIn.Enabled = true;
                cboTimKiem.Enabled = true;

                btnThem.Enabled = false;
                btnLuu.Enabled = false;
                btnThemSP.Enabled = false;
                btnSuaSP.Enabled = false;
                btnXoaSP.Enabled = false;

                action = "search";
            }
            catch (Exception ex)
            {
                MessageBox.Show("Đã xảy ra lỗi khi tải đơn hàng: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
                reset();
            }
            finally
            {
                isLoadingForm = previousLoading;
            }
        }

        private void btnDong_Click(object sender, EventArgs e)
        {
            DialogResult r = MessageBox.Show(
                "Bạn có chắc muốn thoát không?",
                "Xác nhận",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Warning
            );
            if (r == DialogResult.Yes)
            {
                this.Close();
            }
        }

        private void btnBoQua_Click(object sender, EventArgs e)
        {
            if (action == "edit" || action == "delete")
            {
                if (!string.IsNullOrWhiteSpace(txtMa.Text))
                {
                    LoadOrderByCode(txtMa.Text.Trim());
                }
                else
                {
                    reset();
                }
            }
            else if (action == "search" || action == "add")
            {
                reset();
            }
        }

        private void txtDienThoai_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                KiemTraNCCTheoSDT();
            }
        }

        private void KiemTraNCCTheoSDT()
        {
            string sdt = txtDienThoai.Text.Trim();
            if (string.IsNullOrEmpty(sdt))
            {
                MessageBox.Show("Vui lòng nhập số điện thoại nhà cung cấp!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (TryPopulateActiveSupplierByPhone(sdt))
            {
                MessageBox.Show("Đã tìm thấy thông tin nhà cung cấp!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            DialogResult result = MessageBox.Show(
                "Số điện thoại này chưa có trong hệ thống (hoặc đang ngừng hoạt động). Bạn có muốn thêm nhà cung cấp mới không?",
                "Nhà cung cấp mới",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question
            );

            if (result == DialogResult.Yes)
            {
                using (frmNhaCungCap f = new frmNhaCungCap())
                {
                    f.IsFromNCC = true;
                    f.DT_BanHang = sdt;
                    f.ShowDialog();
                }

                LoadNhaCungCapCBO();
                TryPopulateActiveSupplierByPhone(sdt);
            }
        }

        private bool TryPopulateActiveSupplierByPhone(string sdt)
        {
            string sql = "SELECT MaNCC, TenNCC, DiaChi, DienThoai FROM NhaCungCap WHERE DienThoai = @dt AND TrangThai = 1";
            DataTable tbl = dt.ExecuteQuery(sql, new SqlParameter[] { new SqlParameter("@dt", sdt) });
            if (tbl.Rows.Count == 0)
            {
                return false;
            }

            DataRow row = tbl.Rows[0];
            bool previousLoading = isLoadingForm;
            isLoadingForm = true;
            try
            {
                cboMaNCC.SelectedValue = row["MaNCC"].ToString();
                txtTenNCC.Text = row["TenNCC"].ToString();
                txtDiaChi.Text = row["DiaChi"].ToString();
                txtDienThoai.Text = row["DienThoai"].ToString();
            }
            finally
            {
                isLoadingForm = previousLoading;
            }
            return true;
        }
    }
}
