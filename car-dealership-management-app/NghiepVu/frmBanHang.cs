using BTLQuanLyBanOTo.Classes;
using BTLQuanLyBanOTo.DanhMuc;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace BTLQuanLyBanOTo.NghiepVu
{
    public partial class frmBanHang : Form
    {
        public frmBanHang()
        {
            InitializeComponent();
        }

        private DataProcesser dt;
        private DataTable tblChiTietDonHang;
        private string action = "";
        private bool isLoadingForm = false;
        private readonly Dictionary<string, int> originalQuantities = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

        private void frmBanHang_Load(object sender, EventArgs e)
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

        public void LoadAllCBO()
        {
            LoadKhachHangCBO();
            LoadSanPhamCBO();
            LoadCBOTimKiem();
        }

        private void LoadKhachHangCBO()
        {
            LoadCBO(cboMaKH, "SELECT MaKhach, TenKhach FROM KhachHang WHERE TrangThai = 1", "MaKhach", "MaKhach");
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
                                WHERE TrangThai = 1 AND (SoLuong > 0 OR MaHang IN ({string.Join(", ", inPlaceholders)}))";
                DataTable tbl = dt.ExecuteQuery(sql, paramList.ToArray());
                cboMaSP.DisplayMember = "MaHang";
                cboMaSP.ValueMember = "MaHang";
                cboMaSP.DataSource = tbl;
                cboMaSP.SelectedIndex = -1;
                return;
            }

            LoadCBO(cboMaSP, "SELECT MaHang, TenHang FROM DanhMucHang WHERE SoLuong > 0 AND TrangThai = 1", "MaHang", "MaHang");
        }

        public void LoadCBOTimKiem()
        {
            string sqlTim = "SELECT SoDDH FROM DonDatHang ORDER BY SoDDH DESC";
            LoadCBO(cboTimKiem, sqlTim, "SoDDH", "SoDDH");
        }

        public void resetGrbTTC()
        {
            bool previousLoading = isLoadingForm;
            isLoadingForm = true;
            try
            {
                txtMa.Text = "";
                dtpNgayDat.Enabled = true;
                dtpNgayDat.Value = DateTime.Now;
                dtpNgayGiao.Enabled = true;
                dtpNgayGiao.Value = DateTime.Now;
                txtThue.Enabled = true;
                txtThue.Text = "0";

                cboMaNV.DataSource = null;
                cboMaNV.Items.Clear();
                cboMaNV.Items.Add(frmMain.MaNV_DangNhap ?? "");
                cboMaNV.SelectedIndex = 0;
                cboMaNV.Enabled = false;

                txtTenNV.Text = frmMain.TenNV_DangNhap ?? "";
                txtTenNV.Enabled = false;

                cboMaKH.Enabled = true;
                cboMaKH.Text = "";
                cboMaKH.SelectedIndex = -1;
                txtTenKH.Text = "";
                txtDiaChi.Text = "";
                txtDienThoai.Text = "";
                txtDatCoc.Enabled = true;
                txtDatCoc.Text = "0";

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
                txtDG.Text = "0";
                txtSLT.Text = "0";
                numSLB.Value = 0;
                txtGG.Text = "0";
                txtTT.Text = NghiepVuHelper.FormatMoney(0m);
            }
            finally
            {
                isLoadingForm = previousLoading;
            }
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

        public void resetDGV()
        {
            if (tblChiTietDonHang != null)
            {
                tblChiTietDonHang.Clear();
            }
            originalQuantities.Clear();
            txtTongTien.Text = NghiepVuHelper.FormatMoney(0m);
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
            return NghiepVuHelper.GenerateOrderCode(dt, "DonDatHang", "SoDDH", "HĐB_");
        }

        private void cboMaKH_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (isLoadingForm || cboMaKH.SelectedIndex == -1 || cboMaKH.SelectedValue == null || cboMaKH.SelectedValue is DataRowView)
            {
                return;
            }

            string sql = "SELECT TenKhach, DiaChi, DienThoai FROM KhachHang WHERE MaKhach = @ma";
            SqlParameter[] prms = new SqlParameter[]
            {
                new SqlParameter("@ma", cboMaKH.SelectedValue.ToString())
            };
            DataTable tblKH = dt.ExecuteQuery(sql, prms);

            if (tblKH.Rows.Count > 0)
            {
                txtTenKH.Text = tblKH.Rows[0]["TenKhach"].ToString();
                txtDiaChi.Text = tblKH.Rows[0]["DiaChi"].ToString();
                txtDienThoai.Text = tblKH.Rows[0]["DienThoai"].ToString();
            }
        }

        private void cboMaSP_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (isLoadingForm || cboMaSP.SelectedIndex == -1 || cboMaSP.SelectedValue == null || cboMaSP.SelectedValue is DataRowView)
            {
                return;
            }

            string sql = "SELECT TenHang, DonGiaBan, SoLuong FROM DanhMucHang WHERE MaHang = @ma";
            SqlParameter[] prms = new SqlParameter[]
            {
                new SqlParameter("@ma", cboMaSP.SelectedValue.ToString())
            };
            DataTable tblSP = dt.ExecuteQuery(sql, prms);

            if (tblSP.Rows.Count > 0)
            {
                txtTenSP.Text = tblSP.Rows[0]["TenHang"].ToString();
                object donGiaBanValue = tblSP.Rows[0]["DonGiaBan"];
                if (donGiaBanValue != DBNull.Value)
                {
                    decimal donGiaBan = Convert.ToDecimal(donGiaBanValue);
                    txtDG.Text = donGiaBan.ToString("N2", CultureInfo.CurrentCulture);
                }
                else
                {
                    txtDG.Text = "0";
                }
                txtSLT.Text = tblSP.Rows[0]["SoLuong"].ToString();
                TinhThanhTien();
            }
        }

        public void TinhThanhTien()
        {
            int soLuongBan = (int)numSLB.Value;
            NghiepVuHelper.TryParseOptionalNonNegative(txtDG.Text, out decimal donGia);

            decimal giamGia = 0m;
            if (NghiepVuHelper.TryParseOptionalNonNegative(txtGG.Text, out decimal parsedDiscount))
            {
                giamGia = parsedDiscount > 100m ? 100m : parsedDiscount;
            }

            decimal thanhTien = NghiepVuHelper.CalculateLineTotal(soLuongBan, donGia, giamGia);
            txtTT.Text = NghiepVuHelper.FormatMoney(thanhTien);
        }

        public void TinhTongTien()
        {
            if (tblChiTietDonHang == null)
            {
                return;
            }

            NghiepVuHelper.TryParseOptionalNonNegative(txtThue.Text, out decimal thue);
            NghiepVuHelper.TryParseOptionalNonNegative(txtDatCoc.Text, out decimal datCoc);

            decimal tongCong = NghiepVuHelper.CalculateOrderTotal(tblChiTietDonHang, thue, datCoc, out _, out _);
            txtTongTien.Text = NghiepVuHelper.FormatMoney(tongCong);
        }

        private void txtDG_TextChanged(object sender, EventArgs e)
        {
            if (!isLoadingForm) TinhThanhTien();
        }

        private void numSLB_ValueChanged(object sender, EventArgs e)
        {
            if (!isLoadingForm) TinhThanhTien();
        }

        private void txtGG_TextChanged(object sender, EventArgs e)
        {
            if (!isLoadingForm) TinhThanhTien();
        }

        private void txtThue_TextChanged(object sender, EventArgs e)
        {
            if (!isLoadingForm) TinhTongTien();
        }

        private void txtDatCoc_TextChanged(object sender, EventArgs e)
        {
            if (!isLoadingForm) TinhTongTien();
        }

        private bool TryValidateLineInput(out string maHang, out string tenHang, out int soLuongBan, out decimal donGia, out decimal giamGia, out decimal thanhTien)
        {
            maHang = "";
            tenHang = "";
            soLuongBan = 0;
            donGia = 0m;
            giamGia = 0m;
            thanhTien = 0m;

            if (cboMaSP.SelectedIndex == -1 || cboMaSP.SelectedValue == null)
            {
                MessageBox.Show("Bạn chưa chọn sản phẩm!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            if (numSLB.Value <= 0)
            {
                MessageBox.Show("Số lượng bán phải lớn hơn 0!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                numSLB.Focus();
                return false;
            }

            if (!NghiepVuHelper.TryParseOptionalNonNegative(txtDG.Text, out donGia))
            {
                MessageBox.Show("Đơn giá bán không hợp lệ!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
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
            soLuongBan = (int)numSLB.Value;

            int.TryParse(txtSLT.Text, out int soLuongTon);
            int extraFromOldOrder = (action == "edit" && originalQuantities.TryGetValue(maHang, out int oldQty)) ? oldQty : 0;
            int maxAvailable = soLuongTon + extraFromOldOrder;

            if (soLuongBan > maxAvailable)
            {
                MessageBox.Show($"Số lượng bán vượt quá số lượng tồn kho khả dụng! (Khả dụng: {maxAvailable})", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                numSLB.Focus();
                return false;
            }

            thanhTien = NghiepVuHelper.CalculateLineTotal(soLuongBan, donGia, giamGia);
            return true;
        }

        private void btnThemSP_Click(object sender, EventArgs e)
        {
            if (!TryValidateLineInput(out string maHang, out string tenHang, out int soLuongBan, out decimal donGia, out decimal giamGia, out decimal thanhTien))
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

            tblChiTietDonHang.Rows.Add(maHang, tenHang, soLuongBan, donGia, giamGia, thanhTien);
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

            if (!TryValidateLineInput(out string maHang, out string tenHang, out int soLuongBan, out decimal donGia, out decimal giamGia, out decimal thanhTien))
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
            row["SoLuong"] = soLuongBan;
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

                decimal soLuong = Convert.ToDecimal(row.Cells["SoLuong"].Value);
                numSLB.Value = Math.Min(numSLB.Maximum, Math.Max(numSLB.Minimum, soLuong));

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
                MessageBox.Show("Không xác định được mã hóa đơn!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            decimal tongTien = 0m;
            decimal datCoc = 0m;
            decimal thue = 0m;
            DateTime ngayDat = dtpNgayDat.Value;
            DateTime ngayGiao = dtpNgayGiao.Value;

            if (action == "add" || action == "edit")
            {
                if (cboMaKH.SelectedIndex == -1 || cboMaKH.SelectedValue == null)
                {
                    MessageBox.Show("Vui lòng chọn Khách hàng!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (ngayDat.Date > ngayGiao.Date)
                {
                    MessageBox.Show("Thời gian giao phải bằng hoặc ở sau thời gian đặt!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (action == "add" && (ngayDat.Date < DateTime.Now.Date || ngayGiao.Date < DateTime.Now.Date))
                {
                    MessageBox.Show("Thời gian đặt và thời gian giao phải ở từ ngày hiện tại trở đi!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (tblChiTietDonHang.Rows.Count == 0)
                {
                    MessageBox.Show("Hóa đơn phải có ít nhất một sản phẩm!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (!NghiepVuHelper.TryParseOptionalNonNegative(txtThue.Text, out thue))
                {
                    MessageBox.Show("Thuế (%) phải là số không âm hợp lệ!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    txtThue.Focus();
                    return;
                }

                if (!NghiepVuHelper.TryParseOptionalNonNegative(txtDatCoc.Text, out datCoc))
                {
                    MessageBox.Show("Tiền đặt cọc phải là số không âm hợp lệ!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    txtDatCoc.Focus();
                    return;
                }

                tongTien = NghiepVuHelper.CalculateOrderTotal(tblChiTietDonHang, thue, datCoc, out decimal subTotal, out decimal taxAmount);
                if (datCoc > subTotal + taxAmount)
                {
                    MessageBox.Show("Tiền đặt cọc không được vượt quá tổng giá trị hóa đơn sau thuế!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    txtDatCoc.Focus();
                    return;
                }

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
                                HoanTraKhoVaXoaChiTietCu(conn, transaction);
                            }

                            string sqlDonHang = (savedAction == "add")
                                ? @"INSERT INTO DonDatHang(SoDDH, MaNV, MaKhach, NgayDat, NgayGiao, DatCoc, Thue, TongTien, TrangThai)
                                    VALUES(@soDDH, @maNV, @maKhach, @ngayDat, @ngayGiao, @datCoc, @thue, @tongTien, @trangThai)"
                                : @"UPDATE DonDatHang
                                    SET MaNV = @maNV, MaKhach = @maKhach, NgayDat = @ngayDat, NgayGiao = @ngayGiao,
                                        DatCoc = @datCoc, Thue = @thue, TongTien = @tongTien, TrangThai = @trangThai
                                    WHERE SoDDH = @soDDH";

                            using (SqlCommand cmdDonHang = new SqlCommand(sqlDonHang, conn, transaction))
                            {
                                cmdDonHang.Parameters.AddWithValue("@soDDH", txtMa.Text.Trim());
                                cmdDonHang.Parameters.AddWithValue("@maNV", frmMain.MaNV_DangNhap ?? "");
                                cmdDonHang.Parameters.AddWithValue("@maKhach", cboMaKH.SelectedValue);
                                cmdDonHang.Parameters.AddWithValue("@ngayDat", ngayDat);
                                cmdDonHang.Parameters.AddWithValue("@ngayGiao", ngayGiao);
                                cmdDonHang.Parameters.AddWithValue("@datCoc", datCoc);
                                cmdDonHang.Parameters.AddWithValue("@thue", (double)thue);
                                cmdDonHang.Parameters.AddWithValue("@tongTien", tongTien);
                                cmdDonHang.Parameters.AddWithValue("@trangThai", 0);
                                cmdDonHang.ExecuteNonQuery();
                            }

                            LuuChiTietVaCapNhatKho(conn, transaction);
                            transaction.Commit();

                            RefreshOriginalQuantities();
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
                            HoanTraKhoVaXoaChiTietCu(conn, transaction);

                            string sqlDeleteDonHang = "DELETE FROM DonDatHang WHERE SoDDH = @soDDH";
                            using (SqlCommand cmdDeleteDonHang = new SqlCommand(sqlDeleteDonHang, conn, transaction))
                            {
                                cmdDeleteDonHang.Parameters.AddWithValue("@soDDH", txtMa.Text.Trim());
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

        private void RefreshOriginalQuantities()
        {
            originalQuantities.Clear();
            foreach (DataRow row in tblChiTietDonHang.Rows)
            {
                originalQuantities[row["MaHang"].ToString()] = Convert.ToInt32(row["SoLuong"]);
            }
        }

        private void LuuChiTietVaCapNhatKho(SqlConnection conn, SqlTransaction transaction)
        {
            foreach (DataRow row in tblChiTietDonHang.Rows)
            {
                string sqlChiTiet = @"INSERT INTO ChiTietDonDatHang(SoDDH, MaHang, SoLuong, GiamGia, ThanhTien)
                                      VALUES(@soDDH, @maHang, @soLuong, @giamGia, @thanhTien)";

                using (SqlCommand cmdChiTiet = new SqlCommand(sqlChiTiet, conn, transaction))
                {
                    cmdChiTiet.Parameters.AddWithValue("@soDDH", txtMa.Text.Trim());
                    cmdChiTiet.Parameters.AddWithValue("@maHang", row["MaHang"]);
                    cmdChiTiet.Parameters.AddWithValue("@soLuong", row["SoLuong"]);
                    cmdChiTiet.Parameters.AddWithValue("@giamGia", Convert.ToDouble(row["GiamGia"]));
                    cmdChiTiet.Parameters.AddWithValue("@thanhTien", row["ThanhTien"]);
                    cmdChiTiet.ExecuteNonQuery();
                }

                string sqlCapNhatKho = @"UPDATE DanhMucHang
                                         SET SoLuong = SoLuong - @soLuongBan
                                         WHERE MaHang = @maHang AND SoLuong >= @soLuongBan";

                using (SqlCommand cmdCapNhatKho = new SqlCommand(sqlCapNhatKho, conn, transaction))
                {
                    cmdCapNhatKho.Parameters.AddWithValue("@soLuongBan", row["SoLuong"]);
                    cmdCapNhatKho.Parameters.AddWithValue("@maHang", row["MaHang"]);
                    int affected = cmdCapNhatKho.ExecuteNonQuery();
                    if (affected != 1)
                    {
                        throw new InvalidOperationException($"Sản phẩm '{row["TenHang"]}' ({row["MaHang"]}) không đủ tồn kho để xuất bán!");
                    }
                }
            }
        }

        private void HoanTraKhoVaXoaChiTietCu(SqlConnection conn, SqlTransaction transaction)
        {
            NghiepVuHelper.ReverseDetailsAndRestoreStock(
                conn,
                transaction,
                "ChiTietDonDatHang",
                "SoDDH",
                txtMa.Text.Trim(),
                addBackToStock: true);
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
                Title = "Xuất hóa đơn bán hàng ra Excel",
                FileName = "HoaDonBan_" + txtMa.Text + "_" + DateTime.Now.ToString("yyyyMMdd_HHmm") + ".xlsx"
            };

            if (sfd.ShowDialog() != DialogResult.OK) return;

            NghiepVuHelper.TryParseOptionalNonNegative(txtThue.Text, out decimal thue);
            NghiepVuHelper.TryParseOptionalNonNegative(txtDatCoc.Text, out decimal datCoc);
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
                exSheet.Name = "Hóa Đơn Bán Hàng";

                NghiepVuHelper.StyleRange(exSheet, "A1:F1", merge: true, value: "HÓA ĐƠN BÁN Ô TÔ", bold: true, fontSize: 16, horizontalAlignment: Excel.XlHAlign.xlHAlignCenter);

                NghiepVuHelper.SetCellValue(exSheet, "A3", "Mã HĐ:");
                NghiepVuHelper.SetCellValue(exSheet, "B3", txtMa.Text);
                NghiepVuHelper.SetCellValue(exSheet, "A4", "Ngày đặt:");
                NghiepVuHelper.SetCellValue(exSheet, "B4", dtpNgayDat.Value.ToString("dd/MM/yyyy"));
                NghiepVuHelper.SetCellValue(exSheet, "D4", "Ngày giao:");
                NghiepVuHelper.SetCellValue(exSheet, "E4", dtpNgayGiao.Value.ToString("dd/MM/yyyy"));

                NghiepVuHelper.SetCellValue(exSheet, "A6", "Khách hàng:");
                NghiepVuHelper.SetCellValue(exSheet, "B6", txtTenKH.Text);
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

                NghiepVuHelper.SetCellValue(exSheet, "E" + (totalRow + 1), "Thuế (%):");
                NghiepVuHelper.SetCellValue(exSheet, "F" + (totalRow + 1), thue);

                NghiepVuHelper.SetCellValue(exSheet, "E" + (totalRow + 2), "Đặt cọc:");
                NghiepVuHelper.SetCellValue(exSheet, "F" + (totalRow + 2), datCoc);
                NghiepVuHelper.SetNumberFormat(exSheet, "F" + (totalRow + 2), "#,##0.00");

                NghiepVuHelper.SetCellValue(exSheet, "E" + (totalRow + 3), "TỔNG CỘNG:");
                NghiepVuHelper.SetCellValue(exSheet, "F" + (totalRow + 3), tongCong);
                NghiepVuHelper.SetNumberFormat(exSheet, "F" + (totalRow + 3), "#,##0.00");
                NghiepVuHelper.StyleRange(exSheet, "E" + (totalRow + 3) + ":F" + (totalRow + 3), bold: true);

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
                string sqlUpdateStatus = "UPDATE DonDatHang SET TrangThai = 1 WHERE SoDDH = @ma";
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
                MessageBox.Show("Vui lòng chọn mã đơn đặt hàng cần tìm!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            string soDDHCanTim = cboTimKiem.SelectedValue.ToString();
            LoadOrderByCode(soDDHCanTim);
        }

        private void LoadOrderByCode(string soDDHCanTim)
        {
            resetGrbTTC();
            resetGrbCTMH();
            resetDGV();

            bool previousLoading = isLoadingForm;
            isLoadingForm = true;
            try
            {
                string sqlDonHang = @"
                    SELECT dh.*, nv.TenNV, kh.TenKhach, kh.DiaChi, kh.DienThoai
                    FROM DonDatHang dh
                    JOIN NhanVien nv ON dh.MaNV = nv.MaNV
                    JOIN KhachHang kh ON dh.MaKhach = kh.MaKhach
                    WHERE dh.SoDDH = @ma";

                DataTable tblDonHang = dt.ExecuteQuery(sqlDonHang, new SqlParameter[] { new SqlParameter("@ma", soDDHCanTim) });

                int trangThai = 0;
                decimal tongTienDb = 0m;

                if (tblDonHang.Rows.Count > 0)
                {
                    DataRow rowDH = tblDonHang.Rows[0];

                    txtMa.Text = rowDH["SoDDH"].ToString();
                    dtpNgayDat.Value = (DateTime)rowDH["NgayDat"];
                    dtpNgayGiao.Value = (DateTime)rowDH["NgayGiao"];
                    cboMaNV.Items.Clear();
                    cboMaNV.Items.Add(rowDH["MaNV"].ToString());
                    cboMaNV.SelectedIndex = 0;
                    txtTenNV.Text = rowDH["TenNV"].ToString();
                    txtDatCoc.Text = Convert.ToDecimal(rowDH["DatCoc"]).ToString("0.##", CultureInfo.CurrentCulture);
                    txtThue.Text = Convert.ToDecimal(rowDH["Thue"]).ToString("0.##", CultureInfo.CurrentCulture);
                    cboMaKH.SelectedValue = rowDH["MaKhach"].ToString();
                    txtTenKH.Text = rowDH["TenKhach"].ToString();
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
                    SELECT ct.MaHang, dm.TenHang, ct.SoLuong, dm.DonGiaBan AS DonGia, ct.GiamGia, ct.ThanhTien
                    FROM ChiTietDonDatHang AS ct
                    JOIN DanhMucHang AS dm ON ct.MaHang = dm.MaHang
                    WHERE ct.SoDDH = @ma";

                DataTable tblChiTiet = dt.ExecuteQuery(sqlChiTiet, new SqlParameter[] { new SqlParameter("@ma", soDDHCanTim) });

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

                RefreshOriginalQuantities();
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
                KiemTraKhachHangTheoSDT();
            }
        }

        private void KiemTraKhachHangTheoSDT()
        {
            string sdt = txtDienThoai.Text.Trim();
            if (string.IsNullOrEmpty(sdt))
            {
                MessageBox.Show("Vui lòng nhập số điện thoại khách hàng!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (TryPopulateActiveCustomerByPhone(sdt))
            {
                MessageBox.Show("Đã tìm thấy thông tin khách hàng!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            DialogResult result = MessageBox.Show(
                "Số điện thoại này chưa có trong hệ thống (hoặc đang ngừng hoạt động). Bạn có muốn thêm khách hàng mới không?",
                "Khách hàng mới",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question
            );

            if (result == DialogResult.Yes)
            {
                using (frmKhachHang f = new frmKhachHang())
                {
                    f.IsFromBanHang = true;
                    f.DT_BanHang = sdt;
                    f.ShowDialog();
                }

                LoadKhachHangCBO();
                TryPopulateActiveCustomerByPhone(sdt);
            }
        }

        private bool TryPopulateActiveCustomerByPhone(string sdt)
        {
            string sql = "SELECT MaKhach, TenKhach, DiaChi, DienThoai FROM KhachHang WHERE DienThoai = @dt AND TrangThai = 1";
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
                cboMaKH.SelectedValue = row["MaKhach"].ToString();
                txtTenKH.Text = row["TenKhach"].ToString();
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

    internal static class NghiepVuHelper
    {
        public static string FormatMoney(decimal amount)
        {
            return string.Format(CultureInfo.CurrentCulture, "{0:N2} VNĐ", amount);
        }

        public static bool TryParseMoney(string text, out decimal value)
        {
            value = 0m;
            if (string.IsNullOrWhiteSpace(text))
            {
                return false;
            }

            string cleaned = Regex.Replace(text.Trim(), @"\s*(VNĐ|VND|₫)\s*$", string.Empty, RegexOptions.IgnoreCase).Trim();
            NumberStyles styles = NumberStyles.Number | NumberStyles.AllowCurrencySymbol;

            if (decimal.TryParse(cleaned, styles, CultureInfo.CurrentCulture, out value))
            {
                return true;
            }

            return decimal.TryParse(cleaned, styles, CultureInfo.InvariantCulture, out value);
        }

        public static bool TryParseOptionalNonNegative(string text, out decimal value)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                value = 0m;
                return true;
            }

            return TryParseMoney(text, out value) && value >= 0m;
        }

        public static decimal CalculateLineTotal(int quantity, decimal unitPrice, decimal discountPercent)
        {
            decimal gross = quantity * unitPrice;
            decimal net = gross * (1m - discountPercent / 100m);
            return Math.Round(net, 2, MidpointRounding.AwayFromZero);
        }

        public static decimal CalculateOrderTotal(DataTable items, decimal taxPercent, decimal deposit, out decimal subTotal, out decimal taxAmount)
        {
            subTotal = 0m;
            foreach (DataRow row in items.Rows)
            {
                subTotal += Convert.ToDecimal(row["ThanhTien"]);
            }

            taxAmount = Math.Round((subTotal * taxPercent) / 100m, 2, MidpointRounding.AwayFromZero);
            return Math.Round((subTotal + taxAmount) - deposit, 2, MidpointRounding.AwayFromZero);
        }

        public static void LoadComboBox(DataProcesser dp, ComboBox cbo, string sql, string displayMember, string valueMember)
        {
            DataTable tbl = dp.ExecuteQuery(sql);
            cbo.DisplayMember = displayMember;
            cbo.ValueMember = valueMember;
            cbo.DataSource = tbl;
            cbo.SelectedIndex = -1;
        }

        public static string GenerateOrderCode(DataProcesser dp, string tableName, string columnName, string prefixBase)
        {
            string prefix = prefixBase + DateTime.Now.ToString("ddMMyyyy");
            string sql = $"SELECT MAX({columnName}) FROM {tableName} WHERE {columnName} LIKE @prefix";
            SqlParameter[] prms = new SqlParameter[]
            {
                new SqlParameter("@prefix", prefix + "%")
            };

            object result = dp.ExecuteScalar(sql, prms);
            int nextNumber = 1;
            if (result != null && result != DBNull.Value)
            {
                string maxCode = result.ToString();
                if (maxCode.Length > prefix.Length && int.TryParse(maxCode.Substring(prefix.Length), out int currentNumber))
                {
                    nextNumber = currentNumber + 1;
                }
            }

            return prefix + nextNumber.ToString("D4");
        }

        public static void ReverseDetailsAndRestoreStock(
            SqlConnection conn,
            SqlTransaction transaction,
            string detailTable,
            string keyColumn,
            string orderCode,
            bool addBackToStock)
        {
            var oldItems = new List<KeyValuePair<string, int>>();
            string sqlGet = $"SELECT MaHang, SoLuong FROM {detailTable} WHERE {keyColumn} = @code";
            using (SqlCommand cmdGet = new SqlCommand(sqlGet, conn, transaction))
            {
                cmdGet.Parameters.AddWithValue("@code", orderCode);
                using (SqlDataReader reader = cmdGet.ExecuteReader())
                {
                    while (reader.Read())
                    {
                        oldItems.Add(new KeyValuePair<string, int>(
                            reader.GetString(0),
                            Convert.ToInt32(reader.GetValue(1))));
                    }
                }
            }

            foreach (var item in oldItems)
            {
                string sqlStock = addBackToStock
                    ? "UPDATE DanhMucHang SET SoLuong = SoLuong + @qty WHERE MaHang = @maHang"
                    : "UPDATE DanhMucHang SET SoLuong = SoLuong - @qty WHERE MaHang = @maHang AND SoLuong >= @qty";

                using (SqlCommand cmdStock = new SqlCommand(sqlStock, conn, transaction))
                {
                    cmdStock.Parameters.AddWithValue("@qty", item.Value);
                    cmdStock.Parameters.AddWithValue("@maHang", item.Key);
                    int affected = cmdStock.ExecuteNonQuery();
                    if (affected != 1)
                    {
                        throw new InvalidOperationException(
                            $"Không thể hoàn trả tồn kho cho mã hàng '{item.Key}' (số lượng {item.Value}) do tồn kho hiện tại không đủ.");
                    }
                }
            }

            string sqlDelete = $"DELETE FROM {detailTable} WHERE {keyColumn} = @code";
            using (SqlCommand cmdDelete = new SqlCommand(sqlDelete, conn, transaction))
            {
                cmdDelete.Parameters.AddWithValue("@code", orderCode);
                cmdDelete.ExecuteNonQuery();
            }
        }

        public static void SetCellValue(Excel.Worksheet sheet, string cell, object value)
        {
            Excel.Range range = null;
            try
            {
                range = sheet.Range[cell];
                range.Value = value;
            }
            finally
            {
                ReleaseComObject(range);
            }
        }

        public static void SetNumberFormat(Excel.Worksheet sheet, string address, string format)
        {
            Excel.Range range = null;
            try
            {
                range = sheet.Range[address];
                range.NumberFormat = format;
            }
            finally
            {
                ReleaseComObject(range);
            }
        }

        public static void SetFormula(Excel.Worksheet sheet, string cell, string formula, string numberFormat = null)
        {
            Excel.Range range = null;
            try
            {
                range = sheet.Range[cell];
                range.Formula = formula;
                if (!string.IsNullOrEmpty(numberFormat))
                {
                    range.NumberFormat = numberFormat;
                }
            }
            finally
            {
                ReleaseComObject(range);
            }
        }

        public static void StyleRange(
            Excel.Worksheet sheet,
            string address,
            bool merge = false,
            object value = null,
            bool bold = false,
            int? fontSize = null,
            Excel.XlHAlign? horizontalAlignment = null)
        {
            Excel.Range range = null;
            Excel.Font font = null;
            try
            {
                range = sheet.Range[address];
                if (merge)
                {
                    range.Merge(true);
                }
                if (value != null)
                {
                    range.Value = value;
                }
                if (bold || fontSize.HasValue)
                {
                    font = range.Font;
                    if (bold) font.Bold = true;
                    if (fontSize.HasValue) font.Size = fontSize.Value;
                }
                if (horizontalAlignment.HasValue)
                {
                    range.HorizontalAlignment = horizontalAlignment.Value;
                }
            }
            finally
            {
                ReleaseComObject(font);
                ReleaseComObject(range);
            }
        }

        public static void AutoFitAndBorder(Excel.Worksheet sheet, string columnsAddress, string tableAddress)
        {
            Excel.Range cols = null;
            Excel.Range tableRange = null;
            Excel.Borders borders = null;
            try
            {
                cols = (Excel.Range)sheet.Columns[columnsAddress];
                cols.AutoFit();
                tableRange = sheet.Range[tableAddress];
                borders = tableRange.Borders;
                borders.LineStyle = Excel.XlLineStyle.xlContinuous;
            }
            finally
            {
                ReleaseComObject(borders);
                ReleaseComObject(tableRange);
                ReleaseComObject(cols);
            }
        }

        public static void ReleaseComObject(object obj)
        {
            if (obj == null) return;
            try
            {
                if (Marshal.IsComObject(obj))
                {
                    Marshal.FinalReleaseComObject(obj);
                }
            }
            catch { }
        }

        public static void CleanupExcel(Excel.Application exApp, Excel.Workbook exBook, Excel.Worksheet exSheet, params object[] extraObjects)
        {
            if (extraObjects != null)
            {
                foreach (object obj in extraObjects)
                {
                    ReleaseComObject(obj);
                }
            }

            ReleaseComObject(exSheet);

            if (exBook != null)
            {
                try { exBook.Close(false); } catch { }
                ReleaseComObject(exBook);
            }

            if (exApp != null)
            {
                try { exApp.Quit(); } catch { }
                ReleaseComObject(exApp);
            }

            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
    }
}
