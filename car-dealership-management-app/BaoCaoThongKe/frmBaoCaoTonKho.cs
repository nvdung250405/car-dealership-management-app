using BTLQuanLyBanOTo.Classes;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using System.Windows.Forms.DataVisualization.Charting;
using Excel = Microsoft.Office.Interop.Excel;

namespace BTLQuanLyBanOTo.BaoCaoThongKe
{
    public partial class frmBaoCaoTonKho : Form
    {
        private static readonly Dictionary<string, (string ColumnExpr, string Alias, string JoinSql)> DanhMucMappings =
            new Dictionary<string, (string, string, string)>
            {
                { "Hãng sản xuất", ("hsx.TenHangSX", "[Hãng sản xuất]", "LEFT JOIN HangSX hsx ON h.MaHangSX = hsx.MaHangSX") },
                { "Loại xe", ("lx.TenLoai", "[Loại xe]", "LEFT JOIN TheLoai lx ON h.MaLoai = lx.MaLoai") },
                { "Màu sắc", ("ms.TenMau", "[Màu sắc]", "LEFT JOIN MauSac ms ON h.MaMau = ms.MaMau") },
                { "Đời xe", ("dx.TenDoi", "[Đời xe]", "LEFT JOIN DoiXe dx ON h.MaDoi = dx.MaDoi") },
                { "Số chỗ ngồi", ("scn.TenSoCho", "[Số chỗ]", "LEFT JOIN SoChoNgoi scn ON h.MaSoCho = scn.MaSoCho") },
                { "Nước sản xuất", ("nsx.TenNuocSX", "[Nước SX]", "LEFT JOIN NuocSX nsx ON h.MaNuocSX = nsx.MaNuocSX") },
                { "Tình trạng", ("tt.TenTinhTrang", "[Tình trạng]", "LEFT JOIN TinhTrang tt ON h.MaTinhTrang = tt.MaTinhTrang") }
            };

        DataProcesser dt;

        public frmBaoCaoTonKho()
        {
            InitializeComponent();
        }

        private void frmBaoCaoTonKho_Load(object sender, EventArgs e)
        {
            dt = new DataProcesser();

            LoadCBO();
            LoadDGV();
        }

        public void LoadCBO()
        {
            // --- Thời gian ---
            cboTG.Items.Clear();
            cboTG.Items.AddRange(new string[] { "Từ trước đến nay", "Theo ngày", "Theo tháng", "Theo năm" });
            cboTG.SelectedIndex = 0;

            // --- Danh mục chung ---
            cboDMC.Items.Clear();
            cboDMC.Items.AddRange(new string[]
            {
                "Tất cả",
                "Hãng sản xuất",
                "Loại xe",
                "Màu sắc",
                "Đời xe",
                "Số chỗ ngồi",
                "Nước sản xuất",
                "Tình trạng"
            });
            cboDMC.SelectedIndex = 0;

            try
            {
                // --- Nhân viên ---
                string sqlNV = "SELECT MaNV, TenNV FROM NhanVien WHERE TrangThai = 1";
                DataTable dtNV = dt.ExecuteQuery(sqlNV);
                cboNV.DataSource = dtNV;
                cboNV.DisplayMember = "TenNV";
                cboNV.ValueMember = "MaNV";
                cboNV.SelectedIndex = -1;

                // --- Nhà cung cấp ---
                string sqlNCC = "SELECT MaNCC, TenNCC FROM NhaCungCap WHERE TrangThai = 1";
                DataTable dtNCC = dt.ExecuteQuery(sqlNCC);
                cboNCC.DataSource = dtNCC;
                cboNCC.DisplayMember = "TenNCC";
                cboNCC.ValueMember = "MaNCC";
                cboNCC.SelectedIndex = -1;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi tải danh sách bộ lọc: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private bool TryBuildDateFilter(string columnName, StringBuilder whereClause, List<SqlParameter> parameters)
        {
            if (cboTG.SelectedItem == null)
            {
                return true;
            }

            string loaiTG = cboTG.SelectedItem.ToString();
            if (loaiTG == "Từ trước đến nay")
            {
                return true;
            }

            DateTime tuNgay;
            DateTime denNgayExclusive;

            if (loaiTG == "Theo ngày")
            {
                tuNgay = dtpTuNgay.Value.Date;
                denNgayExclusive = dtpDenNgay.Value.Date.AddDays(1);
            }
            else if (loaiTG == "Theo tháng")
            {
                tuNgay = new DateTime(dtpTuNgay.Value.Year, dtpTuNgay.Value.Month, 1);
                denNgayExclusive = new DateTime(dtpDenNgay.Value.Year, dtpDenNgay.Value.Month, 1).AddMonths(1);
            }
            else if (loaiTG == "Theo năm")
            {
                tuNgay = new DateTime(dtpTuNgay.Value.Year, 1, 1);
                denNgayExclusive = new DateTime(dtpDenNgay.Value.Year, 1, 1).AddYears(1);
            }
            else
            {
                return true;
            }

            if (tuNgay >= denNgayExclusive)
            {
                MessageBox.Show("Thời gian 'Từ ngày' phải nhỏ hơn hoặc bằng 'Đến ngày'!", "Cảnh báo", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            whereClause.Append($" AND {columnName} >= @TuNgay AND {columnName} < @DenNgay");
            parameters.Add(new SqlParameter("@TuNgay", SqlDbType.DateTime) { Value = tuNgay });
            parameters.Add(new SqlParameter("@DenNgay", SqlDbType.DateTime) { Value = denNgayExclusive });
            return true;
        }

        private static bool HasValidComboSelection(ComboBox cbo)
        {
            return cbo.SelectedIndex != -1
                && cbo.SelectedValue != null
                && !(cbo.SelectedValue is DataRowView)
                && !string.IsNullOrWhiteSpace(cbo.Text);
        }

        public void LoadDGV()
        {
            try
            {
                // --- Phần SELECT/GROUP BY cơ bản (linh hoạt) ---
                StringBuilder selectParts = new StringBuilder();
                StringBuilder groupParts = new StringBuilder();
                StringBuilder fromParts = new StringBuilder();
                StringBuilder whereClause = new StringBuilder("WHERE 1=1");
                List<SqlParameter> parameters = new List<SqlParameter>();

                // LEFT JOIN từ DanhMucHang để giữ cả sản phẩm chưa có phiếu nhập và không nhân bội tồn kho
                fromParts.AppendLine("FROM DanhMucHang h");
                fromParts.AppendLine("LEFT JOIN ChiTietHoaDonNhap ct ON h.MaHang = ct.MaHang");
                fromParts.AppendLine("LEFT JOIN HoaDonNhap hdn ON ct.SoHDN = hdn.SoHDN");

                // Luôn bao gồm Mã/Tên hàng vào SELECT và GROUP BY (Báo cáo Sản phẩm)
                selectParts.Append("h.MaHang AS [Mã hàng], h.TenHang AS [Tên hàng]");
                groupParts.Append("h.MaHang, h.TenHang");

                // --- Bộ lọc Nhà cung cấp (Thêm cột Nhà cung cấp vào báo cáo nếu có lọc) ---
                if (HasValidComboSelection(cboNCC))
                {
                    selectParts.Append(", ncc.TenNCC AS [Tên nhà cung cấp]");
                    groupParts.Append(", ncc.TenNCC");
                    fromParts.AppendLine("JOIN NhaCungCap ncc ON hdn.MaNCC = ncc.MaNCC");
                    whereClause.Append(" AND hdn.MaNCC = @MaNCC");
                    parameters.Add(new SqlParameter("@MaNCC", cboNCC.SelectedValue.ToString()));
                }

                // --- Bộ lọc Nhân viên (Thêm cột Nhân viên vào báo cáo nếu có lọc) ---
                if (HasValidComboSelection(cboNV))
                {
                    selectParts.Append(", nv.TenNV AS [Tên Nhân viên]");
                    groupParts.Append(", nv.TenNV");
                    fromParts.AppendLine("JOIN NhanVien nv ON hdn.MaNV = nv.MaNV");
                    whereClause.Append(" AND hdn.MaNV = @MaNV");
                    parameters.Add(new SqlParameter("@MaNV", cboNV.SelectedValue.ToString()));
                }

                // --- Bộ lọc Thời gian ---
                if (!TryBuildDateFilter("hdn.NgayNhap", whereClause, parameters))
                {
                    return;
                }

                // --- Bộ lọc Danh mục chung (Thêm cột Danh mục vào báo cáo nếu được chọn) ---
                string cboDM = cboDMC.SelectedItem?.ToString() ?? "Tất cả";
                if (cboDM != "Tất cả" && DanhMucMappings.TryGetValue(cboDM, out var dm))
                {
                    selectParts.Append($", {dm.ColumnExpr} AS {dm.Alias}");
                    fromParts.AppendLine(dm.JoinSql);
                    groupParts.Append($", {dm.ColumnExpr}");
                }

                // Nhóm theo h.SoLuong để luôn lấy đúng tồn kho hiện tại thay vì SUM(h.SoLuong) qua nhiều dòng nhập
                groupParts.Append(", h.SoLuong");

                // --- Ghép toàn bộ lại ---
                string select = $"SELECT {selectParts}, SUM(ISNULL(ct.SoLuong, 0)) AS [Số lượng nhập], ISNULL(h.SoLuong, 0) AS [Số lượng tồn]";
                string group = $"GROUP BY {groupParts}";
                string order = "ORDER BY [Số lượng tồn] DESC";

                string sql = $"{select} {fromParts} {whereClause} {group} {order}";

                DataTable data = dt.ExecuteQuery(sql, parameters.ToArray());
                dgvChiTiet.DataSource = data;

                LoadChartTonKho(data);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi tải báo cáo tồn kho: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        public void LoadChartTonKho(DataTable data)
        {
            chartTonKho.Series.Clear();
            chartTonKho.ChartAreas[0].AxisX.Title = "Sản phẩm";
            chartTonKho.ChartAreas[0].AxisY.Title = "Số lượng tồn";
            chartTonKho.ChartAreas[0].AxisX.Interval = 1;

            if (data == null || data.Rows.Count == 0)
                return;

            // Tạo series
            var series = new Series("Tồn kho");
            series.ChartType = SeriesChartType.Column;
            series.IsValueShownAsLabel = true;

            // Xác định tên cột hiển thị
            string nameCol = "Tên hàng";
            string valueCol = "Số lượng tồn";

            // Thêm điểm dữ liệu vào biểu đồ
            foreach (DataRow row in data.Rows)
            {
                string label = row[nameCol].ToString();
                double value = row[valueCol] != DBNull.Value ? Convert.ToDouble(row[valueCol]) : 0d;
                series.Points.AddXY(label, value);
            }

            chartTonKho.Series.Add(series);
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

        private void btnLoc_Click(object sender, EventArgs e)
        {
            LoadDGV();
        }

        private void btnBoLoc_Click(object sender, EventArgs e)
        {
            dtpTuNgay.Value = DateTime.Today;
            dtpDenNgay.Value = DateTime.Today;
            cboTG.SelectedIndex = 0;
            cboNV.SelectedIndex = -1;
            cboNV.Text = "";
            cboNCC.SelectedIndex = -1;
            cboNCC.Text = "";
            cboDMC.SelectedIndex = 0;

            LoadDGV();
        }

        private static string GetExcelColumnName(int columnNumber)
        {
            string columnName = string.Empty;
            while (columnNumber > 0)
            {
                int modulo = (columnNumber - 1) % 26;
                columnName = Convert.ToChar('A' + modulo) + columnName;
                columnNumber = (columnNumber - modulo) / 26;
            }
            return columnName;
        }

        private static void ReleaseComObject<T>(ref T obj) where T : class
        {
            if (obj == null)
            {
                return;
            }

            try
            {
                if (Marshal.IsComObject(obj))
                {
                    Marshal.ReleaseComObject(obj);
                }
            }
            catch
            {
            }
            finally
            {
                obj = null;
            }
        }

        private void btnXuat_Click(object sender, EventArgs e)
        {
            int colCount = dgvChiTiet.Columns.Count;
            var exportRows = new List<DataGridViewRow>();
            foreach (DataGridViewRow row in dgvChiTiet.Rows)
            {
                if (!row.IsNewRow)
                {
                    exportRows.Add(row);
                }
            }

            if (colCount == 0 || exportRows.Count == 0)
            {
                MessageBox.Show("Không có dữ liệu để xuất!", "Thông báo", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            // Khởi tạo SaveFileDialog
            SaveFileDialog sfd = new SaveFileDialog
            {
                Filter = "Excel Workbook|*.xlsx",
                Title = "Xuất báo cáo tồn kho ra Excel",
                FileName = "BaoCaoTonKho_" + DateTime.Now.ToString("yyyyMMdd_HHmm") + ".xlsx"
            };

            if (sfd.ShowDialog() != DialogResult.OK) return;

            Excel.Application app = null;
            Excel.Workbooks workbooks = null;
            Excel.Workbook wb = null;
            Excel.Worksheet ws = null;
            Excel.Range titleRange = null;
            Excel.Font titleFont = null;
            Excel.Range headerRange = null;
            Excel.Font headerFont = null;
            Excel.Interior headerInterior = null;
            Excel.Range dataRange = null;
            Excel.Range usedRange = null;
            Excel.Range usedColumns = null;
            Excel.Borders usedBorders = null;
            bool wbClosed = false;
            bool appQuit = false;

            try
            {
                app = new Excel.Application();
                app.Visible = false;
                app.DisplayAlerts = false;
                workbooks = app.Workbooks;
                wb = workbooks.Add(Type.Missing);
                ws = (Excel.Worksheet)wb.ActiveSheet;
                ws.Name = "BaoCaoTonKho";

                string lastColName = GetExcelColumnName(colCount);

                titleRange = ws.Range["A1", lastColName + "1"];
                titleRange.Merge();
                titleRange.Value = "BÁO CÁO TỒN KHO";
                titleFont = titleRange.Font;
                titleFont.Size = 18;
                titleFont.Bold = true;
                titleRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;

                object[,] headerValues = new object[1, colCount];
                for (int i = 0; i < colCount; i++)
                {
                    headerValues[0, i] = dgvChiTiet.Columns[i].HeaderText;
                }
                headerRange = ws.Range["A3", lastColName + "3"];
                headerRange.Value = headerValues;
                headerFont = headerRange.Font;
                headerFont.Bold = true;
                headerInterior = headerRange.Interior;
                headerInterior.Color = ColorTranslator.ToOle(Color.LightSkyBlue);

                object[,] rowValues = new object[exportRows.Count, colCount];
                for (int i = 0; i < exportRows.Count; i++)
                {
                    for (int j = 0; j < colCount; j++)
                    {
                        rowValues[i, j] = exportRows[i].Cells[j].Value?.ToString() ?? string.Empty;
                    }
                }
                dataRange = ws.Range["A4", lastColName + (3 + exportRows.Count)];
                dataRange.Value = rowValues;

                usedRange = ws.UsedRange;
                usedColumns = usedRange.Columns;
                usedColumns.AutoFit();
                usedBorders = usedRange.Borders;
                usedBorders.LineStyle = Excel.XlLineStyle.xlContinuous;

                // Lưu và đóng ứng dụng
                wb.SaveAs(sfd.FileName);
                wb.Close(false);
                wbClosed = true;
                app.Quit();
                appQuit = true;

                MessageBox.Show("Xuất báo cáo thành công!\n" + Path.GetFileName(sfd.FileName), "Thành công", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Lỗi khi xuất Excel: " + ex.Message, "Lỗi", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                ReleaseComObject(ref usedBorders);
                ReleaseComObject(ref usedColumns);
                ReleaseComObject(ref usedRange);
                ReleaseComObject(ref dataRange);
                ReleaseComObject(ref headerInterior);
                ReleaseComObject(ref headerFont);
                ReleaseComObject(ref headerRange);
                ReleaseComObject(ref titleFont);
                ReleaseComObject(ref titleRange);
                ReleaseComObject(ref ws);

                if (wb != null && !wbClosed)
                {
                    try { wb.Close(false); } catch { }
                }
                ReleaseComObject(ref wb);
                ReleaseComObject(ref workbooks);

                if (app != null && !appQuit)
                {
                    try { app.Quit(); } catch { }
                }
                ReleaseComObject(ref app);

                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }
    }
}
