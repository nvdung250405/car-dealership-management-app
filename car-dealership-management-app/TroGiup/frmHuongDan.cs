using System;
using System.Text;
using System.Windows.Forms;

namespace BTLQuanLyBanOTo.TroGiup
{
    public partial class frmHuongDan : Form
    {
        public frmHuongDan()
        {
            InitializeComponent();
        }

        private void frmHuongDan_Load(object sender, EventArgs e)
        {
            LoadContent();
        }

        private void LoadContent()
        {
            // Sử dụng StringBuilder để xây dựng nội dung hướng dẫn không dùng ký tự đặc biệt
            StringBuilder sb = new StringBuilder();

            sb.AppendLine("HƯỚNG DẪN SỬ DỤNG PHẦN MỀM QUẢN LÝ CỬA HÀNG BÁN Ô TÔ");
            sb.AppendLine();

            sb.AppendLine("I. HƯỚNG DẪN THAO TÁC TRÊN FORM CHÍNH (FRMMAIN)");
            sb.AppendLine();
            sb.AppendLine("Form Chính của hệ thống được chia thành hai khu vực chính:");
            sb.AppendLine("1. Khu vực ListView (Thanh điều hướng nhanh): Liệt kê các chức năng chính của hệ thống (Sản Phẩm, Nhân Viên, Nhà Cung Cấp, Khách Hàng, Hóa Đơn Nhập, Hóa Đơn Bán). Người dùng có thể KÍCH ĐÚP vào chức năng được phân quyền để mở form tương ứng.");
            sb.AppendLine("2. Khu vực Thanh Menu (MenuStrip): Bao gồm tất cả các chức năng của hệ thống được phân loại theo nhóm và tự động bật/tắt theo quyền chức vụ sau khi đăng nhập.");
            sb.AppendLine();

            sb.AppendLine("II. TỔNG HỢP CÁC CHỨC NĂNG CỦA HỆ THỐNG");
            sb.AppendLine();
            sb.AppendLine("1. HỆ THỐNG:");
            sb.AppendLine("   - Đăng nhập/ Đăng ký (tài khoản đăng ký mới được gán chức vụ Nhân viên bán hàng)");
            sb.AppendLine("   - Đăng xuất");
            sb.AppendLine("   - Thoát");
            sb.AppendLine("2. DANH MỤC:");
            sb.AppendLine("   - Quản lý sản phẩm");
            sb.AppendLine("   - Quản lý nhân viên");
            sb.AppendLine("   - Quản lý khách hàng");
            sb.AppendLine("   - Quản lý nhà cung cấp");
            sb.AppendLine("   - Danh mục chung:");
            sb.AppendLine("     + Công việc");
            sb.AppendLine("     + Đời xe");
            sb.AppendLine("     + Hãng sản xuất");
            sb.AppendLine("     + Loại xe");
            sb.AppendLine("     + Màu sắc");
            sb.AppendLine("     + Nước sản xuất");
            sb.AppendLine("     + Số chỗ ngồi");
            sb.AppendLine("     + Tình trạng");
            sb.AppendLine("3. NGHIỆP VỤ:");
            sb.AppendLine("   - Bán hàng (Hóa đơn bán hàng / Đơn đặt hàng)");
            sb.AppendLine("   - Nhập hàng (Hóa đơn nhập hàng)");
            sb.AppendLine("4. BÁO CÁO VÀ THỐNG KÊ:");
            sb.AppendLine("   - Báo cáo doanh thu");
            sb.AppendLine("   - Báo cáo tồn kho");
            sb.AppendLine("5. TRỢ GIÚP:");
            sb.AppendLine("   - Thông tin");
            sb.AppendLine("   - Hướng dẫn");
            sb.AppendLine();

            sb.AppendLine("III. QUY TRÌNH THAO TÁC CƠ BẢN");
            sb.AppendLine();
            sb.AppendLine("Các form quản lý danh mục (Thêm/Sửa/Xóa) đều tuân theo quy trình cơ bản:");
            sb.AppendLine("1. Thêm mới: Nhấn nút Thêm (hệ thống tự tạo mã), điền đầy đủ thông tin và chọn Trạng thái (Hoạt động / Không hoạt động), sau đó nhấn Lưu.");
            sb.AppendLine("   - Lưu ý với Quản lý nhân viên: bắt buộc nhập Mật khẩu khi thêm mới; khi sửa, có thể để trống Mật khẩu nếu muốn giữ nguyên mật khẩu hiện tại.");
            sb.AppendLine("2. Sửa bản ghi: Kích chuột vào một dòng trong lưới dữ liệu (DataGridView) để chọn bản ghi, nhấn Sửa, cập nhật thông tin rồi nhấn Lưu.");
            sb.AppendLine("3. Xóa vĩnh viễn bản ghi danh mục:");
            sb.AppendLine("   - Hệ thống không cho phép xóa trực tiếp bản ghi đang hoạt động (TrangThai = 1).");
            sb.AppendLine("   - Để xóa: chọn bản ghi -> nhấn Sửa -> chuyển Trạng thái sang Không hoạt động (TrangThai = 0) -> nhấn Lưu.");
            sb.AppendLine("   - Sau đó chọn lại bản ghi đang ở Trạng thái = 0 -> nhấn Xóa -> nhấn Lưu và xác nhận xóa.");
            sb.AppendLine("   - Nếu bản ghi đang được sử dụng ở bảng khác (ràng buộc khóa ngoại), hệ thống sẽ từ chối xóa để đảm bảo toàn vẹn dữ liệu.");
            sb.AppendLine("4. Thao tác Bán/Nhập hàng:");
            sb.AppendLine("   - Nhấn Thêm để tạo mã hóa đơn mới và chọn Khách hàng / Nhà cung cấp (hoặc nhập Số điện thoại rồi nhấn Enter để tra cứu nhanh).");
            sb.AppendLine("   - Chọn Mã sản phẩm, nhập Số lượng (và Giảm giá (%) nếu có), sau đó nhấn Thêm sản phẩm để đưa vào lưới dữ liệu chi tiết.");
            sb.AppendLine("   - Nhập Thuế (%) và Đặt cọc (đối với hóa đơn bán), sau đó nhấn Lưu để hoàn tất hóa đơn (hệ thống sẽ tự động cập nhật tồn kho).");
            sb.AppendLine("   - Sau khi lưu hóa đơn, có thể nhấn Xuất để xuất hóa đơn ra file Excel (.xlsx) và khóa chỉnh sửa hóa đơn đã xuất.");

            rtxHuongDan.Text = sb.ToString();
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
    }
}