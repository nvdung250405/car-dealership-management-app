# 🚗 Hệ Thống Quản Lý Bán Ô Tô (`car-dealership-management-app` / `BTLQuanLyBanOTo`)

> **Bài Tập Lớn Môn Lập Trình Trực Quan / Phát Triển Ứng Dụng Desktop**  
> Ứng dụng desktop **chỉ chạy trên Windows** giúp quản lý cửa hàng kinh doanh ô tô, phát triển trên nền tảng **C# Windows Forms (WinForms MDI, `.NET Framework 4.8`)** và **Microsoft SQL Server**.

---

## 📋 Mục Lục
- [Giới Thiệu](#-giới-thiệu)
- [Công Nghệ Sử Dụng](#-công-nghệ-sử-dụng)
- [Tính Năng Chính](#-tính-năng-chính)
- [Phân Quyền & Tài Khoản Mẫu](#-phân-quyền--tài-khoản-mẫu)
- [Cấu Trúc Thư Mục Dự Án](#-cấu-trúc-thư-mục-dự-án)
- [Hướng Dẫn Cài Đặt & Chạy Dự Án](#-hướng-dẫn-cài-đặt--chạy-dự-án)
  - [1. Khởi Tạo Cơ Sở Dữ Liệu](#1-khởi-tạo-cơ-sở-dữ-liệu-csdl)
  - [2. Cấu Hình Chuỗi Kết Nối](#2-cấu-hình-chuỗi-kết-nối-appconfig)
  - [3. Khởi Chạy Ứng Dụng](#3-khởi-chạy-ứng-dụng)
- [Liên Hệ & Đóng Góp](#-liên-hệ--đóng-góp)

---

## 🌟 Giới Thiệu

**car-dealership-management-app** (tên solution/project trong mã nguồn: **`BTLQuanLyBanOTo`**) là ứng dụng quản lý cửa hàng ô tô hỗ trợ quy trình nhập hàng, bán hàng, quản lý kho bãi, danh mục sản phẩm/nhân sự/đối tác và báo cáo thống kê. Hệ thống sử dụng giao diện đa văn bản (**MDI - Multi Document Interface**) với cơ chế phân quyền hiển thị menu và chức năng ở tầng giao diện (UI) theo mã chức vụ (`MaCV`) của nhân viên.

> [!NOTE]
> Các lỗi nghiêm trọng được phát hiện qua rà soát toàn bộ các phân hệ đã được khắc phục: siết chặt luồng đăng nhập/đăng xuất và quản lý tài nguyên trong `DataProcesser`/`HeThong`, tham số hóa truy vấn SQL và sửa công thức tổng hợp tồn kho trong `BaoCaoThongKe`, chuẩn hóa giao dịch `SqlTransaction`/kiểm tra tồn kho/tính tiền và dọn dẹp COM Excel trong `NghiepVu`, cũng như sửa lệch tên cột CSDL và ẩn mật khẩu trong `DanhMuc`/`TroGiup`.

---

## 🛠 Công Nghệ Sử Dụng

- **Ngôn ngữ & Runtime:** C# trên **.NET Framework 4.8 (`net48`)**, sử dụng SDK-style `.csproj` (`Microsoft.NET.Sdk` + `Microsoft.NETFramework.ReferenceAssemblies`) — **chỉ hỗ trợ hệ điều hành Windows**.
- **Giao diện người dùng:** Windows Forms (WinForms MDI) và `System.Windows.Forms.DataVisualization` (biểu đồ thống kê).
- **Cơ sở dữ liệu:** Microsoft SQL Server (2012 / 2014 / 2016 / 2019 / 2022 hoặc SQL Server trên Docker).
- **Truy cập dữ liệu:** ADO.NET (`System.Data.SqlClient`) với lớp tiện ích `DataProcesser` đọc chuỗi kết nối tập trung từ `App.config` và hỗ trợ `SqlParameter[]`; các nghiệp vụ lưu nhiều bảng (`frmBanHang`, `frmNhapHang`) sử dụng `SqlTransaction` trực tiếp qua `DataProcesser.ConnectionString`, và toàn bộ truy vấn lọc dữ liệu của các phân hệ đều dùng `SqlParameter`.
- **Xuất báo cáo & hóa đơn:** `Microsoft.Office.Interop.Excel` (COM Interop — yêu cầu máy Windows đã cài đặt Microsoft Excel để xuất báo cáo doanh thu, tồn kho và in hóa đơn `.xlsx`).
- **Môi trường phát triển:** Visual Studio 2019 / 2022, Visual Studio Code, .NET SDK CLI (trên Windows).

---

## 🚀 Tính Năng Chính

### 1. 🔐 Hệ Thống & Phân Quyền
- **Đăng nhập / Đăng xuất:** Kiểm tra tài khoản nhân viên (`NhanVien`) và chức vụ (`CongViec`) đang hoạt động (`TrangThai = 1`), quản lý phiên đăng nhập và đóng/dọn phiên sạch sẽ khi đăng xuất.
- **Đăng ký tài khoản:** Cho phép tự đăng ký tài khoản nhân viên mới (mặc định gắn chức vụ `CV03` — Nhân viên bán hàng đang hoạt động).
- **Phân quyền UI theo vai trò:** Tự động bật/tắt menu và danh sách lối tắt (`ListView`) trên `frmMain` theo `MaCV` (`CV01`–`CV05`).

> [!IMPORTANT]
> Phục vụ mục đích học tập/demo: cột `NhanVien.MatKhau` trong CSDL mẫu (`QuanLyCuaHangOto.sql`) lưu mật khẩu dạng văn bản thuần (`'123'`) chưa băm (hash), và phân quyền được kiểm soát ở tầng giao diện (`frmMain`). Không nên dùng nguyên cấu hình này cho môi trường sản xuất thực tế.

### 2. 🗂 Quản Lý Danh Mục
- **Quản lý Sản phẩm (Xe Ô tô - `DanhMucHang`):** Cập nhật mã xe, tên xe, hãng sản xuất, loại xe, số chỗ, màu sắc, đời xe, nước sản xuất, tình trạng, giá nhập, giá bán, thời gian bảo hành, hình ảnh xe (`Images\Oto\`), số lượng...
- **Quản lý Nhân viên (`NhanVien`):** Thông tin nhân viên, chức vụ, địa chỉ, số điện thoại, ngày sinh, trạng thái hoạt động (`TrangThai`), ẩn mật khẩu trên lưới/ô nhập liệu.
- **Quản lý Khách hàng (`KhachHang`):** Lưu trữ và tìm kiếm thông tin khách hàng mua xe.
- **Quản lý Nhà cung cấp (`NhaCungCap`):** Quản lý đối tác cung cấp xe.
- **Danh mục chung (thuộc tính kỹ thuật & chức vụ):**
  - Hãng sản xuất (`HangSX`), Thể loại xe (`TheLoai`), Đời xe (`DoiXe`), Màu sắc (`MauSac`), Nước sản xuất (`NuocSX`), Số chỗ ngồi (`SoChoNgoi`), Tình trạng xe (`TinhTrang`), Công việc/Chức vụ (`CongViec`).

### 3. 💼 Quản Lý Nghiệp Vụ
- **Quản lý Nhập hàng (`HoaDonNhap`, `ChiTietHoaDonNhap`):** Lập hóa đơn nhập xe từ Nhà cung cấp, tính tổng tiền/chiết khấu và cập nhật tăng số lượng tồn kho trong `SqlTransaction`.
- **Quản lý Bán hàng (`Hóa Đơn Bán` — lưu trên bảng `DonDatHang`, `ChiTietDonDatHang`):** Lập đơn bán xe cho Khách hàng, tính thuế, chiết khấu, đặt cọc và trừ số lượng tồn kho trong `SqlTransaction` có kiểm tra chống âm kho.
- **Xuất / In Hóa Đơn Excel:** Xuất hóa đơn nhập/bán ra file `.xlsx` qua Excel COM Interop và giải phóng tài nguyên COM sau khi xuất.

### 4. 📊 Báo Cáo & Thống Kê
- **Báo cáo Doanh thu (`frmBaoCaoDoanhThu`):** Thống kê doanh số bán hàng theo khoảng ngày/tháng/năm, theo Nhân viên hoặc Khách hàng, hiển thị biểu đồ cột và hỗ trợ xuất Excel.
- **Báo cáo Tồn kho (`frmBaoCaoTonKho`):** Thống kê lượng xe nhập và số lượng tồn thực tế theo khoảng thời gian hoặc Nhà cung cấp, hỗ trợ biểu đồ và xuất Excel.

### 5. ❓ Trợ Giúp & Thông Tin
- **Hướng dẫn sử dụng (`frmHuongDan`):** Hướng dẫn thao tác cơ bản trên phần mềm (bao gồm quy trình chuyển `TrangThai = 0` trước khi xóa bản ghi danh mục).
- **Thông tin phần mềm (`frmThongTin`):** Giới thiệu thông tin tác giả và phiên bản ứng dụng.

---

## 👥 Phân Quyền & Tài Khoản Mẫu

Cơ chế phân quyền được xác định theo **Mã Chức Vụ (`MaCV`)**. Script `QuanLyCuaHangOto.sql` tạo **16 bảng** và nạp sẵn 5 tài khoản mẫu tương ứng 5 vai trò:

> 🔑 **Mật khẩu mặc định (plaintext) cho tất cả tài khoản mẫu là:** `123`

| Tên Đăng Nhập | Tên Nhân Viên | Mã Chức Vụ | Chức Vụ (`TenCV`) | Quyền Hạn Trong Ứng Dụng |
| :---: | :--- | :---: | :--- | :--- |
| **`NV01`** | Nguyễn Văn Dũng | **CV01** | Giám đốc / Admin | **Toàn quyền hệ thống:** Mở tất cả danh mục (gồm danh mục chung), nghiệp vụ nhập/bán và báo cáo thống kê. |
| **`NV02`** | Trần Thị Mai | **CV02** | Kế toán | Xem và xuất **Báo cáo Doanh thu**, **Báo cáo Tồn kho** & biểu đồ. |
| **`NV03`** | Lê Hoàng Nam | **CV03** | Nhân viên bán hàng | Quản lý **Khách hàng**, **Sản phẩm**, lập **Hóa đơn bán hàng** (`DonDatHang`) & xem **Báo cáo doanh thu**. |
| **`NV04`** | Phạm Văn Khoa | **CV04** | Thủ kho | Quản lý **Nhà cung cấp**, **Sản phẩm**, lập **Hóa đơn nhập hàng** (`HoaDonNhap`) & xem **Báo cáo tồn kho**. |
| **`NV05`** | Vũ Đức Thắng | **CV05** | Nhân viên kỹ thuật | Quản lý **Sản phẩm** và 7 danh mục thuộc tính kỹ thuật (**Đời xe, Hãng sản xuất, Loại xe, Màu sắc, Nước sản xuất, Số chỗ ngồi, Tình trạng** — trừ Công việc). |

---

## 📁 Cấu Trúc Thư Mục Dự Án

```text
car-dealership-management-app/
├── .gitattributes                      # Cấu hình chuẩn hóa line-ending Git
├── .gitignore                          # Cấu hình bỏ qua file build/tạm của Visual Studio
├── BTLQuanLyBanOTo.sln                 # File Solution chính của dự án
├── QuanLyCuaHangOto.sql                # Script CSDL (16 bảng, khóa ngoại & dữ liệu mẫu)
├── README.md                           # Tài liệu hướng dẫn dự án
└── BTLQuanLyBanOTo/
    ├── App.config                      # File cấu hình ứng dụng & Chuỗi kết nối CSDL duy nhất
    ├── BTLQuanLyBanOTo.csproj          # File cấu hình project (.NET Framework 4.8 SDK-style)
    ├── Program.cs                      # Điểm khởi chạy ứng dụng (mở frmMain)
    ├── Properties/                     # AssemblyInfo.cs, Resources.resx, Settings.settings
    ├── Resources/                      # Tài nguyên ảnh bổ sung (avt.jpg)
    ├── Classes/                        # Các lớp xử lý dữ liệu và tiện ích
    │   ├── DataProcesser.cs            # Lớp kết nối, thực thi query & đọc ConnectionString
    │   └── Function.cs                 # Tiện ích hộp thoại xác nhận thoát form
    ├── Images/                         # Tài nguyên hình ảnh, biểu tượng & ảnh xe mẫu
    │   ├── HinhNen/                    # Ảnh nền giao diện
    │   ├── Icons/                      # Icon menu và chức năng
    │   └── Oto/                        # Ảnh sản phẩm ô tô (porsche.jpg, ...)
    ├── HeThong/                        # Form chức năng hệ thống (+ *.Designer.cs, *.resx)
    │   ├── frmDangNhap.cs              # Đăng nhập hệ thống
    │   ├── frmDangKy.cs                # Đăng ký tài khoản nhân viên (CV03)
    │   └── frmMain.cs                  # Form chính (MDI Parent & phân quyền UI)
    ├── DanhMuc/                        # Form quản lý danh mục (+ *.Designer.cs, *.resx)
    │   ├── frmSanPham.cs               # Quản lý Ô tô (DanhMucHang)
    │   ├── frmNhanVien.cs              # Quản lý Nhân viên (NhanVien)
    │   ├── frmKhachHang.cs             # Quản lý Khách hàng (KhachHang)
    │   ├── frmNhaCungCap.cs            # Quản lý Nhà cung cấp (NhaCungCap)
    │   └── DanhMucChung/               # Danh mục thuộc tính phụ & chức vụ
    │       ├── frmHangSanXuat.cs
    │       ├── frmLoaiXe.cs
    │       ├── frmDoiXe.cs
    │       ├── frmMauSac.cs
    │       ├── frmNuocSanXuat.cs
    │       ├── frmSoChoNgoi.cs
    │       ├── frmTinhTrang.cs
    │       └── frmCongViec.cs
    ├── NghiepVu/                       # Form xử lý giao dịch (+ *.Designer.cs, *.resx)
    │   ├── frmBanHang.cs               # Hóa đơn bán xe (DonDatHang) & xuất Excel
    │   └── frmNhapHang.cs              # Hóa đơn nhập xe (HoaDonNhap) & xuất Excel
    ├── BaoCaoThongKe/                  # Form báo cáo & biểu đồ (+ *.Designer.cs, *.resx)
    │   ├── frmBaoCaoDoanhThu.cs        # Thống kê doanh thu & Chart
    │   └── frmBaoCaoTonKho.cs          # Thống kê tồn kho & Chart
    └── TroGiup/                        # Form trợ giúp & thông tin (+ *.Designer.cs, *.resx)
        ├── frmHuongDan.cs
        └── frmThongTin.cs
```

---

## 💻 Hướng Dẫn Cài Đặt & Chạy Dự Án

### 1. Khởi Tạo Cơ Sở Dữ Liệu (CSDL)

Dự án đã có sẵn file script khởi tạo CSDL hoàn chỉnh: [QuanLyCuaHangOto.sql](QuanLyCuaHangOto.sql).

#### Cách thực hiện qua SQL Server Management Studio (SSMS):
1. Mở **SQL Server Management Studio (SSMS)** và kết nối vào SQL Server trên máy bạn.
2. Mở file [QuanLyCuaHangOto.sql](QuanLyCuaHangOto.sql) bằng SSMS (hoặc kéo thả file vào SSMS).
3. Nhấn phím **`F5`** (hoặc nút **Execute**).  
   *Script sẽ tự động tạo cơ sở dữ liệu `QuanLyCuaHangOto`, 16 bảng liên kết khóa ngoại và nạp sẵn toàn bộ dữ liệu mẫu để chạy thử nghiệm.*

*(Nếu sử dụng Docker SQL Server, bạn có thể chạy lệnh `sqlcmd` để thực thi file `QuanLyCuaHangOto.sql`).*

---

### 2. Cấu Hình Chuỗi Kết Nối (`App.config`)

Mở file [BTLQuanLyBanOTo/App.config](BTLQuanLyBanOTo/App.config) để kiểm tra:

```xml
<connectionStrings>
    <!-- Kết nối SQL Server cục bộ qua Windows Authentication (Mặc định) -->
    <add name="myConnectionString"
         connectionString="Data Source=.;Initial Catalog=QuanLyCuaHangOto;Integrated Security=True"
         providerName="System.Data.SqlClient" />
</connectionStrings>
```

> **Ghi chú:**
> - Giá trị `Data Source=.` đại diện cho SQL Server mặc định trên máy cục bộ. Nếu bạn dùng SQL Server có đặt tên instance riêng (ví dụ `.\SQLEXPRESS`), hãy đổi `Data Source=.\SQLEXPRESS`.
> - Nếu sử dụng tài khoản `sa` (ví dụ chạy SQL Server trên Docker — xem mẫu được ghi chú sẵn trong `BTLQuanLyBanOTo/App.config`), đổi sang:  
>   `Data Source=localhost,1433;Initial Catalog=QuanLyCuaHangOto;User Id=sa;Password=QuanLyOTo@2026;TrustServerCertificate=True;` *(thay mật khẩu `sa` thực tế trên máy bạn)*.
> - Toàn bộ các lớp truy cập dữ liệu lấy chuỗi kết nối từ `App.config` thông qua `DataProcesser.ConnectionString`, không cần sửa lại mã nguồn C#.

---

### 3. Khởi Chạy Ứng Dụng

> **Yêu cầu môi trường:** Hệ điều hành **Windows** có cài đặt **.NET Framework 4.8**, **SQL Server**, và **Microsoft Excel** (nếu sử dụng tính năng xuất hóa đơn/báo cáo Excel).

Bạn có thể chạy dự án bằng một trong các cách sau:

#### Cách 1: Chạy bằng Visual Studio (Khuyến nghị)
1. Mở file [BTLQuanLyBanOTo.sln](BTLQuanLyBanOTo.sln) bằng **Visual Studio 2019** hoặc **Visual Studio 2022**.
2. Nhấn phím **`F5`** (hoặc nút **Start**) để biên dịch và chạy chương trình.

#### Cách 2: Chạy trực tiếp từ VS Code / Terminal (trên Windows)
Mở Terminal tại thư mục gốc dự án và chạy:
```powershell
dotnet run --project BTLQuanLyBanOTo
```

#### Cách 3: Chạy trực tiếp file thực thi (`.exe`)
Sau khi build xong (`dotnet build BTLQuanLyBanOTo.sln`), file `.exe` nằm tại đường dẫn:
```text
BTLQuanLyBanOTo\bin\Debug\net48\BTLQuanLyBanOTo.exe
```
Click đúp vào file `.exe` để mở phần mềm.

---

## 📝 Liên Hệ & Đóng Góp

- **Dự án:** Hệ Thống Quản Lý Bán Ô Tô (`BTLQuanLyBanOTo`)
- **Tác giả:** nvdung250405
- **Repository:** [nvdung250405/car-dealership-management-app](https://github.com/nvdung250405/car-dealership-management-app)

---
*Chúc bạn có trải nghiệm tốt khi sử dụng và đánh giá dự án!* 🚀
