# Changelog — Accounting Center

Mọi thay đổi đáng chú ý của dự án được ghi nhận tại đây theo chuẩn SemVer (`MAJOR.MINOR.PATCH`), đồng bộ với `APP_VERSION` trong `Code.js`, Git Tag và mô tả GAS Deployment `/exec`.

## [2.0.0] - 2026-12-26
### Added
- **Module Quản lý Công việc (Pha 1)** (`src/server/modules/tasks.js`, `src/client/features/tasks/Tasks.html`, bảng `DB_CONG_VIEC`, `DB_MAU_CONG_VIEC`, phân quyền RBAC `cong_viec`):
  - 4 menu con riêng biệt trên sidebar & thanh điều hướng dưới trên mobile: **Bảng điều khiển**, **Công việc**, **Lịch biểu**, **Cài đặt** (chỉ cấp quản lý).
  - 4 chế độ xem trong mục Công việc: **Kanban** (card chuẩn `shadcn`, hiển thị ưu tiên, mã việc, Mã KH + Tên KH, mô tả 2 dòng, checklist/tài liệu, hạn `DD/MM/YYYY`, tải 10 việc/cột + `Xem thêm`, cuộn dọc ẩn gọn), **Danh sách**, **Theo Khách hàng**, **Theo Nhân viên**.
  - **Lịch biểu** 2 cột (lịch tháng và danh sách công việc trong ngày) kèm tìm kiếm và bộ lọc.
  - **Bảng điều khiển & Báo cáo**: Khối *Việc của tôi hôm nay* (thu gọn được khi chụp màn hình báo cáo), bộ lọc đa chiều (Kỳ, Nhóm việc, Nhân viên, Khách hàng, Trạng thái), phân tích hiệu suất và xuất báo cáo **Excel 3 sheet** (`Tong_quan`, `Hieu_suat_NV`, `Chi_tiet_cong_viec`) cùng bản in/PDF.
  - **Tạo việc đơn lẻ & Tạo hàng loạt** (theo nhiều Khách hàng hoặc nhiều Nhân viên) từ **Mẫu công việc**, chọn kỳ nghiệp vụ linh hoạt (Tháng/Quý/Năm/Ngày phát sinh), ô chọn khách hàng có tìm kiếm, tự sinh tiêu đề gọn và trạng thái đang tải trên nút tạo.
  - **Chi tiết công việc dạng tiến trình**: Checklist và tài liệu theo từng bước, cảnh báo hoàn thành trễ hạn (`Trễ X ngày`), khóa trường lõi đối với việc được giao.
  - **Cài đặt công việc** bố cục 2 cột: Quản lý mẫu công việc, Tùy chọn hiển thị và bản xem trước cấu hình *Email tự động* (Sắp ra mắt).
  - **Đồng bộ 2 chiều với Trung tâm Thông báo**: Liên kết cảnh báo kê khai thuế (`TAX_TASKS`) với danh sách công việc và tự cập nhật tiến độ.
- **Nâng cấp Trung tâm Thông báo** (`Notifications.html`, `notifications.js`): Tách 2 pha cảnh báo sắp hết hạn / đã quá hạn, hiển thị tập trung trên mobile, menu thao tác `...` và sao chép nhanh thông báo gửi khách hàng.

### Changed
- **Tái cấu trúc thư mục dự án theo mô hình modular (`rootDir: "src"`)**: Phân tách `src/server/` (`Code.js`, `core/`, `modules/`) và `src/client/` (`Index.html`, `styles/`, `lib/`, `features/`), chuẩn hóa tên file HTML sang tiếng Anh.
- **Thiết kế lại giao diện Hóa đơn & Thanh toán trên mobile** (`317e2db`): Chuẩn hóa modal theo `shadcn/ui` và đồng bộ hóa đơn liên kết khách hàng.
- **Chuẩn hóa giao diện & hiển thị ngày**: Thống nhất định dạng `DD/MM/YYYY` đồng đều kích thước chữ, nổi bật hạn chót quá hạn kể cả khi đã hoàn thành, bỏ gạch ngang tiêu đề ở cột Hoàn thành, đồng bộ Light/Dark Mode theo `shadcn` (`bIkeymG`, `oklch`).

### Fixed
- Căn giữa icon mục Công việc khi thu gọn sidebar (kèm flyout menu con và badge quá hạn).
- Sửa vỡ layout checkbox chọn nhân viên tạo việc hàng loạt (`#cv-bnv-list`) và lỗi lọc combobox khách hàng khi chọn lại.
- Khắc phục hiển thị tiêu đề nhóm mục Cài đặt trên desktop & mobile và đồng bộ cập nhật Mã KH sang `DB_CONG_VIEC`.

## [1.0.0] - 2026-12-23
### Added
- Giao diện chuẩn hóa `shadcn/ui` (preset `bIkeymG`, Light/Dark Mode, responsive mobile).
- Hiển thị mã phiên bản Web App (`APP_VERSION` / `APP_BUILD_DATE` trong `Code.js`).
- Hồ sơ cá nhân (`HoSoCaNhan.html`), CCCD/giới tính, ảnh đại diện, VietQR và tab thông tin nhân sự.
- Trung tâm thông báo & cảnh báo tự động (`ThongBao.html`), checklist kê khai thuế, đồng bộ bộ lọc `Toàn CT` / `Của tôi`.
- Đăng nhập bằng Google OAuth 2.0 khóa theo phân quyền RBAC, kích hoạt tài khoản qua email, màn hình từ chối truy cập và khóa mục Hệ thống chỉ dành cho Admin.
- Lưu hàng loạt tài khoản dịch vụ số khách hàng (`KhachHang.html`) và nâng cấp quản lý công nợ / chi phí.
