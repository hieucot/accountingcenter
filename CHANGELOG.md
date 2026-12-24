# Changelog — Accounting Center

Mọi thay đổi đáng chú ý của dự án được ghi nhận tại đây theo chuẩn SemVer (`MAJOR.MINOR.PATCH`), đồng bộ với `APP_VERSION` trong `Code.js`, Git Tag và mô tả GAS Deployment `/exec`.

## [1.0.0] - 2026-12-23
### Added
- Giao diện chuẩn hóa `shadcn/ui` (preset `bIkeymG`, Light/Dark Mode, responsive mobile).
- Hiển thị mã phiên bản Web App (`APP_VERSION` / `APP_BUILD_DATE` trong `Code.js`).
- Hồ sơ cá nhân (`HoSoCaNhan.html`), CCCD/giới tính, ảnh đại diện, VietQR và tab thông tin nhân sự.
- Trung tâm thông báo & cảnh báo tự động (`ThongBao.html`), checklist kê khai thuế, đồng bộ bộ lọc `Toàn CT` / `Của tôi`.
- Đăng nhập bằng Google OAuth 2.0 khóa theo phân quyền RBAC, kích hoạt tài khoản qua email, màn hình từ chối truy cập và khóa mục Hệ thống chỉ dành cho Admin.
- Lưu hàng loạt tài khoản dịch vụ số khách hàng (`KhachHang.html`) và nâng cấp quản lý công nợ / chi phí.
