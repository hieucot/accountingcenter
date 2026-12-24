---
description: Quy tắc làm việc bắt buộc cho dự án Google Apps Script (clasp) Accounting Center
---

# Quy tắc dự án Accounting Center

- **Cấu trúc thư mục (`rootDir: "src"`)**: Toàn bộ mã nguồn GAS nằm trong `src/` — gồm `src/appsscript.json`, backend modular trong `src/server/` (`Code.js`, `core/`, `modules/`) và frontend trong `src/client/` (`Index.html`, `styles/`, `lib/`, `features/`).
- **Kiểm tra cú pháp & luôn chạy `clasp push` sau khi sửa code**: Sau khi hoàn thành mọi chỉnh sửa code (`src/server/**/*.js`, `src/client/**/*.html`, `src/appsscript.json`), phải kiểm tra cú pháp (JS + `<script>`/`<style>` trong HTML) rồi chạy `clasp push` để đồng bộ lên Google Apps Script (`@HEAD`) trước khi kết thúc phản hồi.
- **Một nguồn chuẩn `main` & an toàn Worktree**: Nhánh `main` tại `E:\project\accountingcenter` là nguồn chuẩn duy nhất. Trước khi sửa code trên worktree, kiểm tra xem `main` có đi trước không để đồng bộ (`git merge --ff-only main`). Không chạy `clasp push` song song từ nhiều worktree vì dự án dùng chung 1 Script ID (`@HEAD`).
- **Quản lý phiên bản (SemVer)**: Nguồn phiên bản duy nhất là `APP_VERSION` và `APP_BUILD_DATE` ở đầu `src/server/Code.js`. Không tự ý tăng version khi sửa nhỏ hoặc chưa chốt phát hành; chỉ tăng khi người dùng yêu cầu chốt bản release (đồng bộ 3 nơi: `src/server/Code.js`, Git Tag `vX.Y.Z`, mô tả GAS Deploy `/exec`).
- **Phân biệt `@HEAD` và `/exec`**: `clasp push` chỉ cập nhật bản nháp `@HEAD` (`/dev`); bản live `/exec` (`AKfycbzwqpNmcWTKT6MDMhwNaM1XqbM771JUoo_YKd6fgFbDC3oNjxxZZf_a_pjwoGKCG2aiNQ`) chỉ nhận thay đổi khi nâng New version / chạy `clasp deploy -i`.
- **An toàn Git**: Không tự ý commit, push lên `origin/main`, gắn tag, hay xóa worktree/nhánh khi người dùng chưa yêu cầu rõ.
- **Chuẩn UI/CSS**: Khi chỉnh giao diện, tuân thủ skill `shadcn` (preset `bIkeymG`, token `oklch`, hỗ trợ Light/Dark Mode, responsive mobile, không dùng ký tự chấm giữa `·` làm phân cách).
