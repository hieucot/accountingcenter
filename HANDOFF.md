# Tài liệu Bàn giao Dự án — Accounting Center (Google Apps Script)

> **Cập nhật lần cuối**: `2026-12-15 17:55 (GMT+7)`
> **Trạng thái GAS**: Đã `clasp push` thành công **13 files** lên Google Apps Script (`16:52:45 15/12/2026`), khớp 100% với code trên nhánh Git `apply_shadcn_ui_theme`.

---

## 1. Thông tin định danh & Môi trường

- **Tên dự án**: **Accounting Center** (Hệ thống quản lý biểu phí, thu nợ, công nợ, chi phí, khách hàng, nhân viên & phân quyền RBAC chạy trên Google Apps Script `HtmlService` + Google Sheets + Google Drive).
- **GAS Script ID** (`.clasp.json`):
  ```text
  194ZZuiG744uABzvuhg_1H40qD6YM71HFJO32UmgOlPOyeqsQLEvYivnF
  ```
- **Trạng thái Git hiện tại**:
  - Nhánh làm việc mới nhất: **`apply_shadcn_ui_theme`**
  - Các commit mới nhất trên nhánh `apply_shadcn_ui_theme`:
    - `2b7d9d0` — `feat(ui): unify shadcn/ui bIkeymG design system, anti-slop polish, SVG dashboard chart, and dark mode`
    - `8381d7b` — `chore: sync latest 13 GAS files and shadcn skill from update_thu_no_hang_muc`
    - `6acb21e` —*(base từ `master`)* `feat(bieu-phi): searchable bank select with logo, qr preview fix, clickable invoice num, compact payment history with action menu, and paste UNC image support for edit and advance payment`
  - **Lưu ý khi chuyển sang máy khác**:
    1. Repo hiện tại trên máy cũ (`E:/project/accountingcenter` + các worktrees) **chưa gắn Git remote** (`git remote -v` trống).
    2. **Cách 1 (Đầy đủ nhất — Khuyên dùng)**: Push nhánh `apply_shadcn_ui_theme` lên GitHub/GitLab cá nhân (hoặc copy folder repo), sau đó clone ở máy mới để giữ nguyên lịch sử Git, `AGENTS.md`, `.claspignore`, `skills-lock.json` và bộ skills trong `.agents/skills/` (`shadcn`, `design-taste-frontend`, `migrate-radix-to-base`, `code-review`). Khi qua máy mới chỉ cần `clasp login` là push tiếp được ngay.
    3. **Cách 2 (Chỉ kéo từ GAS về bằng `clasp`)**:
       ```bash
       mkdir accountingcenter && cd accountingcenter
       clasp login
       clasp clone 194ZZuiG744uABzvuhg_1H40qD6YM71HFJO32UmgOlPOyeqsQLEvYivnF
       ```
       *(Lưu ý: `clasp clone` sẽ tải đủ 13 file GAS đang chạy thực tế, sau đó copy thêm file `AGENTS.md`, `.claspignore` và `HANDOFF.md` này vào thư mục dự án).*

---

## 2. Quy tắc bắt buộc khi làm việc (`AGENTS.md` & Chuẩn UI)

### 2.1. Quy trình kiểm tra & `clasp push` (`AGENTS.md`)
1. **Kiểm tra cú pháp bắt buộc trước khi push**:
   - Kiểm tra JS phía server: `node -c Code.js` và `node -c Claude.js`.
   - Kiểm tra cân bằng thẻ `<style>` / `<script>` và parse thử toàn bộ khối `<script>` inline bằng `vm.Script` cho 10 file `.html`.
2. **Luôn chạy `clasp push`** sau khi hoàn tất mọi chỉnh sửa code (`.js`, `.html`, `appsscript.json`) và xác nhận output trả về đúng **`Pushed 13 files`** trước khi kết thúc phản hồi.
3. **Không tạo file tạm / ảnh chụp màn hình / preview HTML trong thư mục dự án**: `.claspignore` đã chặn `**/*.md`, `.agents/**`, `.taste-skill/**`, `node_modules/**`, `skills-lock.json`, nhưng nếu sinh file `.html`/`.js` nháp trong workspace thì `clasp push` sẽ đẩy nhầm lên GAS. Mọi file preview/test phải đặt ở thư mục tạm ngoài workspace.

### 2.2. Hệ thống thiết kế UI (`shadcn/ui` preset `bIkeymG` + Anti-Slop `app-screens`)
- **Preset `bIkeymG`**:
  - `style: vega`, `baseColor: neutral`, `theme: neutral`, `chartColor: neutral`, `iconLibrary: lucide`, `font: Inter`, `radius: 0.625rem`, hệ màu **`oklch`** cho cả `:root` (Light Mode) và `html.dark` (Dark Mode).
- **Kỷ luật Anti-Slop (`achromatic-ledger` / `design-taste-frontend`)**:
  - Bề mặt phẳng với viền `1px solid var(--border)`; **tuyệt đối không dùng `box-shadow`** trên card/input/button ở trạng thái nghỉ (chỉ dùng `var(--shadow-overlay)` / `var(--shadow-popover)` cho Dialog, Popover, Dropdown, Toast và ghi `/* taste-skill-ignore */`).
  - **Không dùng** `linear-gradient`, **không dùng** `backdrop-filter`, **không dùng** `transition: all` (chỉ định rõ thuộc tính transition).
  - **Không dùng mã màu hex cứng** hay màu xanh/tím mặc định Tailwind (`#3b82f6`, `#1d4ed8`, `#7c3aed`, `#6d28d9`) trong giao diện ứng dụng. Sử dụng đầy đủ biến token trong `Styles.html`:
    - Nền & chữ: `var(--background)`, `var(--foreground)`, `var(--card)`, `var(--popover)`, `var(--primary)`, `var(--secondary)`, `var(--muted-bg)`, `var(--muted-foreground)`, `var(--accent-bg)`, `var(--border)`, `var(--rule)`, `var(--input)`, `var(--ring)`.
    - Tài chính & trạng thái: `var(--positive)`, `var(--warning)`, `var(--destructive)`, và bộ pill/badge `var(--pill-ok-bg / -ink / -border)`, `var(--pill-warn-bg / -ink / -border)`, `var(--pill-err-bg / -ink / -border)`, `var(--pill-mute-bg / -ink / -border)`. *(Chú ý hậu tố chữ của pill là `-ink`, không phải `-fg`)*.
    - Biểu đồ: dùng thang đơn sắc `var(--chart-1)`..`var(--chart-5)` (`chartColor: neutral`).
  - **Không dùng emoji** (`📎`, `📁`, `✓`, v.v.) làm icon giao diện — luôn dùng inline SVG chuẩn Lucide (`stroke-width="1.75"` hoặc `"2"`).
  - **Cỡ chữ tối thiểu**: Không có text nào dưới **`11px`** (text phụ `11–12px`, dữ liệu bảng `13–14px`, số liệu `tabular-nums` canh phải).
  - **Bảo toàn mẫu in/xuất A4 & mã QR**: Mọi vùng giấy in/xuất PDF hoặc ảnh PNG (`.print-paper`, `.bp-print-sheet` trong `HoaDonCreate.html` và `#cn-send-sheet` trong `CongNo.html`, cùng hộp QR `#inv-qr-box` trong `HoaDon.html`) **bắt buộc giữ nền trắng `#ffffff` và chữ tối màu** kể cả khi ứng dụng đang ở Dark Mode.

---

## 3. Cấu trúc 13 File đang đồng bộ trên Google Apps Script

| File | Vai trò chính |
| :--- | :--- |
| `appsscript.json` | Manifest của GAS (timezone, scopes Sheets/Drive/External request). |
| `Code.js` | Toàn bộ API backend (`apiBootstrap`, `apiGetDashboard`, CRUD Khách hàng, Biểu phí/Hóa đơn, Thu nợ, Công nợ, Chi phí + upload Drive, Nhân viên, Hoa hồng, RBAC & Session, Lưu trữ cuối năm, Audit Log). |
| `Claude.js` | Tích hợp AI / hỗ trợ xử lý thông minh phía server. |
| `Index.html` | Khung HTML chính: script chống chớp Dark Mode (no-FOUC) trong `<head>`, Sidebar tiếng Việt, Breadcrumb Topbar + nút `#btn-theme-toggle`, trang **Tổng quan** (Overview / Phân tích / Báo cáo), trang **Tài khoản NH**, **Thông tin DN**, **Hệ thống** (Nhật ký & Lưu trữ), Modal Đăng nhập/Khởi tạo Admin, và các lệnh `<?!= include('...') ?>`. |
| `Styles.html` | Nguồn chân lý CSS duy nhất cho hệ thống token `shadcn/ui bIkeymG` (`:root` & `html.dark`), layout shell, `.kpi-strip` (4 cột & `.cols-3`), `.seg`, `.dash-period-bar`, `.svg-chart-*`, bảng `.data`, `.th-group`/`.th-sub`, `.pill`/`.badge`, `.ui-dialog`, `.ui-alert`, `.print-paper`. |
| `AppUtils.html` | Tiện ích dùng chung phía client (`esc`, `fmtDateVN`, `moneyFull`, `fmtCompactVND`, `computePeriodRange`, phân trang, upload/paste ảnh chứng từ, `createCommissionController`, skeleton, kiểm tra quyền `AppUtils.can()`). |
| `JavaScript.html` | Logic core phía client: `window.UI` (toast/confirm), `window.SheetsAPI`, quản lý session/auth `AC_AUTH`, điều hướng `showPage` + cập nhật Breadcrumb, chuyển Dark/Light `toggleTheme()`, logic Dashboard (`renderDashboard`, biểu đồ cột SVG `renderSvgMonthlyChart_`, bảng Phân tích 11 cột, báo cáo hoa hồng), quản lý Tài khoản NH, Thông tin DN, Audit Log & Archive. |
| `HoaDon.html` | Module **Bán hàng**: 2 tab **Hóa đơn** & **Thu nợ**, lọc đa tiêu chí, thu tiền đơn lẻ / hàng loạt / tạm ứng / gán tạm ứng, chia hoa hồng nhiều nhân viên, lịch sử thu tiền, xem trước biểu phí + VietQR, xuất Excel/PDF. |
| `HoaDonCreate.html` | Màn hình **Tạo / Sửa Biểu phí (Hóa đơn)** + bản xem trước trang in A4 `.bp-print-sheet.print-paper` (hỗ trợ hóa đơn lẻ, hóa đơn nhóm và tách hóa đơn theo nhóm KH). |
| `CongNo.html` | Module **Quản lý Công nợ**: tổng hợp phát sinh đầu kỳ / trong kỳ / cuối kỳ, lọc theo KH & nhóm KH, xem chi tiết sổ cái và xuất phiếu báo nợ A4 (`#cn-send-sheet.print-paper` xuất ảnh PNG / in). |
| `ChiPhi.html` | Module **Quản lý Chi phí**: chuẩn hóa kỳ `YYYY-MM`, tính và lọc theo `ngay_chi`, quản lý danh mục chi phí, sao chép chi phí định kỳ tháng trước, trung tâm chứng từ Google Drive (`AccountingCenter_ChungTuChiPhi/YYYY/MM` — upload/xem/xóa nhiều file). |
| `KhachHang.html` | Module **Khách hàng & Nhóm KH**: hồ sơ KH, lọc & ẩn/hiện cột, theo dõi / bỏ theo dõi, gán nhóm, quản lý danh sách tài khoản thuế/BHXH/ngân hàng của từng KH, lịch sử giao dịch. |
| `NhanVien.html` | Module **Nhân viên**: hồ sơ nhân sự, cấp tài khoản đăng nhập & cấu hình ma trận phân quyền chi tiết theo từng module (`ADMIN`, `KE_TOAN`, `CUSTOM`), theo dõi hoa hồng. |

---

## 4. Tóm tắt những gì đã hoàn thành gần nhất

1. **Nghiệp vụ Backend & Dữ liệu**:
   - **Chi phí**: Chuẩn hóa kỳ `YYYY-MM`, tổng hợp & lọc theo `ngay_chi`, upload/xem/xóa nhiều chứng từ trên Google Drive (`AccountingCenter_ChungTuChiPhi/YYYY/MM`), chuẩn hóa hiển thị tài khoản chi.
   - **Thu nợ & Hóa đơn**: Bổ sung cột hạng mục thu nợ (`KE_TOAN`, `GPKD`, `HOA_HONG`, `THU_KHAC`), tự động chọn STK nhận tiền đã lưu theo hóa đơn (cho phép đổi lại), xóa bỏ file `BieuPhi.html` dư thừa.
   - **Dashboard & Phân tích**: Bộ lọc kỳ thống nhất mặc định cả năm (`01/01/YYYY` – `31/12/YYYY`) kèm preset `Năm nay` / `Quý này` / `Tháng này`; so sánh YoY có đảo chiều ngữ nghĩa cho Chi phí (chi phí giảm = tích cực); tab **Phân tích** thống kê theo tháng trên 7 hạng mục (`Chi BHXH`, `Chi Lương`, `Chi Thuế`, `GPKD`, `Hoa hồng`, `Kế toán`, `Thu khác`) + Tổng thu / Tổng chi / Chênh lệch.
2. **Đồng bộ toàn diện UI `shadcn/ui bIkeymG` + Dark Mode**:
   - Chuyển toàn bộ 10 màn hình sang hệ token `oklch` phẳng 1px, dọn sạch 100% hex cứng / gradient / blur / resting shadow / emoji UI / chữ `< 11px`.
   - Bổ sung **Dark Mode thực sự** (`toggleTheme()`, lưu `localStorage.ac_theme`, đồng bộ `html.dark`) trong khi vẫn giữ nguyên giấy trắng A4 khi in/xuất biểu phí & thông báo công nợ.
   - Đã vượt qua toàn bộ bài kiểm tra tự động:
     - Cú pháp JS & 10 file HTML: `ALL_SCRIPTS_AND_STYLES_OK (10 files)`.
     - Anti-slop static lint (`lint.mjs --app`): **`0 FAIL`**.
     - Real-browser visual inspection (`inspect.mjs --app` ở `1440px`, `768px`, `390px` + chụp kiểm tra Light/Dark các trang con): **`0 FAIL`**, `Console errors: []`.

---

## 5. Lệnh kiểm tra nhanh trên máy mới

### Kiểm tra cú pháp toàn bộ `.js` và `.html` (chạy được trên mọi HĐH có Node.js)
```bash
node -c Code.js && node -c Claude.js && node -e "const fs=require('fs'),vm=require('vm');const files=['Index.html','Styles.html','JavaScript.html','AppUtils.html','ChiPhi.html','CongNo.html','HoaDon.html','HoaDonCreate.html','KhachHang.html','NhanVien.html'];let err=0;for(const f of files){const s=fs.readFileSync(f,'utf8');const so=(s.match(/<style\b/gi)||[]).length,sc=(s.match(/<\/style>/gi)||[]).length;if(so!==sc){console.error(f+': unbalanced style '+so+'/'+sc);err++;}const jo=(s.match(/<script\b/gi)||[]).length,jc=(s.match(/<\/script>/gi)||[]).length;if(jo!==jc){console.error(f+': unbalanced script '+jo+'/'+jc);err++;}const re=/<script\b[^>]*>([\s\S]*?)<\/script>/gi;let m,idx=0;while((m=re.exec(s))!==null){idx++;try{new vm.Script(m[1],{filename:f+'#script'+idx});}catch(e){console.error(f+'#script'+idx+': '+e.message);err++;}}}if(err)process.exit(1);console.log('ALL_SCRIPTS_AND_STYLES_OK ('+files.length+' files)');"
```
*(Nếu dùng Windows PowerShell 5.1, thay `&&` bằng `;`)*.

### Chạy Anti-Slop Linter (nếu giữ thư mục `.agents/skills/design-taste-frontend`)
```bash
node .agents/skills/design-taste-frontend/scripts/lint.mjs --app Index.html Styles.html AppUtils.html ChiPhi.html CongNo.html HoaDon.html HoaDonCreate.html KhachHang.html NhanVien.html JavaScript.html
```

### Đồng bộ lên Google Apps Script
```bash
clasp push
```

---

## 6. Prompt mẫu để dán vào phiên làm việc mới trên máy khác

> Copy đoạn dưới đây dán vào đầu cuộc trò chuyện mới để AI nắm đầy đủ ngữ cảnh ngay lập tức:

```markdown
Mình chuyển từ máy khác sang để tiếp tục làm việc trên dự án Google Apps Script (`clasp`) **Accounting Center** (GAS Script ID: `194ZZuiG744uABzvuhg_1H40qD6YM71HFJO32UmgOlPOyeqsQLEvYivnF`, nhánh mới nhất `apply_shadcn_ui_theme`).

Hãy đọc file `AGENTS.md` và `HANDOFF.md` trong workspace trước khi bắt đầu. Lưu ý các quy tắc bắt buộc:
1. Sau mọi chỉnh sửa code (`.js`, `.html`, `appsscript.json`), luôn kiểm tra cú pháp (`node -c Code.js`, `node -c Claude.js`, kiểm tra cân bằng `<style>`/`<script>` và `vm.Script` cho các file HTML sửa đổi) rồi chạy `clasp push` (đảm bảo push đúng 13 files GAS, không sinh file nháp `.html`/`.js` trong workspace).
2. Mọi chỉnh sửa giao diện tuân thủ hệ token `shadcn/ui` preset `bIkeymG` (`vega` / `neutral` / `Inter` / `oklch`, hỗ trợ cả Light Mode và `html.dark` Dark Mode) trong `Styles.html` + kỷ luật anti-slop `app-screens`: phẳng viền 1px, không resting `box-shadow`, không `linear-gradient`, không `backdrop-filter`, không mã màu hex cứng hay xanh/tím mặc định Tailwind, không emoji làm icon UI (dùng Lucide SVG), cỡ chữ >= 11px, và giữ nguyên nền giấy trắng `#ffffff` cho các mẫu in/xuất A4 (`.print-paper` / `.bp-print-sheet`) & hộp QR (`#inv-qr-box`).

Yêu cầu tiếp theo của mình:
[GHI YÊU CẦU MỚI CỦA BẠN TẠI ĐÂY]
```
