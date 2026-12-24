---
name: accounting-release
description: >-
  Runbook quản lý Worktree, chốt phiên bản (SemVer), cập nhật CHANGELOG.md,
  commit/merge về main, gắn Git Tag, push GitHub, cập nhật GAS /exec deployment
  và dọn dẹp worktree cho dự án Accounting Center. Sử dụng khi người dùng yêu cầu
  đồng bộ main, chốt phiên bản (release vX.Y.Z), deploy Web App hoặc dọn worktree/nhánh cũ.
---

# Accounting Center — Quy trình Worktree, Phiên bản & Phát hành

## Thông số cố định của dự án
- **Main repo (`main`):** `E:\project\accountingcenter`
- **Worktrees root:** `C:\Users\Admin\.gemini\antigravity\worktrees\accountingcenter\`
- **Nguồn phiên bản duy nhất:** `src/server/Code.js` (`* Version:`, `APP_VERSION`, `APP_BUILD_DATE`)
- **GAS Deployment `/exec` ID:** `AKfycbzwqpNmcWTKT6MDMhwNaM1XqbM771JUoo_YKd6fgFbDC3oNjxxZZf_a_pjwoGKCG2aiNQ`

## Quy tắc SemVer
- `MAJOR` (`x.0.0`): Thay đổi lớn cấu trúc Sheet/DB hoặc kiến trúc không tương thích ngược.
- `MINOR` (`1.x.0`): Thêm chức năng/module mới tương thích ngược.
- `PATCH` (`1.0.x`): Sửa lỗi, tinh chỉnh UI nhỏ, tối ưu.

## 1. Đồng bộ Worktree trước khi làm chức năng mới
Kiểm tra trạng thái `main` và kéo về worktree hiện tại:
```powershell
git -C E:\project\accountingcenter status -s
git -C E:\project\accountingcenter pull origin main
git merge --ff-only main
```
Nếu `E:\project\accountingcenter` có thay đổi chưa commit, báo người dùng trước khi thao tác.

## 2. Chốt phiên bản (Release `vX.Y.Z`)
Chỉ thực hiện khi người dùng yêu cầu chốt bản phát hành:
1. Cập nhật 3 dòng đầu trong `src/server/Code.js`:
   - `* Version: X.Y.Z`
   - `var APP_VERSION = "X.Y.Z";`
   - `var APP_BUILD_DATE = "YYYY-MM-DD";`
2. Thêm mục mới ở đầu `CHANGELOG.md` với ngày và danh sách thay đổi chính.
3. Kiểm tra cú pháp (toàn bộ `src/server/**/*.js` bằng `node -c` và kiểm tra `<script>`/`<style>` trong `src/client/**/*.html`), quét nhanh diff để đảm bảo không lọt secret/key cứng.
4. Chạy `clasp push` để đồng bộ lên GAS `@HEAD`.
5. Commit trên nhánh làm việc, gộp fast-forward vào `main`, gắn tag và push:
```powershell
git add -A
git commit -m "chore(release): vX.Y.Z - <tom tat>"
git -C E:\project\accountingcenter merge --ff-only <ten-nhanh>
git -C E:\project\accountingcenter tag -a vX.Y.Z -m "Release vX.Y.Z - <tom tat>"
git -C E:\project\accountingcenter push origin main --tags
```
6. Nếu người dùng yêu cầu cập nhật luôn bản live `/exec`:
```powershell
clasp deploy -i AKfycbzwqpNmcWTKT6MDMhwNaM1XqbM771JUoo_YKd6fgFbDC3oNjxxZZf_a_pjwoGKCG2aiNQ -d "vX.Y.Z - <tom tat>"
```
Nếu không, nhắc người dùng chọn **New version → Deploy** trong Apps Script với mô tả `vX.Y.Z - <tom tat>`.

## 3. Dọn dẹp Worktree & Nhánh cũ
Trước khi xóa, luôn kiểm tra:
```powershell
git worktree list
git branch --merged main
git branch --no-merged main
```
Chỉ xóa sau khi người dùng xác nhận (không xóa `main` hay worktree đang mở):
```powershell
git worktree remove C:/Users/Admin/.gemini/antigravity/worktrees/accountingcenter/<ten-nhanh>
git worktree prune
git branch -d <ten-nhanh>
```
*(Dùng `--force` và `-D` chỉ khi người dùng xác nhận bỏ các thay đổi chưa gộp.)*
