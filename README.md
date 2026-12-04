# Website soạn thảo văn bản ủy quyền – GitHub + Vercel

## Cấu trúc
- `index.html`: giao diện website.
- `api/generate.js`: backend Node.js trên Vercel, tạo DOCX/PDF.
- `fonts/`: font Noto Sans để PDF hiển thị tiếng Việt.
- `package.json`: thư viện cần cài.
- `vercel.json`: cấu hình Function.

## 1. Đưa mã nguồn lên GitHub
Tải toàn bộ thư mục này lên một GitHub repository. Không tải `.env`, file khóa riêng hoặc thông tin mật khẩu lên GitHub.

## 2. Kết nối Vercel
Import repository trong Vercel.
- Framework Preset: Other
- Root Directory: `./`
- Build Command: để trống
- Output Directory: để trống
- Install Command: `npm install` (hoặc để mặc định)

Vercel tự nhận diện các API trong thư mục `/api`.

## 3. Environment Variables
Vào Vercel → Project → Settings → Environment Variables, thêm:

### Bắt buộc
- `APP_PASSWORD`: mật khẩu truy cập trang web.

### Tùy chọn để lưu Google Drive và Google Sheets
- `GOOGLE_SERVICE_ACCOUNT_JSON`: toàn bộ nội dung JSON của khóa Service Account, nhập trên một dòng.
- `GOOGLE_DRIVE_FOLDER_ID`: ID thư mục Drive dùng lưu file.
- `GOOGLE_SHEET_ID`: ID bảng tính dùng ghi lịch sử.

Nếu chưa cấu hình Google, hệ thống vẫn tạo DOCX/PDF để tải trực tiếp. Nếu muốn lưu Google Drive/Sheets, cần bật Google Drive API và Google Sheets API trong Google Cloud, chia sẻ thư mục Drive và bảng tính cho email Service Account với quyền phù hợp. Tạo sheet tab tên `LichSu` và hàng tiêu đề:
Thời gian | Mã văn bản | Hình thức | Số người ủy quyền | Người được ủy quyền | ID Word | ID PDF

**Không đưa khóa Service Account lên GitHub hoặc vào mã frontend.** Chỉ lưu trong Environment Variables của Vercel.

Sau khi thêm/sửa Environment Variables, phải tạo deployment mới để thay đổi có hiệu lực.

## 4. Chạy thử tại máy tính (tùy chọn)
Cài Node.js 20+, sau đó:
```bash
npm install
npx vercel dev
```
Tạo file `.env.local` chỉ trên máy cá nhân:
```env
APP_PASSWORD=doi-mat-khau-nay
```
Không commit `.env.local`.

## 5. Bố cục chữ ký
File DOCX và PDF đều tạo 2 khu vực ký cạnh nhau:
- Bên trái: Người ủy quyền (tên tất cả người ủy quyền được liệt kê trong khu vực này).
- Bên phải: Người được ủy quyền.

## Lưu ý quan trọng
- Đây là mẫu kỹ thuật ban đầu. Nội dung giấy ủy quyền là nội dung mẫu để thay thế bằng mẫu được cơ quan duyệt.
- Cần kiểm tra bản DOCX/PDF thực tế, đặc biệt khi có nhiều người ủy quyền hoặc nội dung dài.
- Mật khẩu dùng chung chỉ là lớp kiểm soát truy cập cơ bản, không thay thế hệ thống tài khoản cá nhân/phân quyền nhiều cấp.
- Chức năng lưu Google là tùy chọn; tài khoản Service Account phải được cấp quyền vào đúng thư mục và bảng tính.
