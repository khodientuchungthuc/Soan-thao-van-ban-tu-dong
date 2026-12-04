# Website soạn thảo văn bản – GitHub + Vercel

## Chức năng
- Chọn loại giấy tờ: Giấy ủy quyền, Đơn tường trình, Bản cam kết.
- Giấy ủy quyền: một người hoặc nhiều người (2–20 người) ủy quyền cho một người.
- Tự động điền thông tin cá nhân vào mẫu.
- Xuất Word (.docx) và PDF để in.
- Hai khu vực chữ ký đặt cạnh nhau đối với giấy ủy quyền.
- Tùy chọn lưu bản Word/PDF vào Google Drive và ghi lịch sử vào Google Sheets.

## Cấu trúc
- `index.html`: giao diện website.
- `api/generate.js`: backend Vercel tạo DOCX/PDF.
- `fonts/`: font hỗ trợ tiếng Việt cho PDF.
- `package.json`: thư viện Node.js.
- `vercel.json`: cấu hình Vercel.

## Triển khai
1. Đưa toàn bộ nội dung thư mục lên GitHub, bảo đảm `index.html` ở thư mục gốc.
2. Import repository trong Vercel.
3. Framework Preset: Other; Root Directory: `./`; Build Command và Output Directory để trống.
4. Vercel tự cài thư viện từ `package.json` và nhận diện API trong `/api`.
5. Không cần APP_PASSWORD. Website mở trực tiếp, không có màn hình đăng nhập.

## Lưu Google Drive/Sheets (tùy chọn)
Nếu cần lưu file vào Drive và ghi lịch sử vào Sheets, thiết lập Environment Variables trong Vercel:
- `GOOGLE_SERVICE_ACCOUNT_JSON`: nội dung JSON khóa Service Account (chỉ lưu ở Vercel, tuyệt đối không commit lên GitHub).
- `GOOGLE_DRIVE_FOLDER_ID`: ID thư mục Drive.
- `GOOGLE_SHEET_ID`: ID bảng tính.

Bật Google Drive API và Google Sheets API trong Google Cloud. Chia sẻ thư mục Drive và bảng tính cho email Service Account. Tạo tab `LichSu` với hàng tiêu đề: Thời gian | Mã văn bản | Loại giấy tờ | Số người ủy quyền | Người liên quan | ID Word | ID PDF.

Nếu không cấu hình các biến Google, người dùng vẫn tải được Word và PDF trực tiếp. Sau khi thêm/sửa Environment Variables, triển khai lại dự án.

## Bảo mật và lưu ý
- Không yêu cầu mật khẩu truy cập theo yêu cầu. Vì website công khai, bất kỳ ai có đường dẫn đều có thể gửi yêu cầu tạo file; cân nhắc giới hạn sử dụng/rate limit nếu triển khai rộng.
- Thông tin CCCD và nơi cư trú là dữ liệu cá nhân. Không lưu các dữ liệu này vào Google Sheets lịch sử. Hạn chế lưu file trên Drive và cấp quyền truy cập tối thiểu.
- Đây là mẫu kỹ thuật ban đầu, không thay thế mẫu biểu chính thức của cơ quan. Cần đối chiếu, chỉnh sửa nội dung và thể thức theo mẫu đã được phê duyệt trước khi sử dụng.
- Kiểm tra file đầu ra với nội dung dài và danh sách nhiều người trước khi in chính thức.
- [README-CAP-NHAT.txt](https://github.com/user-attachments/files/35860368/README-CAP-NHAT.txt)
# Bản cập nhật website soạn thảo văn bản

## Các tệp trong gói
- `index.html`: giao diện cập nhật.
- `api/generate.js`: tạo DOCX/PDF và tùy chọn lưu Google Drive/Sheets.

## Cách triển khai
1. Sao lưu repository cũ.
2. Thay `index.html` ở thư mục gốc bằng file trong gói.
3. Thay `api/generate.js` trong thư mục `api`.
4. Giữ nguyên `package.json`, `vercel.json` và thư mục `fonts` của repository cũ.
5. Commit/push lên GitHub; Vercel sẽ tự triển khai.

Không thay đổi các biến môi trường Google đang có. Nếu chưa cấu hình Google Drive/Sheets, chức năng tải Word/PDF vẫn hoạt động như mô tả trong README của repository.

## Kiểm thử trước khi sử dụng
- Thử Giấy ủy quyền: Một người và Nhiều người.
- Thử Đơn tường trình và cam kết: Một người và Nhiều người.
- Mở cả DOCX và PDF để kiểm tra dấu tiếng Việt, xuống dòng, vị trí đoạn cam kết và chữ ký.

