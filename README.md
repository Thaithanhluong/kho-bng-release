# Kho BNG

Mã phát hành cho Google Sheets. Mỗi file trong src có SHA-256 trong release.json. Không cần tài khoản GitHub.

## Cài trên bản sao có sẵn trình cập nhật

1. Mở Kho BNG → Bảng điều khiển → Cập nhật phần mềm → Hướng dẫn cấp quyền.
2. Bật Google Apps Script API trong [cài đặt tài khoản](https://script.google.com/home/usersettings) và dự án Google Cloud liên kết. Nếu cần, liên kết dự án Cloud tiêu chuẩn có cấu hình OAuth và bật Google Drive API.
3. Kiểm tra cập nhật và bật lịch. Chỉ một tài khoản nên bật lịch trên mỗi Sheet. Chỉ cấp quyền script.projects cho mã và người chỉnh sửa mà bạn tin tưởng.

## Nâng cấp từ bản cũ

Sao lưu trước. Mở Apps Script, bật hiển thị appsscript.json trong Cài đặt dự án. Chép src/appsscript.json vào manifest và thêm src/AutoUpdater.gs. Chạy bngInstallNow, cấp quyền rồi tải lại Sheet. Các file trùng tên sẽ bị thay thế, bao gồm manifest. Code cũ được lưu trong Drive của người cập nhật. Khôi phục mã không phục hồi dữ liệu Sheet.
