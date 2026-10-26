# M365 Copilot Exporter 2.3.0

Tái cấu trúc mã nguồn theo module ES nhỏ, giữ nguyên cách sao lưu và hai luồng xóa.

- Build trực tiếp từ `src/` bằng Bun, không vá userscript lịch sử.
- Tách tiện ích ID/snapshot và lựa chọn thuần để sửa, kiểm tra từng phần dễ hơn.
- `DeleteCore` chỉ giữ selected direct/backup; `QuickPruneCore` quản lý mọi prune.
- Prune vẫn một Accept, không đọc nội dung và không backup. Selected-delete vẫn
  có review, hai xác nhận, kiểm tra thay đổi nội dung và backup tùy chọn.
- Chuẩn hóa biến thể giao thức đã hỗ trợ tại ranh giới, không nới phạm vi xóa,
  bỏ guard tài khoản hay tự gửi lại request không rõ kết quả.

## Cài hoặc cập nhật

Thay toàn bộ mã trong Tampermonkey bằng `M365-Copilot-Exporter-2.3.0.user.js`
hoặc `Copilot-2.3.0.txt` có nội dung giống hệt. Save, chỉ bật một exporter rồi
tải lại Copilot. ZIP chứa tài liệu và mã nguồn, không cần backend hoặc API key riêng.

## Kiểm chứng và giới hạn

Đạt 170/170 kiểm thử logic và 35/35 ca Chromium giả lập, cùng kiểm tra đóng gói,
checksum và 16 ảnh desktop/mobile. Xem `TEST-REPORT.md` trong repository/gói
phát hành cho lệnh và phạm vi. Bằng chứng giả lập không xác nhận quyền hoặc hành vi trên tenant thật.
Prune không tạo backup. Import/restore cục bộ không hoàn tác xóa trên server.
Archive không mã hóa và có thể chứa nội dung riêng, cần được giữ kín.
