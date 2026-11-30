# ISC4 Chat Exporter 3.0.2

Sửa nhận dạng ChatGPT khi message dùng `data-turn` hoặc
`data-content-search-unit-key` thay cho `data-message-author-role`.
Các cấu trúc này được đối chiếu với collector trong folder tham khảo gốc;
regression có nội dung giả lập thất bại trước sửa và qua sau sửa. Không dùng
whole-page text fallback, không lấy sidebar làm hội thoại.

Thêm nút **Diagnose capture** cạnh Capture. Nút tải
`ISC4-capture-diagnostics.json` chứa version extension, provider, readyState,
số iframe và số phần tử theo selector cùng trạng thái visible/hidden/ignored.
Không thu nội dung chat, title, URL hội thoại, message ID, token, cookie hoặc
storage của trang. Không tự gửi file đi đâu; người dùng chọn gửi file chẩn đoán.

## Cập nhật

1. Mở `edge://extensions` hoặc `chrome://extensions`, Reload ISC4 và kiểm tra
   version **3.0.2**. Nếu dùng ZIP, giải nén gói mới rồi trỏ Load unpacked tới
   thư mục chứa `manifest.json`. Thư mục build là `dist/isc4-extension`.
2. Refresh tab ChatGPT, đợi nội dung hội thoại xuất hiện, chọn đúng tab trong
   workspace ISC4 và Capture.
3. Nếu vẫn lỗi, bấm **Diagnose capture** rồi gửi file JSON vừa tải. Không cần
   Console và không cần xuất nội dung hội thoại.

Kiểm chứng:242 test module qua; browser test chạy18 provider fixtures gồm hai
cấu trúc ChatGPT mới.20 kiểm tra unpacked MV3/export qua, gồm Capture data-turn
và tải diagnostics. Kiểm tra UI desktop/mobile ở hai theme. Chưa xác minh trên
URL hội thoại riêng của người dùng vì browser attach không khả dụng.

Không thay Notion/M365 workflow, không commit hoặc publish bản sửa.
