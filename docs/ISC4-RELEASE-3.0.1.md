# ISC4 Chat Exporter3.0.1 - capture errors and Notion destinations

- DOM collector chạy ở isolated world, không dùng helper JavaScript do trang thay.
- Collector trả error envelope để Chrome không làm mất exception khi serialize
  executeScript. Main-frame missing/error result có mã capture riêng; không đẩy
  undefined vào document parser rồi hiện lỗi schema gây hiểu nhầm.
- Kiểm tra ChatGPT với CSP/TrustedTypes, trang rỗng/loading và page-replaced helpers.
- Thêm Scan signed-in Notion, workspace/destination picker và bounded search theo
  phương pháp session metadata của folder gốc, không cần token chỉ để scan.
- Tách rõ browser-session discovery, API integration token và MCP OAuth.
- Notion MCP native đã OAuth và xác minh account/workspace ở chế độ đọc.

Cập nhật: tại `edge://extensions`/`chrome://extensions`, Reload ISC4 rồi refresh
tab ChatGPT/Notion trước khi Capture. Bản cài ở `dist/isc4-extension`; version phải
hiển thị3.0.1. Tắt userscript cũ nếu dùng M365 history tools.

Chưa xác minh trang ChatGPT/Cowork và private Notion scan trên phiên thật của
người dùng nếu BrowserSkill chưa được bật. Fixture không thay thế xác nhận đó.
Chưa gửi Notion write, import memory hay phát hành công khai bản sửa.
