# ISC4 Chat Exporter 3.1.1

## Capture tự tải đầy đủ chat hiện tại

Nút **Capture current tab** mặc định gọi full current-conversation API cho ChatGPT,
không cần nút Load full riêng. **Visible snapshot only** là lựa chọn rõ ràng để
lưu DOM; không tự dùng nó khi API lỗi. Provider khác vẫn báo phạm vi thực tế.

Sửa parser từng hủy cả conversation khi gặp tool execution_output,thoughts,
reasoning recap,image pointer nội bộ hoặc content_type mới. Nội dung có thể đọc
được giữ nguyên,thinking có loại riêng. Ảnh chưa tải/định dạng chưa hỗ trợ có
placeholder rõ;raw giữ bản gốc trong Backup library. Đây không phải tải binary
ảnh hoặc cam kết render mọi tool artifact. Role sai,cycle,identity mismatch vẫn
bị từ chối. Đọc active branch current_node,không quét lịch sử account.

## Notion tối giản

1. Paste API token, **Connect & check**: kiểm tra identity và quyền page.
2. Chọn/giữ destination, **Lock destination** để cố định input.
3. **Review & send**, kiểm tra preview rồi **Create Notion page**.

Import,token portal và browser discovery chuyển vào **Other Notion tools**.
Token chỉ giữ trong trusted browser-session storage,khóa đích giữ local.
401 xóa token,403/404 giữ token hợp lệ và hướng dẫn cấp page thay vì reconnect loop.
Read/write có timeout;POST mất response vẫn unknown,không retry tự động.

Kiểm tra read-only thực tế với credential người dùng cung cấp:token REST hợp lệ,
nhưng destination đã chọn trả404 object_not_found. Không sửa quyền hoặc tạo page
thật. Cần share đúng page với connection hoặc chọn page accessible; tên credential
hay việc MCP OAuth connected không chứng minh quyền REST destination.

## Cập nhật

Reload ISC4 trong `edge://extensions`/`chrome://extensions`,xác nhận3.1.1 rồi refresh
tab ChatGPT. Thư mục cài `dist/isc4-extension`;ZIP phải giải nén trước.
Không cần Console. Lỗi loader nay chỉ rõ stage session/conversation/response-parse.
Chưa xác minh loader trên URL riêng của người dùng vì browser attach chưa bật.

Kiểm chứng:254 module tests,26 unpacked-MV3/export scenarios và35M365 regression qua. Các ca send
Notion dùng network fixture;kiểm tra credential thật chỉ có GET,không ghi page.
UI main panel kiểm tra1440/390,sáng/tối. Báo cáo `TEST-REPORT.md` ghi rõ giới hạn.
