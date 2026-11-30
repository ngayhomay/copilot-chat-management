# ISC4 Chat Exporter 3.1.0

## ChatGPT full current conversation

**Load full conversation** dùng phiên đăng nhập ngay trong tab ChatGPT để đọc
`/api/auth/session` rồi GET `/backend-api/conversation/{id}`. Authorization/device
ID chỉ dùng trong hàm chạy tại tab, không trả ra UI/library/export. Không POST
send/delete, không tự retry. Route/response conversation ID phải trùng, không
redirect/partial response, giới hạn10MiB. Nếu API đổi hoặc không có quyền thì báo
lỗi thật, không gắn nhãn DOM partial thành full.

Message list hiển thị đường ancestor của `current_node`, không tự chọn nhánh mới
nhất. Toàn bộ mapping các nhánh khác giữ trong library raw và file **Backup library**; metadata ẩn không
chui vào readable content. Raw có thể chứa phần khác không được chọn, nên không
chia sẻ file backup full nếu chỉ muốn chia sẻ message đã chọn. **Export selected**
kể cả format ISC4 JSON chỉ xuất message chọn và bỏ raw.
Đây là toàn bộ response của một conversation, không scan toàn bộ lịch sử account.
ChatGPT /c/ thường và /g/.../c/ được hỗ trợ; share/temporary chat chưa có active
loader. Provider khác vẫn visible-only; M365 history tools là workflow riêng.

Diagnose v2 thêm số đếm riêng cho same-origin iframe/open shadow root để phân biệt
selector0 của top document. Không tự đọc nội dung cross-origin frame.

## Notion workflow

- Default parent `b566a857-6359-40cd-946c-cd058f6da033`, có Lock/Unlock lưu local.
- Connect xác minh token thật, Check connection và Check destination access.
- Preview chỉ mở sau kiểm tra;401 yêu cầu token mới,403/404 hướng dẫn cấp quyền.
- Token vẫn session-only. Lock không mất khi Disconnect hoặc restart.
- Create / renew token mở portal để người dùng tạo/copy; không tự lấy secret từ
  browser session/MCP. Xem [hướng dẫn](NOTION-CONNECTIONS.md).

## Cài và kiểm chứng

Reload ISC4 tại trang extensions, kiểm tra version3.1.0, refresh tab ChatGPT rồi
chọn **Load full conversation**, không phải Capture DOM cũ. Build ở
`dist/isc4-extension`. Gói ZIP cần giải nén trước Load unpacked.

251 module tests,24 unpacked MV3/export checks,35 M365 regression pass với fixture.
Sau fix cùng-client-token cuối,46 test Notion (có1regression mới) và24MV3 chạy lại qua;
full suite hiện252test, không chạy lại phần không đổi sau fix nhỏ cuối.
Đã thử shell có main,iframe nhưng0message selectors, loader lấy message API thành
công. Notion sử dụng network fixture, không tạo page thật. Endpoint ChatGPT/session
Notion trên tài khoản thật chưa được xác minh. Language server daemon không
reachable; không có tuyên bố typecheck. Không commit/publish.
