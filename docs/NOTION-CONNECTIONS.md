# Notion: ba kết nối khác nhau

## Phiên trình duyệt giống folder gốc

Folder4.5.1 lấy destination metadata từ phiên Notion trong cùng browser profile.
Nó không liệt kê các profile Chrome/Edge và không crawl toàn bộ workspace.
`getWebClipperData` trả workspaces cùng trang/database có sẵn hoặc gần đây;
`searchWebClipperPages` tìm tối đa20 kết quả mỗi lần, không có vòng cursor.

ISC43.0.1 có **Scan signed-in Notion**, Workspace và destination picker riêng.
Mở Notion trong cùng trình duyệt, đăng nhập rồi Scan; cấp quyền origin khi được hỏi.
Chọn workspace hoặc tìm tên destination, sau đó chọn để điền parent page ID.
Metadata cache có nhãn chưa xác minh lại account; Refresh/Scan dùng session hiện tại.

Implementation mới gọi endpoint đọc metadata ngay trong tab Notion, gửi cookie
theo same-origin browser session. Nó không đọc/đưa cookie ra extension UI và không
giả Origin/extension ID như các rule của nguồn. Đây vẫn là private WebClipper
compatibility, không phải API công khai. Nếu Notion không hỗ trợ request hiện tại,
công cụ báo lỗi thật, không bịa danh sách profile. Kiểm thử fixture không chứng
minh server hiện tại chấp nhận endpoint trên tài khoản của bạn.

## API integration để đọc/ghi nội dung

### Workflow từ 3.1.1

Luồng chính chỉ gồm token + **Connect & check**, destination + lock, **Review & send**.
Connect kiểm tra cả identity và page; token hợp lệ vẫn giữ nếu page403/404, cùng
thông báo cấp quyền cụ thể. Reload kiểm tra lại destination hiện tại; kết quả cũ
không được ghi đè một lần kiểm tra mới. Các nút trùng chức năng đã gộp; import và
browser discovery nằm trong **Other Notion tools**, không phải điều kiện để send.

Destination mặc định: `b566a857-6359-40cd-946c-cd058f6da033`. **Lock destination**
lưu page ID và trạng thái khóa cục bộ, giữ qua reload/restart và Disconnect.
Input trở thành read-only và picker không đổi destination khi khóa. Unlock để sửa.
Khóa là lựa chọn đích, không phải cấp quyền hay xác thực Notion.

**Connect for session** gọi `GET /v1/users/me` trước khi giữ token. Kết nối chỉ
thành công khi API xác nhận bot/connection, hiển thị tên/workspace. **Check
connection** và **Check destination access** kiểm tra token và `GET /v1/pages/{id}`.
Preview send chạy các kiểm tra này trước khi mở; gửi xác nhận kiểm tra lại, không
ghi nếu connection đã đổi sau preview. Token lỗi401 được xóa;403/404 báo cần
quyền/cấp trang, không bắt Connect lại cùng token vô ích. Đọc được page không
chứng minh quyền tạo page con; kết quả POST mới xác nhận quyền ghi.

**Create / renew token** mở `https://www.notion.so/developers/tokens`. Người dùng
tạo personal token, copy một lần rồi paste vào input; không có workflow lấy
ngược token đã bị che. Nếu dùng internal connection, tạo/quản lý tại
`https://app.notion.com/developers/connections` và thêm connection vào trang đích.
**Open Notion sign-in** mở login cho browser-session scan; đăng nhập web không
tự biến thành API token. Token chỉ lưu trong trusted session storage, hết phiên
browser cần nhập lại; khóa destination vẫn còn.

Không có API công khai chuyển web-session hoặc MCP token sang REST token. REST
OAuth public connection cần app đăng ký và client secret phía backend; bản local
extension không nhúng secret hoặc giả nút tự cấp token. OAuth có backend là một
triển khai hạ tầng riêng, chưa có trong bản này.

Tài liệu: [PAT](https://developers.notion.com/guides/get-started/personal-access-tokens),
[Authorization](https://developers.notion.com/guides/get-started/authorization),
[Token bot user](https://developers.notion.com/reference/get-self),
[MCP client](https://developers.notion.com/guides/mcp/build-mcp-client).

Token trong **Connect for session** chỉ dành cho API công khai. Nó được giữ trong
trusted extension session storage. Session thấy một trang không có nghĩa token
integration có quyền ghi trang đó; phải share destination cho integration riêng.
Luồng Create luôn preview trước và không tự retry khi kết quả không rõ.

Browser-session scan trong bản sửa chỉ đọc destination metadata. Nó không dùng
private importer/cookie để gửi nội dung như nguồn4.5.1. Điều này được ghi rõ ở UI;
không gắn nhãn token connection như thể đã scan được account browser.

## Notion MCP cho coding agent

MCP là OAuth connection của host OmO, không phải token API của extension và không
tự kết nối workspace picker. Endpoint chính thức: `https://mcp.notion.com/mcp`.
Trong phiên sửa này, server đã OAuth thành công, connected với67 tools và account/
workspace được kiểm tra read-only. Config native ở `~/.omo/agent/mcp.json`; không
chứa token. Host khác như Codex/Claude cần config/OAuth riêng nếu muốn dùng ở đó.

Đã đọc https://developers.notion.com/prompts/setup và resource
`notion://docs/memory`. Chưa import memory/artifact, tạo database, sửa permission,
ghi hướng dẫn lâu dài hay lên lịch maintenance. Những thao tác đó cần proposal
cụ thể và lựa chọn của người dùng; cài MCP không tự cho phép ghi mọi dữ liệu.

Tài liệu chính thức:
- https://developers.notion.com/guides/mcp/get-started-with-mcp
- https://developers.notion.com/prompts/setup
