# Hướng dẫn sử dụng và xử lý lỗi

## Sao lưu trước khi cần dọn dữ liệu

Mở Copilot Backup, tải lịch sử hoặc Scan page để thu thập ID đã xuất hiện trên
trang. Kiểm tra danh sách và phạm vi thực tế. Chọn Full backup hoặc Review ZIP.
Với ZIP, giải nén toàn bộ thư mục rồi mở `report.html`; không chỉ tách riêng file
HTML vì các link cần các file lân cận.

Giữ `backup.json` và raw JSON nếu cần bảo toàn dữ liệu. Markdown dễ đọc có thể
lọc phần nhiễu hoặc nhóm record, nên không dùng nó làm bản sao duy nhất.
Attachment phải tải riêng từ nguồn vì archive chỉ giữ metadata/link.

## Đọc lại bản sao

Dùng Import / restore locally để mở backup JSON, raw Copilot JSON, ChatGPT JSON
mapping hoặc legacy Markdown có phần raw JSON đúng định dạng. Giải nén ZIP trước
khi chọn file import. Markdown chỉ để đọc không đủ dữ liệu để phục hồi nguyên bản.

Archive import vào bộ nhớ của tab. Đóng hoặc tải lại tab có thể làm mất phiên
đọc hiện tại; file gốc trên ổ đĩa vẫn là bản cần giữ. Các thao tác xóa bị tắt ở
tab archive để dữ liệu import không trở thành mục tiêu xóa trực tiếp.

## Delete selected

Chọn hội thoại cần xóa và chế độ direct hoặc backup. Mỗi hội thoại được đọc mới
để đếm message records. Trên 10 records cần mở review và duyệt riêng. Sau xác
nhận đầu, chế độ backup chuẩn bị file tải xuống; kiểm tra file rồi xác nhận đã
lưu. Gõ đúng cụm xác nhận cuối. Trước POST, nội dung được đọc lại để phát hiện thay đổi.

Nếu `CONTENT_CHANGED`, xem đường dẫn trường thay đổi rồi bắt đầu review mới,
kèm backup mới khi cần. Tùy chọn skip chỉ bỏ qua mismatch nội dung cục bộ; nó
không cho phép bỏ qua lỗi tài khoản, quyền, network hay POST không rõ kết quả.

## Prune all

Bấm Prune all. Chờ thu thập ID, đọc số lượng và Scope rồi chọn Cancel hoặc
Accept. Accept là điểm bắt đầu xóa, không cần gõ cụm xác nhận hoặc duyệt bổ sung.
Không có backup tự động. Dùng export trước đó nếu bạn muốn giữ nội dung.

`Prune N known IDs` trong vùng khôi phục danh sách dùng cùng workflow, nhưng
không gọi GetChats. Nó dùng toàn bộ ID hiện biết, không chỉ các dòng đang tick.

## Lỗi thường gặp

| Dấu hiệu | Ý nghĩa và hành động |
|---|---|
| `EMPTY_LIST_UNVERIFIED` | API trả 0 ID không chứng minh lịch sử rỗng. Mở lịch sử Copilot, quét trang hoặc so sánh profile đọc rõ ràng. |
| `known IDs only` | Chỉ ID đã biết được đưa vào phạm vi. Các hội thoại khác có thể còn nguyên. |
| `NO_PRUNE_TARGETS` | Không có ID chưa thử xóa; chưa thể cung cấp Accept. |
| 401 hoặc authentication required | Mở Copilot, hoàn tất đăng nhập nếu được yêu cầu, Check sign-in rồi tạo phiên review/prune mới. Token bị từ chối không được coi là đã refresh. |
| 403 | Tài khoản hoặc chính sách không cho phép request; không chuyển profile để vượt quyền. |
| `AMBIGUOUS_LIST_SHAPE` | Response có nhiều tập ID khác scope; bị chặn để không suy diễn mục tiêu xóa. |
| `CONTENT_CHANGED` | Chỉ thuộc selected-delete; prune không đọc nội dung để so fingerprint. |
| Timeout/mất phản hồi POST | Kết quả có thể không rõ. Kiểm tra trạng thái trong Copilot; công cụ không tự gửi lại. |
| Không có giao diện mới | Kiểm tra đã Save trong Tampermonkey Editor, chỉ bật một exporter và Ctrl+F5. |

Download logs hoặc deletion results khi cần điều tra, nhưng kiểm tra và xóa
thông tin riêng trước khi chia sẻ. ID hội thoại vẫn có thể là dữ liệu riêng.
