# Kiến trúc và nguyên tắc dữ liệu

## Mục tiêu và phạm vi

M365 Copilot Exporter là ứng dụng phía trình duyệt, phân phối bằng userscript.
Nó đọc dữ liệu được tài khoản hiện tại cho phép, tạo archive cục bộ và cung cấp
hai workflow xóa độc lập. Không có backend, cơ sở dữ liệu ứng dụng hay dịch vụ
đồng bộ archive. Không có chức năng gửi tin nhắn chat hoặc khôi phục lịch sử server.

## Các thành phần hiện có

| Thành phần | Trách nhiệm | Không chịu trách nhiệm |
|---|---|---|
| `CopilotCore` | Quan sát fetch/XHR thành công, chọn credential đúng tài khoản, discovery, request API, phân trang, guard và log | Render giao diện hoặc quyết định xác nhận người dùng |
| `ArchiveCore` | Chuẩn hóa record, giữ raw payload, tạo schema v1, integrity, import và chuyển đổi dữ liệu | DOM, network, browser storage |
| `LegacyMarkdown` | Tạo bản Markdown dễ đọc từ nội dung chuẩn hóa và metadata | Làm bản sao lưu duy nhất hoặc sửa payload gốc |
| `ReportCore` | Tạo HTML đọc lại, navigation, thống kê, log JSON/NDJSON và summary | Gọi API hay xóa hội thoại |
| `DeleteCore` | State machine review, threshold, backup, hai xác nhận và kiểm tra nội dung | Tự tìm endpoint hay truy cập DOM/storage |
| `QuickPruneCore` | State machine cho tập ID bất biến, một Accept, xóa tuần tự và kết quả | Đọc/đếm nội dung, fingerprint hoặc backup |
| `ExportUI` | Shadow DOM, lựa chọn, tìm kiếm, preview, import/export, đóng ZIP và điều phối phiên chạy | Cấp quyền Microsoft ngoài phiên tài khoản hiện có |

## Luồng đọc và sao lưu

1. Core cài hook ở `document-start` để quan sát các GET hỗ trợ của trang.
2. Identity được suy ra từ dữ liệu tài khoản trên trang. Credential từ request
   thành công hoặc browser cache phải khớp identity, tenant, audience và thời hạn.
3. GetChats thu thập summary theo profile đã chọn. Chỉ phân trang theo continuation
   được chấp nhận; không đoán endpoint hoặc lấy mọi UUID làm ID hội thoại.
4. Export đọc GetConversation tuần tự. Fallback về dữ liệu đã quan sát/cache phải
   được đánh dấu nguồn; lỗi và mục chưa đọc không biến mất khỏi manifest.
5. Archive giữ cả raw response và record chuẩn hóa. Renderer tạo các bản phái sinh.
6. ZIP hoặc các tệp kết hợp được tạo trong bộ nhớ rồi tải qua trình duyệt.

Các endpoint hiện dùng thuộc `https://substrate.office.com/m365Copilot`:
`GetChats`, `GetConversation` và POST `DeleteConversation`. Đây là tích hợp theo
giao thức quan sát được, không phải cam kết API công khai ổn định của Microsoft.

## Hai state machine xóa

```text
Delete selected:
idle -> preparing -> review -> [awaiting-backup -> backing-up]
     -> final-review -> confirmed -> executing -> completed

Prune all:
idle -> preparing -> awaiting-accept -> confirmed -> executing -> completed
```

Các trạng thái blocked, stopped và cancelled biểu diễn lý do không được tiếp tục.
Tập mục tiêu và snapshot trả cho UI được đóng băng; state machine không lấy
lựa chọn UI mới giữa lúc đang thực thi.

Selected-delete đọc nội dung trước review và ngay trước POST, so fingerprint,
duyệt riêng trên 10 records, giữ hai xác nhận và tùy chọn stop/skip mục thay đổi.
Prune chỉ chốt ID, số lượng và phạm vi, không dùng các bước đọc nội dung đó.

Core ghi nhận lần thử trước khi gọi fetch xóa. Mỗi tài khoản/ID có tối đa một
lần thử POST trong tab. Lỗi phản hồi, timeout và mất kết nối không kích hoạt
retry xóa. Retry đọc là chính sách riêng, không áp dụng cho POST.

## Ranh giới tin cậy

- Dữ liệu từ API, DOM, storage và file import đi qua bước nhận dạng/chuẩn hóa.
- Response HTTP 200 có lỗi nghiệp vụ không được xem là thành công hay lịch sử rỗng.
- Danh sách nhiều scope xung đột bị chặn thay vì gộp thành mục tiêu xóa.
- Account guard được kiểm tra trước thao tác và sau các chờ async quan trọng.
- UI dùng text nodes cho dữ liệu người dùng. Report HTML escape nội dung và
  hạn chế giao thức link; ảnh trở thành link thay vì được tải ngầm.
- Report tĩnh có CSP chặn script, kết nối, ảnh, object và form. Click link ngoài
  vẫn là hành động người đọc chủ động thực hiện.
- Log dùng whitelist metadata. Raw archive giữ payload nguyên vẹn nên là dữ liệu
  riêng, không được coi là đã lọc chỉ vì log có lọc.

## Schema và độ đầy đủ

Archive chính có `format: m365-copilot-backup`, schema `version: 1`, records,
failures, provenance, phạm vi yêu cầu và completeness. Import kiểm tra checksum
khi có khả năng tính hash. Checksum không chứng minh tính xác thực của tác giả.

`coverage: complete` chỉ mô tả kết thúc phân trang API theo dấu hiệu giao thức,
không chứng minh đã lấy toàn bộ lịch sử, message hoặc dữ liệu retention tenant.
`known-ids-only` và `api-and-known` luôn thể hiện độ đầy đủ chưa biết.

## Giới hạn tài nguyên

- Tối đa 10.000 ID cho một tập thu thập/xóa; tối đa 50 trang GetChats.
- Request khởi đầu GetChats không vượt 500 mục; continuation quyết định trang sau.
- Khoảng cách mặc định giữa các mục là 600 ms; timeout request mặc định 25 giây.
- File import giới hạn 100 MiB, đồng thời parser giới hạn số ký tự.
- ZIP tự chứa dùng STORE không nén, CRC32, không ZIP64; dữ liệu được tạo trong RAM.
- File lớn, nhiều record hoặc report dài có thể tốn đáng kể bộ nhớ trình duyệt.

## Module nguồn 2.3.0

Quyết định [tái cấu trúc](REDESIGN.md) đã được triển khai. Mỗi thành phần trong
bảng tương ứng với module ES trong `src/`:
`copilot-core.js`, `archive-core.js`, `readable-markdown.js`, `report-core.js`,
`delete-core.js`, `quick-prune-core.js` và `export-ui.js`.
`metadata.js` giữ metadata; `main.js` nối các thành phần và khởi tạo trình duyệt.
`data.js` dùng chung tiện ích ID/snapshot, còn `selection.js` xử lý lựa chọn thuần.

`DeleteCore` chỉ nhận selected direct/backup. Mọi prune thuộc `QuickPruneCore`.
Module nhỏ giúp sửa đúng phần chịu trách nhiệm, import trực tiếp khi kiểm thử và
không phải cắt mã sinh theo vị trí. Không thêm framework hay lớp trừu tượng cho
nhu cầu chưa có. Chuẩn hóa biến thể đầu vào đã hiểu tại ranh giới không có nghĩa
là chấp nhận scope mơ hồ, tài khoản khác hoặc kết quả xóa không chắc chắn.

`scripts/build.js` dùng `Bun.build` trên source graph hiện tại, tạo một userscript
và bản TXT giống hệt nhau. `source/` chỉ là lịch sử, không phải đầu vào build.
`scripts/package-release.py` đóng gói vào `dist/`, không thay cho kiểm thử.
