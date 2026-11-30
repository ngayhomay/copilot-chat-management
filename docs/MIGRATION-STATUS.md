# Migration audit — ISC4 3.1.2

Ngày kiểm tra: 2026-11-30. GitHub: `ngayhomay/copilot-chat-management`.
Nguồn đang ở GitHub trước đợt này là M365 2.3.0 (`86e1068`); các bản ISC4
3.0–3.1.1 trước đó là thay đổi cục bộ. Kết quả chạy mới nằm trong
[TEST-REPORT.md](../TEST-REPORT.md), tách với bằng chứng lịch sử.

## Cấu hình và hợp đồng đã đối chiếu

| Hạng mục | Giá trị / ý nghĩa |
|---|---|
| Sản phẩm | ISC4 Chat Exporter; owner minh8356; GitHub ngayhomay |
| Phiên bản hiện tại | 3.1.2 trong package.json, src/metadata.js, extension/manifest.json |
| Artifact chính | MV3 extension; userscript chỉ tương thích workflow M365 |
| Runtime | Node >=22.12, Bun >=1.3; CI Bun 1.4.3, Node 22, uv 0.13.9, Ubuntu 24.04 |
| Trình duyệt | Manifest minimum Chrome 116; Playwright fixture pin 1.58.0 |
| Dependency | KaTeX 0.19.1 qua bun.lock; renderer offline, không CDN |
| Document / library schema | v1, khóa isc4.library.v1; không đổi schema khi nâng cấp |
| Notion | API version 2026-03-11; token ở trusted session storage; destination lock local |
| Destination Notion đã cấu hình | Giữ lựa chọn trước đó; không thay trang đích hoặc tự ghi page |
| Capture | 16 DOM adapter; ChatGPT active-branch API; visible-only là lựa chọn riêng |
| Coverage | history luôn unknown; không đồng nghĩa toàn bộ lịch sử account |
| Giới hạn | import 100 MiB; API response 10 MiB; asset 20 MiB; tối đa 10.000 message/document |
| Quyền | host capture từ registry; asset/Notion xin quyền khi cần; không cookies permission |
| Build/release | So phiên bản trước build; SHA-256 source/output; từ chối artifact stale |

## Phạm vi migration 4.5.1

`4.5.1_0/` là bản unpacked SaveAI dùng khảo sát, không phải source của ISC4.
Đợt này đối chiếu implementation ISC4 với khảo sát đã có; không tuyên bố đã
đọc lại từng dòng vendor bundle. Không đưa vendor folder vào Git, build hay ZIP.

| Luồng | Trạng thái ISC4 |
|---|---|
| Chuẩn hóa / chọn / gộp hội thoại | Có document v1, ID chính xác, snapshot bất biến và origin gốc |
| Markdown / HTML / JSON / TXT | Có; semantic Markdown tách renderer HTML |
| PDF / DOCX / PNG / asset ZIP | Có với giới hạn công bố; PDF qua hộp in cục bộ |
| Provider | 16 adapter có fixture; không cam kết API/full-history parity với SaveAI |
| Notion | API đọc/preview/tạo page chủ động; browser discovery chỉ metadata |
| Nhập dữ liệu cũ | ISC4 JSON, M365 archive v1, ChatGPT mapping, MD/TXT, HTML readable |
| SaveAI storage / schema riêng | Không tự truy cập storage extension khác; chưa có importer SaveAI tổng quát |
| Quản lý/xóa lịch sử | Chỉ workflow M365 đã có; không mở rộng sang provider khác |
| SaveAI login, quota, telemetry, backend | Không migration |

## Quy trình nâng cấp có thể khôi phục

1. Backup library từ bản đang cài; giữ file nguồn riêng. Extension ID/storage của
   sản phẩm khác không tự chuyển sang ISC4.
2. Với ISC4 unpacked, dùng cùng thư mục `dist/isc4-extension`, build rồi Reload;
   refresh tab chat. Không remove extension trước khi backup.
3. Nhập file đúng schema được hỗ trợ. Lỗi schema/storage phải hiển thị và giữ
   nguyên dữ liệu; không reset hoặc suy đoán định dạng.
4. Đối chiếu tiêu đề, số message, nguồn và coverage trước khi xuất/gửi. Snapshot
   v1 và destination lock được giữ; chọn visible-only khi chỉ muốn DOM hiện tại.
5. Chạy regression, build và package; CI kiểm tra lại khi push/pull request.
   Ghi lên Notion và xóa lịch sử thật luôn là thao tác riêng trong UI.

## Các lỗi sửa trong đợt audit

- Visible-only từng dùng snapshot API: nay chỉ chạy DOM collector isolated.
- Capture có thể lưu sau khi tab đổi URL: nay bị chặn trước khi ghi library.
- Snapshot bỏ qua đổi metadata và có thể bỏ dữ liệu khi hash trùng: nay giữ
  đầy đủ metadata, so nội dung và giữ ID của snapshot v1 đã tồn tại.
- Gộp collection lồng có thể nhân đôi message: nay dùng origin ban đầu.
- ChatGPT API normalizer nhận ID mâu thuẫn: nay từ chối payload không khớp.
- Package có thể chứa build cũ: nay kiểm tra fingerprint và inventory.
- CI cài browser quá muộn, runner gắn version cũ và tài liệu mâu thuẫn:
  sửa thứ tự dependency, lấy version từ package và đồng bộ tài liệu hiện tại.
- Run GitHub đầu tiên qua toàn bộ nhưng báo action Node 20 và cache glob rỗng:
  pin các action thay thế dùng Node 24 theo SHA và hash cache theo file Python.
