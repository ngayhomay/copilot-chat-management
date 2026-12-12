# Kiến trúc ISC4 Chat Exporter 3.1.5

ISC4 thuộc minh8356, GitHub ngayhomay. Bản chính là MV3 extension với workspace/sidepanel ở origin riêng. Userscript M365 là artifact tương thích. Không có backend chuyển đổi hay đồng bộ của ISC4; Notion và assets chỉ dùng request có chủ đích.

```text
DOM / ChatGPT current-conversation API / file import / Notion official reader
                         |
              Conversation Document v1
                         |
          Local library / selection / combine
                         |
 Markdown / HTML / print / DOCX / PNG / JSON / TXT / assets

M365 history tools -> workflow M365 riêng -> API Microsoft
```

## Ranh giới module

| Module | Trách nhiệm |
|---|---|
| `src/document.js` | Parse schema, import, legacy mapping, chọn ID chính xác và gộp theo thứ tự |
| `src/providers/registry.js` | 16 provider, host/path và capability khai báo rõ |
| `src/providers/capture.js` | Thu thập DOM khi người dùng yêu cầu, trả document với coverage |
| `src/export/markdown.js` | Markdown semantic, metadata/thinking tùy chọn, không layout HTML |
| `src/export/html.js` | HTML an toàn và print styles cục bộ, không thực thi HTML tùy ý |
| `src/export/files.js` | DOCX, PNG và asset ZIP, ghi giới hạn định dạng |
| `src/notion.js` | Đọc Markdown/tạo page bằng API Notion chính thức, báo thiếu dữ liệu |
| `extension/background.js` | RPC tin cậy, permissions, storage, capture injection, token Notion phiên và asset retrieval |
| `extension/workspace.js` | Library, chọn message, thứ tự/gộp, import/export, preview, theme và Notion |
| `src/browser-session.js` | Observer độc lập: JWT từ HTTP/cache và token từ socket ChatHub đã mở, giữ trong bộ nhớ frame M365 |
| `extension/m365-session-target.js` | Probe cờ có capture, chọn document M365 và chốt injection bằng document ID |
| `src/main.js` và các core M365 | Workflow tương thích: API/auth/discovery, dùng token browser session, archive v1, review và xóa |

Library dùng khóa `isc4.library.v1`, lưu thứ tự rõ và raw snapshot. Metadata thay đổi tạo snapshot mới; capturedAt riêng lẻ không tạo bản trùng. Snapshot v1 giữ ID khi nâng cấp, hash collision không ghi đè hoặc bỏ dữ liệu khác. Collection lồng nhau giữ origin gốc và khử trùng theo provider/document/message ID. Dữ liệu storage sai schema hoặc trùng ID bị chặn, không tự reset.

Xóa bản cục bộ không gửi lệnh xóa provider. Export nhận đúng tập message được chọn, không âm thầm mở rộng. View chọn message bỏ raw toàn cuộc chat để không xuất ngược nội dung ngoài lựa chọn; raw snapshot gốc vẫn ở library.

## Document và import

Document có `format: isc4-chat-document`, `schemaVersion: 1`, provider, ID, URL nguồn, title, capturedAt, coverage và messages. Role gồm user, assistant, system, tool, unknown. Block gồm Markdown, thinking, code, math, image, attachment và sources. Raw là bằng chứng tùy chọn, không phải nơi lưu credentials.

Parser kiểm tra dữ liệu ở ranh giới. Asset/source URL chỉ nhận HTTP(S) hợp lệ, không nhúng username/password. Lựa chọn dùng ID chính xác. Gộp giữ provenance nguồn, thứ tự và snapshot, không suy luận message bằng độ giống văn bản.

Import nhận document/library ISC4 JSON, mảng document, M365 archive v1 và ChatGPT mapping qua legacy reader. Markdown/TXT tạo document văn bản, không tái tạo cấu trúc hội thoại đã mất. HTML export được parse inert thành nội dung readable; không server restore.

## Coverage không phải full history

Registry gồm ChatGPT, Claude, Gemini, DeepSeek, Grok, Microsoft Copilot, Microsoft 365 Copilot, GitHub Copilot, Perplexity, Yuanbao, NotebookLM, Kimi, Qwen, Doubao, Google AI Studio và Google Search AI. Không khai báo hỗ trợ Poe/Tongyi.

16 adapter DOM độc lập khai báo `visible-only`, `history: unknown`, không listHistory/delete/liveVerified. **Visible snapshot only** chỉ chạy collector DOM isolated, bỏ qua snapshot API. Capture kiểm tra URL trước/sau và không lưu khi tab đã đổi hội thoại.

Ở chế độ mặc định, ChatGPT có loader API GET cho hội thoại `/c/` hiện tại: chỉ render active branch `current_node`, giữ nhánh khác trong raw, không scan lịch sử account. Provider khác có thể dùng response JSON quan sát thụ động khi khớp chính xác route; scope là `api-response`, không mặc nhiên đầy đủ. Thinking chỉ giữ khi nguồn trả về hoặc render. Nguồn khảo sát 4.5.1 có API loader sâu hơn; không cam kết parity. Tài liệu khảo sát là lịch sử, không phải đặc tả tính năng đã ship.

## Renderer và mạng

- Markdown giữ nội dung semantic; HTML không tải ảnh/font từ xa hay chạy script. Ảnh thành link; toán được typeset offline thành MathML bằng KaTeX, code phổ biến có token highlighting.
- Print / Save as PDF dùng hộp in cục bộ, không có tự động tạo/download PDF.
- DOCX là OOXML chỉnh sửa được: ảnh dạng link, toán TeX, Markdown lồng phức tạp làm phẳng và có manifest giới hạn.
- PNG vẽ chữ/code/dòng bảng qua canvas, không nhúng media. Nội dung quá giới hạn bị từ chối thay vì cắt lặng lẽ.
- Asset ZIP nhận fetch có kiểm soát từ background sau hành động người dùng/quyền host. Manifest giữ saved, unfetched, failed và lỗi. Attachments và reference-style images vẫn là link.
- Notion dùng API chính thức với token phiên trong trusted extension storage, không page AI, raw/export hay log. Đọc page, preview và tạo page là thao tác chủ động. Không cookie clipper, sync nền hay retry ghi tự động. Kết quả thiếu/truncated được gắn cảnh báo.

## Workflow M365 giữ riêng

`CopilotCore` quản lý xác thực, discovery và giao thức Microsoft; `ArchiveCore` giữ schema v1/raw/integrity. `DeleteCore` quản lý selected direct/backup với review trên 10 records, kiểm tra thay đổi và hai xác nhận. `QuickPruneCore` chốt tập ID, một Accept, không đọc nội dung hay backup. `ExportUI` điều phối giao diện riêng.

`src/browser-session.js` là mã ISC4 độc lập, không sao chép interceptor AGPL của project tham khảo. Build đăng ký observer MAIN-world từ `document_start`, `all_frames` chỉ trên năm host M365 đã có quyền: `m365.cloud.microsoft`, `copilot.cloud.microsoft`, `m365.microsoft.com`, `microsoft365.com`, `www.microsoft365.com`. Observer đọc token từ ChatHub đã mở thành công trên hai resource host chính xác `substrate.office.com` và `substrate.svc.cloud.microsoft`, hoặc JWT trong Authorization của fetch/XHR thành công dưới `/m365Copilot/`. Scan cache local/session có giới hạn đọc JWT raw và trường `secret`/`access_token`/`accessToken`; không suy luận tài khoản đang chọn từ cache. Mỗi frame giữ tối đa 16 tài khoản và core yêu cầu capture theo tài khoản đã nhận diện độc lập. JWT kiểm tra audience/account/expiry/nbf, không cần socket. JWE hỗ trợ direct và RSA, chỉ từ ChatHub đã mở, có tuổi capture gốc 5 phút. Token chỉ giữ trong closure; observer không đọc response body, invocation/template hay cookie, không tạo request. Status và scan lặp không gia hạn cùng token; request ISC4 được đánh dấu nội bộ để không tạo capture từ chính nó.

**Use browser session token** là thao tác UI chủ động: core ưu tiên capture native, fallback profile companion `m365copilot.capture.v1` đã có trong page storage, kiểm tra độc lập origin, endpoint, account, freshness và định dạng token rồi chạy xác minh lịch sử chỉ-đọc. Fallback JWT nhận nguồn WebSocket/fetch/XHR/MSAL và không cần endpoint; endpoint được cung cấp vẫn phải hợp lệ. JWE chỉ nhận WebSocket với endpoint đã xác nhận. Credential chỉ vào bộ nhớ `CopilotCore`; log không có giá trị token, và ISC4 không ghi token vào extension storage/clipboard, không gửi localhost hay reset sign-in. Dữ liệu MAIN-world không phải bằng chứng mật mã; API vẫn quyết định khả năng dùng token.

`probeM365SessionFrame` trả cờ hỗ trợ/có capture, không trả token, profile, URL hay danh tính cho background. Chọn frame chính có capture trước, nếu không thì chọn document có capture duy nhất; nhiều ứng viên bị chặn. Injection dùng document ID để thất bại nếu tài liệu đã đổi. Frame được chọn phải nhận diện được tài khoản; iframe nhỏ/ẩn có thể làm UI khó truy cập, và không có chuyển token xuyên origin lên frame chính. Reload tab M365 sau cài/nâng cấp để observer bắt đầu đúng thời điểm. Popup/workspace có đường mở công cụ độc lập adapter DOM trên năm host; riêng Copilot cloud hỗ trợ capture hội thoại ở root/locale-root. Userscript vẫn `@noframes`, cần mở ứng dụng ở tab riêng nếu phiên nằm trong iframe. CSS dùng constructable shadow stylesheet để giao diện hoạt động dưới CSP chặn inline style; request MAIN vẫn tuân theo connect-src của trang.

Prune bỏ qua bộ lọc/lựa chọn, known IDs không chứng minh toàn bộ tài khoản. Hai luồng giữ account guard, gửi tuần tự, Stop after current và không tự replay POST lỗi/không rõ. API accepted không chứng minh độc lập dữ liệu biến mất khỏi mọi hệ thống Microsoft. Import cục bộ không hoàn tác xóa. Không mở rộng xóa sang các provider khác.

## Build, provenance và bằng chứng

`scripts/build.js` đối chiếu package/runtime/manifest rồi build thành `dist/isc4-extension`, root `ISC4-Chat-Exporter-3.1.5.user.js` và `.txt` giống hệt. `build-info.json` giữ SHA-256 đầu vào/đầu ra, không timestamp. `scripts/package-release.py` từ chối source/bundle thay đổi sau build, file thêm/thiếu và fingerprint sai trước khi đóng ZIP; kiểm tra identity/version, từng entry và checksum. Không chạy test hay publish.

`source/` giữ userscript lịch sử, không phải đầu vào build. `4.5.1_0/` bị ignore; ISC4 không ship code/services/assets SaveAI. LICENSE/notices giữ attribution pháp lý của mã tái sử dụng, không phải branding UI.

Xem [báo cáo hiện tại](../TEST-REPORT.md) và [trạng thái migration](MIGRATION-STATUS.md). Fixture chứng minh hợp đồng parser, không xác nhận website/API/tenant thật. Không dùng số đếm lịch sử làm kết quả của bản mới.
