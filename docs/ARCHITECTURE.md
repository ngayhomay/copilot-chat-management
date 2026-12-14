# Kiến trúc ISC4 Chat Exporter 3.2.0

ISC4 thuộc minh8356, GitHub ngayhomay. Bản chính là MV3 extension với workspace/sidepanel ở origin riêng. Gói cài đặt gồm một extension duy nhất. Không có backend chuyển đổi hay đồng bộ của ISC4; Notion và assets chỉ dùng request có chủ đích.

```text
Visible DOM / file import / Notion official reader
                         |
              Conversation Document v1
                         |
          Local library / selection / combine
                         |
 Markdown / HTML / print / DOCX / PNG / JSON / TXT / assets

M365 Account & Session -> Microsoft Entra OAuth (PKCE) -> Graph /me
Saved M365 history -> Local library (provider=m365)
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
| `extension/m365-auth.js` | OAuth, kiểm tra hồ sơ Microsoft Graph và xóa phiên khi hết hạn hoặc ngắt kết nối |
| `extension/m365-ui.js` | Hiển thị cấu hình, hướng dẫn đăng nhập và tình trạng kết nối |

Library dùng khóa `isc4.library.v1`, lưu thứ tự rõ và raw snapshot. Metadata thay đổi tạo snapshot mới; capturedAt riêng lẻ không tạo bản trùng. Snapshot v1 giữ ID khi nâng cấp, hash collision không ghi đè hoặc bỏ dữ liệu khác. Collection lồng nhau giữ origin gốc và khử trùng theo provider/document/message ID. Dữ liệu storage sai schema hoặc trùng ID bị chặn, không tự reset.

Xóa bản cục bộ không gửi lệnh xóa provider. Export nhận đúng tập message được chọn, không âm thầm mở rộng. View chọn message bỏ raw toàn cuộc chat để không xuất ngược nội dung ngoài lựa chọn; raw snapshot gốc vẫn ở library.

## Document và import

Document có `format: isc4-chat-document`, `schemaVersion: 1`, provider, ID, URL nguồn, title, capturedAt, coverage và messages. Role gồm user, assistant, system, tool, unknown. Block gồm Markdown, thinking, code, math, image, attachment và sources. Raw là bằng chứng tùy chọn, không phải nơi lưu credentials.

Parser kiểm tra dữ liệu ở ranh giới. Asset/source URL chỉ nhận HTTP(S) hợp lệ, không nhúng username/password. Lựa chọn dùng ID chính xác. Gộp giữ provenance nguồn, thứ tự và snapshot, không suy luận message bằng độ giống văn bản.

Import nhận document/library ISC4 JSON, mảng document, M365 archive v1 và ChatGPT mapping qua legacy reader. Markdown/TXT tạo document văn bản, không tái tạo cấu trúc hội thoại đã mất. HTML export được parse inert thành nội dung readable; không server restore.

## Coverage không phải full history

Registry gồm ChatGPT, Claude, Gemini, DeepSeek, Grok, Microsoft Copilot, Microsoft 365 Copilot, GitHub Copilot, Perplexity, Yuanbao, NotebookLM, Kimi, Qwen, Doubao, Google AI Studio và Google Search AI. Không khai báo hỗ trợ Poe/Tongyi.

16 adapter DOM dùng `visible-only`, `history: unknown`. Sau một thao tác lưu, worker chạy collector trong isolated world của tab đã chọn và kiểm tra URL trước khi ghi vào thư viện. Đối với M365, URL nguồn chỉ giữ origin và đường dẫn. Tài liệu cũ có thể có phạm vi `api-response`.

## Renderer và mạng

- Markdown giữ nội dung semantic; HTML không tải ảnh/font từ xa hay chạy script. Ảnh thành link; toán được typeset offline thành MathML bằng KaTeX, code phổ biến có token highlighting.
- Print / Save as PDF dùng hộp in cục bộ, không có tự động tạo/download PDF.
- DOCX là OOXML chỉnh sửa được: ảnh dạng link, toán TeX, Markdown lồng phức tạp làm phẳng và có manifest giới hạn.
- PNG vẽ chữ/code/dòng bảng qua canvas, không nhúng media. Nội dung quá giới hạn bị từ chối thay vì cắt lặng lẽ.
- Asset ZIP nhận fetch có kiểm soát từ background sau hành động người dùng/quyền host. Manifest giữ saved, unfetched, failed và lỗi. Attachments và reference-style images vẫn là link.
- Notion dùng API chính thức với token phiên trong trusted extension storage, không page AI, raw/export hay log. Đọc page, preview và tạo page là thao tác chủ động. Không cookie clipper, sync nền hay retry ghi tự động. Kết quả thiếu/truncated được gắn cảnh báo.

## Tài khoản Microsoft

Popup mở workspace trên origin của extension. Không phụ thuộc vào adapter của tab hiện tại. Thư viện thuộc hồ sơ trình duyệt. Đổi hoặc ngắt tài khoản Microsoft không thay đổi dữ liệu thư viện.

`m365.configure` lưu Application ID công khai. `m365.signin` mở hộp thoại Microsoft với PKCE S256 và state ngẫu nhiên. Worker kiểm tra redirect URI, xin quyền delegated `User.Read` rồi xác nhận hồ sơ bằng Graph `/me`. `m365.check` kiểm tra lại hồ sơ. `m365.status` đọc trạng thái phiên trong trình duyệt. Các lệnh RPC mang tiền tố `isc4.` và chỉ trả trạng thái cùng thông tin hiển thị cho UI. Đổi ứng dụng, ngắt kết nối hoặc hết hạn sẽ xóa phiên đã lưu trong `chrome.storage.session`. Bản build không chạy script lúc tải trang và không phát hành userscript.

## Build và bằng chứng

`scripts/build.js` đối chiếu phiên bản package, runtime và manifest rồi tạo `dist/isc4-extension`. `build-info.json` ghi SHA-256 của đầu vào và đầu ra. `scripts/package-release.py` kiểm tra lại danh sách tệp và mã băm, đóng gói ZIP cài đặt với danh sách tệp cố định và xác thực từng entry. Xem [báo cáo kiểm thử](../TEST-REPORT.md) để biết giới hạn kiểm thử trình duyệt.
