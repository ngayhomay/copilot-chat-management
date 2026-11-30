# Khảo sát migration 4.5.1 sang sản phẩm minh8356

Trạng thái: bản khảo sát làm cơ sở triển khai ISC43.0.0; các đề xuất bên dưới
ghi lại thời điểm thiết kế. Người dùng đã chốt **MV3** và tên **ISC4 Chat Exporter**,
chủ sản phẩm **minh8356**, GitHub **ngayhomay**. Xem README và TEST-REPORT cho
capability thực tế, giới hạn và kết quả của bản cục bộ đã triển khai.

## 1. Thư mục nguồn thực sự là gì?

`4.5.1_0/` là bản unpacked Manifest V3 của **AI Exporter / SaveAI 4.5.1**,
không phải source project có module gốc và dependency lockfile. Có 147 file,
11.709.914 byte: các entrypoint JS, 18 chunk, HTML, CSS, locale, font và ảnh.
Nhiều bundle khai báo source map nhưng không có `.map` trong thư mục.

Đã kiểm kê toàn bộ file và đọc các luồng nghiệp vụ liên quan. Không coi việc
kiểm kê font/ảnh hoặc tìm thấy hostname là đã chứng minh mọi tính năng hoạt động.
Vendor internals như React, KaTeX, html2canvas, DOCX và compression không được
đọc lại toàn bộ; tính năng chưa chạy trên website thật được ghi là chưa xác minh.

Các file cấu trúc chính:

| File | Vai trò quan sát được |
|---|---|
| `manifest.json` | Website matches, content scripts, service worker, sidepanel, quyền cookies/storage/scripting và request rules |
| `content-scripts/content.js` | Điều phối UI, capture và adapter nhiều nền tảng; bundle lớn nhất |
| `inject-web.js` | Hook fetch/XHR theo provider để quan sát header/request context |
| `background.js` | RPC, fetch/cookie bridge, local storage/IndexedDB và mở preview |
| `chunks/C0--tl9f.js` | Preview, chọn message và các lệnh xuất |
| `chunks/CTF_ZJjX.js` | Thư viện sidebar, chọn và gộp các chat đã lưu |
| `chunks/BWDg9IDt.js` | Serializer Markdown/text, image capture/ZIP, PDF service và Word |
| `chunks/BX-_UGd7.js` | Message components, GFM/math/code và renderer preview |
| `chunks/7rNz6X50.js` | Notion destination picker và private WebClipper integration |
| `chunks/CrJYfcRD.js` | Cấu hình theme, PDF layout, cache và site settings |

Thư mục này hiện là dữ liệu người dùng đưa vào, chưa được Git theo dõi. Không
đưa nguyên extension, logo, font hoặc bundle vào bản phát hành sản phẩm mới.

## 2. Tính năng có thể học và triển khai lại

| Tính năng | Bằng chứng implementation | Hướng migration |
|---|---|---|
| Chọn từng message | Preview lọc theo selected message IDs trước khi gọi exporter | Dùng snapshot message IDs, preview chính xác tập xuất |
| Gộp nhiều nền tảng | Sidepanel lưu chat/`singleChat`, tạo composite export | Local collection với metadata nguồn riêng cho từng chat |
| Markdown | Serializer structured messages, code, ảnh, thinking, bảng và chart thành bảng | Renderer semantic độc lập với HTML và provider |
| GFM/math/code preview | Remark GFM/math, rehype/KaTeX và syntax highlighting trong chunk renderer | Dependency có giấy phép rõ, sanitize HTML tại ranh giới |
| JSON/TXT | Xuất normalized message array; TXT đi qua Markdown renderer | JSON schema có version và provenance; TXT là derivative |
| Markdown assets | URL gốc, Base64 hoặc ZIP ảnh với relative links | Local asset manifest; báo ảnh lỗi, không âm thầm bỏ |
| Word | Tạo DOCX Blob cục bộ từ Markdown/AST | DOCX adapter riêng, không dùng lại bundle vendor chưa rõ giấy phép |
| PNG/clipboard | html2canvas trên message renderer | Tùy chọn snapshot; kiểm tra giới hạn canvas, fonts và CORS |
| PDF | POST selected messages/config tới SaveAI rồi tải download URL | Viết mới local print/PDF, không gọi backend của SaveAI |
| Notion | Private session-cookie WebClipper tạo page rồi import Markdown | API Notion chính thức hoặc Markdown import package |
| Theme/layout | System/light/dark, fonts, PDF page size/orientation/margins/page numbers | Shared design tokens và export settings rõ ràng |
| Retention/cache | Chrome local storage, IndexedDB và retentionDays | Local library do sản phẩm mới quản lý, xóa cache có chủ đích |

Các offset bằng chứng trong bundle là **character offsets**, không phải line
hoặc byte: PDF helper `Ht` ở `BWDg9IDt.js` khoảng 441.000–447.900; Markdown
serializer `nm` khoảng 260.500–265.700; image ZIP `p4` khoảng 435.900; DOCX
`fn.downloadMessagesToWord` khoảng 850.200; Notion class `D` trong
`7rNz6X50.js` khoảng 4.780–8.000.

## 3. Những điểm không nên bê nguyên

**PDF của nguồn không phải local PDF.** Nội dung, cấu hình và có thể ảnh riêng
được gửi tới `api-service.saveai.net`; ảnh có nhánh upload object storage.
Client không chứng minh được server dùng vector/raster hoặc bảo đảm pagination.
Sản phẩm mới nên mặc định xử lý nội dung cục bộ và ghi đúng cách tạo PDF.

**Notion trong nguồn không phải official OAuth/API.** Nó đọc cookie người dùng,
gọi `/api/v3/getWebClipperData`, `addWebClipperURLs`, upload Markdown rồi
`enqueueTask` import. Rules 100/103 thay Origin thành extension origin; 101/104
thay Origin thành Notion website. Không có bằng chứng đây là tính năng đọc nội
dung Notion vào thư viện: destination metadata không phải page-content import.

Không migration SaveAI login, quota/pro/upgrade code, remote notices, telemetry,
Sentry/GA, extension identity, private headers hoặc branding của họ. Bản supplied
còn có các nhánh `Pro (local test)` và always-allowed; chúng không chứng minh
quyền hoặc hành vi của sản phẩm thương mại gốc.

## 4. Vấn đề Markdown hiện tại của exporter 2.3.0

`src/readable-markdown.js` đang vừa trích nội dung Copilot vừa giả lập chat bubble:
`renderGroup` tạo nhiều H1, role có emoji, `<div align="right">` và `<pre>`
inline-style giới hạn 40% chiều rộng. Markdown reader khác nhau sẽ hiển thị
khác nhau; ReportCore lại chủ đích escape arbitrary HTML. Kết quả không phù hợp
để dùng cùng một file cho GitHub, Notion, Obsidian và PDF.

Migration cần tách ba việc:

1. **Chuẩn hóa nội dung:** role, model, timestamp, source, blocks, citations và assets.
2. **Readable Markdown:** một H1 cho tài liệu, H2/H3 cho message/section, fence
   thích ứng khi nội dung có backtick, bảng hợp lệ, references ổn định và không
   chứa layout CSS. Thinking/tool/progress là lựa chọn hiển thị, raw không mất.
3. **HTML/PDF:** typography, chat bubbles, light/dark và print rules nằm ở renderer
   riêng, không chèn style vào Markdown.

Không reformat code hoặc văn bản user như thể đó là prose. Source URL phải đến
từ adapter thay vì luôn dựng link M365. Không gọi một DOM capture là full history.

## 5. Kiến trúc đề xuất

```text
Browser collector / file import / Notion official reader
                         |
             Provider adapters + capability map
                         |
           Conversation Document + provenance/raw
                         |
         Local library / selection / collection merge
                         |
  Markdown | JSON | TXT | HTML | print/PDF | DOCX | Notion writer
```

- Giữ một core xử lý dữ liệu thuần, không import DOM hoặc API của provider.
- Adapter khai báo rõ `captureVisible`, `readConversation`, `listHistory`,
  `assets`, `delete` và mức completeness; UI chỉ hiện capability thực có.
- M365 là adapter duy nhất giữ deletion hiện tại. Không tự mở rộng prune/delete
  sang website khác khi chỉ có DOM collector.
- Capture browser chạy trên site; workspace/library/export chạy ở origin do
  sản phẩm sở hữu. Token Notion không đặt trong page context của AI website.
- Browser connector có thể là userscript nhẹ; core dùng chung cho workspace
  cục bộ và một MV3 extension sau này. Không tạo hai bộ parser/renderer khác nhau.
- Schema mới có `provider`, `sourceUrl`, `captureMethod`, `coverage`, timestamps,
  stable IDs và raw snapshot. Import archive M365 v1 vẫn được giữ như legacy reader.

## 6. Phạm vi nền tảng

Registry nguồn đề cập ChatGPT, Claude, Gemini, NotebookLM, Grok, DeepSeek,
Perplexity, Kimi (.ai/.com), Qwen, Doubao, Google AI Studio, Google Search AI,
consumer Copilot, M365 Copilot, GitHub Copilot và Yuanbao. Manifest còn match
Poe/Tongyi; match không tự chứng minh có adapter nội dung đang hoạt động.

Đề xuất mỗi provider có fixture và capability riêng, triển khai theo nhóm nhưng
giữ toàn bộ các provider có loader thực trong phạm vi migration. Không phát hành
nhãn "hỗ trợ đầy đủ 16+ site" chỉ bằng hostname hoặc một generic text scraper.

| Provider | Logic nguồn đã đọc | Giới hạn cần giữ rõ |
|---|---|---|
| ChatGPT | Conversation tree, share snapshot, attachments/citations và nhánh | Active branch phải chọn rõ, không mặc định latest leaf là nhánh người dùng |
| Gemini | batchexecute, cursor, share RPC, thinking và media blocks | Nguồn có xóa citation markers; implementation mới không được lặp mất dữ liệu |
| Claude | Conversation tree, share, Cowork event pages, artifacts | Không phải mọi tool/reasoning được nguồn giữ đầy đủ |
| DeepSeek | History parent chain, THINK/RESPONSE/file/source | Finished-message scope; DOM path khác API path |
| Grok | Node IDs rồi load responses, share links và images | Partial responses bị bỏ; không chứng minh mọi tool/reasoning |
| Consumer Copilot | History API, title lookup, text/citations/image | Nguồn chỉ lấy ảnh đầu; không coi là full attachment support |
| M365 Copilot | SSR JSON text extraction, DOM request ID | Hẹp hơn Substrate/raw archive của exporter hiện tại; không thay core bằng parser lossy |
| GitHub Copilot | Thread messages qua API riêng | Cross-origin và token boundary cần extension capability |
| Perplexity | Thread cursor, supported blocks, task workflow | Broad request enums không có nghĩa transformer hiểu mọi block |
| Yuanbao | Paged POST detail, thinking/media/source cards | Filter hidden/skipped và cursor progress phải có bằng chứng |
| NotebookLM | Summary và conversation RPC | Thiếu captured conversation ID thì chỉ summary, không phải notebook-source export |
| Kimi .ai/.com | ListMessages, auth/header template, newest-leaf chain | Nguồn yêu cầu 1.000 nhưng không có cursor loop; không cam kết full history |
| Qwen | Chat API, current branch/history, media/thinking/source | Loader thực cho chat.qwen.ai, không tự mở rộng qua mọi hostname Qwen |
| Doubao | Captured request replay, backward cursor, merged IDs | Phải có template hợp lệ và phát hiện cursor lặp |
| Google Search AI | DOM-to-Markdown, sources, images, tables và math | Chỉ nội dung đã render, không có account-history API |

Các adapter này có bằng chứng tĩnh trong `content-scripts/content.js` khoảng
732.500–928.000 và region DOM cũ khoảng 1.806.200–1.827.000. Chưa chạy chúng
trên tài khoản thật. Nguồn sidebar merge chỉ concatenate; thiết kế mới cần
ordered collection, provenance và dedup chủ đích, không sửa timestamp để giả thứ tự.

## 7. PDF và Notion cho sản phẩm mới

**PDF:** local print layout từ cùng document renderer, A4/Letter,
portrait/landscape, margins, code wrapping và table pagination. Lệnh "Print /
Save as PDF" dùng print dialog là một capability khác với "Download PDF" tự
động; nếu cần file tự động, workspace/local runner tạo PDF qua Chromium.
Không âm thầm gửi nội dung lên dịch vụ conversion.

**Notion hai chiều:** nhập file Markdown/JSON/HTML export trước; tùy chọn API
chính thức đọc page Markdown và tạo page bằng Markdown. Đọc/ghi dùng connection
do người dùng cấp và page được cấp quyền; preview destination/nội dung trước
lệnh gửi. API truncated/unknown blocks phải được báo, không ghi "đầy đủ".

Tài liệu Notion hiện có hỗ trợ `GET /v1/pages/{page_id}/markdown` và `POST
/v1/pages` với trường `markdown`. OAuth exchange có client secret cần server;
personal/local token hoặc PAT là cách khác, không được nhúng token vào mã phát
hành. Không cần private cookie clipper để đạt mục tiêu này.

Nguồn chính thức:
- https://developers.notion.com/reference/retrieve-page-markdown
- https://developers.notion.com/reference/post-page
- https://developers.notion.com/guides/get-started/handling-api-keys
- https://developers.notion.com/reference/request-limits

## 8. Thương hiệu và provenance

Tên UI, author của phần mới, namespace, file output, README và liên kết hỗ trợ
chuyển sang `minh8356` / `ngayhomay`, không còn footer quảng bá tác giả cũ.
Các module viết mới ghi đúng copyright của chủ sản phẩm.

Mã MIT đang tái sử dụng vẫn phải mang copyright/permission notice trong
`THIRD-PARTY-NOTICES` và license bundle. Thay thương hiệu không làm mã đó trở
thành mã nguyên gốc mới. Với SaveAI supplied bundle chưa có giấy phép tái sử dụng
rõ ràng, migration được đề xuất theo chức năng và hành vi, viết implementation
mới hoặc dùng dependency có license được xác minh; không đổi tên bundle rồi
nhận là sản phẩm tự viết.

Di sản không còn dùng có thể bỏ khỏi runtime/package sau khi kiểm tra dependency.
Không rewrite Git history hoặc xóa thư mục người dùng đưa vào. Các file cài tên
cũ được xử lý trong hướng dẫn nâng cấp để tránh chạy hai exporter cùng lúc.

## 9. Cổng xác nhận trước triển khai

Đề xuất chốt **Minh Export Studio 3.0**, local-first, **MV3 extension là bản chính**,
core dữ liệu/renderer dùng chung và userscript M365 là bản tương thích. Extension
có workspace/library ở origin riêng, background connector giới hạn quyền theo
site và API, không cần backend SaveAI. Đây là lựa chọn phù hợp hơn nếu muốn
sidebar collection xuyên website, asset handling và Notion connector trong cùng
sản phẩm; userscript một mình không có các quyền extension đó.

Phạm vi migration: semantic Markdown + HTML, local print/PDF, JSON/TXT, DOCX,
PNG/clipboard, asset ZIP, lựa chọn/gộp thư viện, toàn bộ provider có loader thực
ở bảng trên, Notion file import + official read/write connector. Triển khai thành
các increment có fixture theo dependency, không tạo stub để ghi đủ danh sách.
Poe/Tongyi/các hostname chỉ match chưa có parser được ghi riêng là cần thêm
spec/fixture, không được đánh đồng với adapter đã có bằng chứng.

Thứ tự đề xuất: document/renderer và branding; workspace/selection/library;
PDF/Word/PNG/assets; adapter nhóm ChatGPT/Claude/Gemini/M365; các adapter còn lại;
Notion connector; full cross-provider regression và migration/import compatibility.

Cần chốt artifact chính (userscript + workspace hay MV3 extension), tên sản phẩm
và phạm vi provider/định dạng trước khi migration diện rộng. Không phát hành
hoặc ghi dữ liệu lên workspace Notion thật trong giai đoạn khảo sát này.
