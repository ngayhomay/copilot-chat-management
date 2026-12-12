# ISC4 Chat Exporter 3.1.5

**Thu thập hội thoại đang hiển thị, giữ thư viện cục bộ và xuất tài liệu dễ dùng lại.**

Chủ sản phẩm: **minh8356**, GitHub **[ngayhomay](https://github.com/ngayhomay/copilot-chat-management)**.
Đây là công cụ cộng đồng, không phải sản phẩm chính thức của các nhà cung cấp AI.

[English](docs/README.en.md) | [Hướng dẫn](docs/USAGE.md) | [Kiến trúc](docs/ARCHITECTURE.md) | [Đóng góp](CONTRIBUTING.md) | [Thay đổi](CHANGELOG.md)

Đợt kiểm tra migration ngày 2026-11-30: [cấu hình, phạm vi và quy trình nâng cấp](docs/MIGRATION-STATUS.md).

## Cài extension, bản chính

Yêu cầu Chromium hỗ trợ Manifest V3, Chrome 116 trở lên hoặc trình duyệt tương thích.

1. Từ source hiện tại, chạy `bun install --frozen-lockfile` rồi `bun run build`. Thư mục cài là `dist/isc4-extension`.
2. Mở `chrome://extensions` hoặc `edge://extensions`, bật **Developer mode**.
3. Chọn **Load unpacked**, trỏ tới `dist/isc4-extension`, không chọn thư mục source hay file ZIP.
4. Mở ISC4 từ biểu tượng extension, dùng sidepanel hoặc **Full workspace**.
5. Mở hội thoại được hỗ trợ, chọn tab trong workspace rồi bấm **Capture current tab**.

Nếu trang đã hiển thị hội thoại nhưng capture báo không thấy message, bấm
**Diagnose capture** và gửi file JSON vừa tải. File chỉ có version và số đếm
cấu trúc DOM, không có nội dung chat, URL hội thoại, token hoặc cookie.

Nếu có gói `ISC4-Chat-Exporter-3.1.5-extension.zip` được tạo cục bộ, giải nén trước rồi Load unpacked thư mục chứa `manifest.json`. Trên Edge dùng `edge://extensions`, kiểm tra bản đã cài là **3.1.5** và chọn đúng thư mục đã build/giải nén. Không Load unpacked thư mục source `extension/`: manifest nguồn chưa có các bundle và đăng ký capture được build sinh ra. Build/đóng gói cục bộ không xác nhận 3.1.5 đã được publish trên GitHub hoặc cửa hàng extension.

### Nâng cấp và bản tương thích M365

Backup library trước khi thay bản cài. Với extension unpacked, build lại và bấm **Reload** tại trang extensions; tải lại các tab hội thoại. Không xóa bản cài/storage nếu chưa giữ bản sao cần thiết.

**Tắt bản ISC4/userscript exporter cũ trước khi dùng M365 history tools trong extension**, tránh hai giao diện và hook trùng nhau; không cần gỡ dữ liệu thư viện. Bản userscript độc lập chỉ dành cho workflow M365 tương thích: `ISC4-Chat-Exporter-3.1.5.user.js` và `ISC4-Chat-Exporter-3.1.5.txt` ở root có nội dung giống hệt nhau. Đây là userscript Tampermonkey có metadata, không phải bookmarklet. Trong Tampermonkey **Create a new script** hoặc mở bản ISC4 cũ, thay toàn bộ mã bằng file JS/TXT, **Save**, chỉ bật một bản rồi reload M365. Userscript chỉ chạy ở document chính; nếu phiên nằm trong iframe, dùng MV3 hoặc mở app Copilot đó ở tab riêng. Chọn một trong hai cách cài: extension hoặc ISC4 userscript. Không cần tắt bảo mật Edge hay chia sẻ token. Sửa file trên ổ đĩa không tự cập nhật bản đã cài. Bản 2.3 được lưu lịch sử dưới `source/`, không còn là entrypoint chính.

## Phạm vi thu thập

**Capture current tab** ở chế độ mặc định **Full chat (ChatGPT)** đọc API của hội thoại ChatGPT đang mở, không phụ thuộc
DOM message đã render. Hiển thị nhánh `current_node`, giữ mapping các nhánh khác
trong raw JSON và vẫn ghi history unknown. Không scan mọi conversation trong account.
Xem [bản 3.1.2](docs/ISC4-RELEASE-3.1.2.md). M365 vẫn có history tools riêng.

Không còn nút full-load riêng. Chế độ **Visible snapshot only** chỉ dùng khi muốn
lưu phần đang render và không được tự chọn khi API lỗi. Notion có một luồng chính:
token → **Connect & check** → destination/lock → **Review & send**.

Registry hiện có **16 adapter DOM được viết độc lập**: ChatGPT, Claude, Gemini, DeepSeek, Grok, Microsoft Copilot, Microsoft 365 Copilot, GitHub Copilot, Perplexity, Yuanbao, NotebookLM, Kimi, Qwen, Doubao, Google AI Studio và Google Search AI. Host/path hợp lệ do `src/providers/registry.js` quyết định; không phải mọi trang trên cùng tên miền đều được hỗ trợ.

Các adapter DOM lấy nội dung đã render: `messages: visible-only`, `history: unknown`. Với các response đọc JSON được trang tải sau khi extension hoạt động, observer có thể giữ snapshot thụ động và dùng nó khi URL khớp đúng conversation, ghi `api-response`. Không lấy token request, không tự tải/phân trang toàn bộ lịch sử và không phục hồi thinking chưa nhận được. Chưa xác minh độ ổn định trên tài khoản thật. Nguồn khảo sát 4.5.1 có các API loader phong phú hơn; ISC4 **không cam kết full-history parity** với nguồn đó. Poe và Tongyi không nằm trong registry hỗ trợ.

## Thư viện, nhập và xuất

- Library lưu snapshot cục bộ, chọn message theo ID, sắp thứ tự và gộp hội thoại từ nhiều provider. **Remove local copy** chỉ xóa bản trong thư viện, không xóa trên website.
- Import ISC4 document/library JSON, M365 archive schema v1 và các ChatGPT mapping mà legacy reader hỗ trợ; Markdown/TXT và HTML export được nhập thành nội dung readable. HTML được parse inert, bỏ script/control, không tái tạo raw/role đã mất. Import không phục hồi lịch sử lên server.
- Markdown có cấu trúc semantic, không chèn HTML/CSS để giả lập bố cục chat. HTML là tài liệu an toàn, không chạy HTML/script tùy ý; ảnh từ xa thành link, công thức được typeset MathML cục bộ bằng KaTeX, code phổ biến có màu token.
- **Print / Save as PDF** mở hộp in của trình duyệt và xử lý cục bộ, không tự tải file PDF.
- DOCX chỉnh sửa được, nhưng ảnh là link, toán là TeX, Markdown lồng phức tạp bị làm phẳng. PNG là snapshot chữ qua canvas, không nhúng media hay typeset công thức.
- Markdown + assets ZIP chỉ tải assets khi bạn yêu cầu và cấp quyền cần thiết. Manifest ghi mục đã lưu, chưa tải và lỗi; attachment và ảnh reference-style vẫn có thể chỉ là link.
- **Scan signed-in Notion** đọc workspace/destination có sẵn và gần đây ngay trong tab Notion đang đăng nhập, không cần token để scan; đây không phải danh sách mọi browser profile hay toàn bộ lịch sử. API token vẫn là kết nối riêng để đọc/ghi nội dung, MCP OAuth là kết nối của coding agent. Xem [ba loại kết nối](docs/NOTION-CONNECTIONS.md). Không tự đồng bộ, giả Origin hoặc retry ghi.

## M365 history tools là luồng riêng

Nút này mở workflow quản lý M365 hiện có, không biến adapter DOM thành API full-history. Trên trang M365, kể cả root `https://m365.cloud.microsoft/`, mở popup ISC4 và chọn **M365 session / history tools**, hoặc chọn tab M365 trong workspace rồi bấm **M365 history tools**. **Capture current tab** dùng để lưu nội dung hội thoại, không phải nút lấy phiên.

ISC4 tự khám phá phiên M365 qua HTTP, cache phù hợp hoặc kết nối ChatHub trong bộ nhớ trang; không cần cài donor companion. Sau khi cài/nâng cấp, **reload tab M365 trước khi mở/gửi chat**, rồi mở công cụ. Đọc **Browser session status** và dùng **Check session status (local only)** để kiểm tra cục bộ; trạng thái ready chưa xác nhận Microsoft API chấp nhận phiên. Bấm **Use browser session token** để import chủ động và kiểm tra bằng request lịch sử chỉ-đọc. Làm mới status không import token hoặc gửi request API. Kho `GM_*` riêng của donor userscript không phải page `localStorage`; ISC4 không đọc được dữ liệu đó chỉ vì donor đã báo lấy token thành công.

Sau quá 5 phút hoặc token bị từ chối, reload trang M365 rồi mở/gửi chat bình thường để ISC4 thấy hoạt động HTTP/cache mới hoặc socket ChatHub mới; kiểm tra status và bấm **Use browser session token** lần nữa. Quét lại cùng JWT hoặc gửi thêm tin nhắn qua socket cũ không bảo đảm capture mới/token mới; reload không bảo đảm Microsoft cấp token khác. Token đã bị 401 chặn không được làm mới status hoặc import lại để gỡ chặn trong phiên công cụ hiện tại. Token phải khớp tài khoản; JWT được kiểm tra resource/thời hạn, JWE opaque giữ giới hạn tuổi capture gốc chứ không có expiry đã giải mã. ISC4 không lưu token vào extension storage, clipboard hay log. Xem [cách dùng và giới hạn iframe](docs/USAGE.md#m365-history-tools) và [checklist tenant chỉ-đọc](docs/M365-BROWSER-3.1.3.md#live-tenant-read-only-acceptance--not-run).

**Prune all** chỉ có một **Accept**, không đọc nội dung và không backup. **Delete selected** giữ review, kiểm tra thay đổi, hai xác nhận và backup tùy chọn. Phạm vi known IDs không chứng minh toàn bộ lịch sử. Không provider nào khác có chức năng xóa.

## Build và đóng gói cục bộ

```sh
bun install --frozen-lockfile
bun run build
uv run scripts/package-release.py
```

Build tạo extension và hai file userscript ở root. Packager tạo `dist/ISC4-Chat-Exporter-3.1.5-extension.zip`, `dist/ISC4-Chat-Exporter-3.1.5-full.zip`, bản sao JS/TXT và `dist/SHA256SUMS.txt`. Đóng gói không chạy test và không publish. Xem [CONTRIBUTING.md](CONTRIBUTING.md); [ghi chú 3.1.2](docs/ISC4-RELEASE-3.1.2.md) là lịch sử migration trước đó.

Bản 3.1.5 đạt 350 kiểm thử module, 6 integrity release, 35 M365 compatibility; extension 45/45 và userscript runtime 8/8 trên mỗi Chromium 145 và Edge 158. Xem [TEST-REPORT.md](TEST-REPORT.md) và [bản tích hợp browser session](docs/M365-BROWSER-3.1.3.md). Cài đặt Tampermonkey và tenant thật chưa được kiểm chứng; checklist tenant ghi **NOT RUN**.

## Dữ liệu và giấy phép

Archive/library không mã hóa, có thể chứa nội dung riêng và raw snapshot. Giữ backup riêng; không gửi token, cookie hoặc hội thoại thật lên issue. Notion và tải assets là thao tác mạng có chủ đích, không phải xử lý hoàn toàn offline.

ISC4 không phân phối code, dịch vụ hay assets SaveAI. Thư mục khảo sát `4.5.1_0/` bị ignore và không phải đầu vào build. [MIT](LICENSE) và [THIRD-PARTY-NOTICES.txt](THIRD-PARTY-NOTICES.txt) giữ ghi nhận pháp lý của mã tái sử dụng; đổi thương hiệu không xóa nghĩa vụ đó.
