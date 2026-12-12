# Sử dụng ISC4 Chat Exporter 3.1.5

## Cài và nâng cấp

Chạy `bun run build`, mở trang quản lý extensions của Chrome/Edge, bật Developer mode và Load unpacked `dist/isc4-extension`. Chrome tối thiểu 116 hoặc Chromium tương thích. Nếu dùng `ISC4-Chat-Exporter-3.1.5-extension.zip`, giải nén trước rồi chọn thư mục chứa manifest và các bundle. Không chọn source `extension/`; manifest nguồn chưa đăng ký capture do build sinh. Trên Edge dùng `edge://extensions`, kiểm tra phiên bản đã cài 3.1.5 và đúng thư mục. Build/đóng gói không tự phát hành lên GitHub/store.

Backup library trước khi cập nhật. Build lại, **Reload** extension và reload tab M365. Tắt bản ISC4/userscript exporter trùng trước khi mở **M365 history tools**; giữ dữ liệu thư viện. Không cần tắt bảo mật Edge hoặc gửi token. Nếu chọn userscript M365 độc lập, mở Tampermonkey **Create a new script** hoặc sửa bản ISC4 cũ, thay toàn bộ nội dung bằng `ISC4-Chat-Exporter-3.1.5.user.js` hay `.txt`, **Save**, chỉ bật một bản rồi reload M365. JS này là userscript có metadata, không phải bookmarklet; chỉ chạy ở document chính và không có workspace đa nền tảng. Nếu phiên ở iframe, dùng MV3 hoặc mở app Copilot dự định dùng ở tab riêng. Dùng một cách cài tại một thời điểm.

## Capture và chọn nội dung

Với ChatGPT /c/ (kể cả /g/.../c/), giữ **Full chat (ChatGPT)** và bấm **Capture current tab** để đọc API qua
phiên tab đang đăng nhập. Nó lấy response đầy đủ, hiển thị nhánh hiện tại và giữ
các nhánh khác trong JSON raw, không phải toàn bộ lịch sử account. Nếu API trả
401/403 hoặc khác schema, kiểm tra đăng nhập/quyền; không cần đoán selector tiếp.
**Visible snapshot only** là lựa chọn riêng; API lỗi không âm thầm chuyển sang DOM partial.

1. Mở một hội thoại thuộc provider trong [registry](../src/providers/registry.js).
2. Mở ISC4, bấm **Refresh tabs**, chọn **Conversation tab** rồi **Capture current tab**.
3. Kiểm tra title, URL nguồn, coverage và các message trong snapshot.
4. Tick đúng message cần dùng; **Include thinking** chỉ gồm thinking đã có trong snapshot. Chọn metadata theo nhu cầu.

16 adapter DOM chỉ đọc nội dung đang render. Hãy mở/scroll phần cần lưu trước capture rồi kiểm tra lại, nhưng không coi thao tác này là bằng chứng full history. Nội dung chưa tải, nhánh khác, thinking ẩn hoặc tool state riêng có thể thiếu. Nguồn khảo sát 4.5.1 có API loaders sâu hơn; hiện tại không cam kết parity. Chưa xác minh live account cho các adapter.

## Library và import

Library lưu cục bộ trong extension. Chọn, sắp thứ tự và combine các snapshot thành collection; kiểm tra thứ tự và nguồn trước xuất. **Remove local copy** chỉ xóa bản cục bộ. Dùng **Backup library** để giữ file riêng trước khi gỡ extension hoặc xóa storage.

**Import files** nhận ISC4 document/library JSON, M365 archive v1, ChatGPT mapping mà legacy reader hỗ trợ và `.md`, `.markdown`, `.txt`. Giải nén archive ZIP trước rồi chọn file phù hợp. Markdown/TXT là import nội dung văn bản, không phục hồi raw/role đã mất. HTML export được parse inert thành readable content, bỏ script/control. Không import nào tạo lại lịch sử trên provider hoặc hoàn tác xóa.

## Export selected

| Định dạng | Cách dùng và giới hạn |
|---|---|
| Readable Markdown | Nội dung semantic, không HTML/CSS bố cục chat; dùng Preview hoặc Copy Markdown |
| Styled HTML | HTML an toàn, ảnh ngoài thành link, toán MathML offline, không chạy HTML/script tùy ý |
| Print / Save as PDF | Preview rồi dùng hộp in, chọn Save as PDF của trình duyệt; không tự tải PDF |
| DOCX | Chỉnh sửa được; ảnh dạng link, toán TeX, nội dung lồng phức tạp bị làm phẳng |
| PNG | Snapshot chữ/code/dòng bảng, không nhúng ảnh/media; quá kích thước sẽ báo lỗi |
| Markdown + assets ZIP | Tải assets theo yêu cầu/quyền host, xem manifest cho mục lỗi hoặc chưa tải; attachment/reference-style image có thể vẫn là link |
| ISC4 JSON / Plain text | JSON giữ schema cho import lại; text là bản đọc phái sinh, không thay raw backup |

Layout áp dụng cho HTML/print theo các control hiện có. Kiểm tra preview và hộp in cho page size, orientation, margins; công thức được typeset offline trong HTML/PDF; DOCX/PNG vẫn giữ TeX. Tất cả xử lý xuất tài liệu là cục bộ, trừ request assets/Notion bạn chủ động yêu cầu. File xuất không mã hóa.

## Notion

Muốn thấy workspace/destination giống folder gốc: mở Notion đã đăng nhập trong
cùng trình duyệt, bấm **Scan signed-in Notion**, cấp quyền site, chọn Workspace
và destination. Search trả tối đa20 kết quả/lần; cache có nhãn và không chứng
minh session hiện tại. Kết quả là available/recent metadata, không phải full crawl.
Xem `docs/NOTION-CONNECTIONS.md` để phân biệt session, API và MCP.

Mở **Notion**, paste token rồi **Connect & check**. Nó kiểm tra token và destination
ngay;404/403 nghĩa thiếu quyền trang hoặc sai page, không cần Connect lại cùng token.
Giữ/chọn page đích, **Lock destination**, rồi **Review & send**. Token ở trusted
extension session storage, không AI page hoặc file xuất. **Other Notion tools**
chứa import, tạo token và browser discovery tùy chọn, không bắt buộc trước send.

- Nhập page ID/URL, chọn **Import Notion page** để đọc qua API chính thức. Xem cảnh báo nếu nội dung thiếu hoặc bị truncated; không coi đó là bản sao đầy đủ.
- Chọn nội dung, điền destination parent page và preview. Chỉ **Create Notion page** sau khi kiểm tra đúng nội dung và đích.
- Disconnect khi xong. Không có autonomous sync hoặc tự retry ghi. Nếu phản hồi tạo page không rõ, kiểm tra Notion trước khi tự thử lại để tránh trang trùng.

## M365 history tools

Đây là workflow riêng của M365 dùng phiên tài khoản hiện tại, không phải chức năng xóa của registry DOM. API thực tế còn phụ thuộc tenant/quyền và chưa được xác minh trên tenant thật.

### Dùng token phiên browser

ISC4 có khám phá phiên riêng qua HTTP, cache phù hợp và WebSocket ChatHub, không cần cài browser companion. Khám phá chạy trong trang M365 đã đăng nhập; observer extension được cài từ lúc tài liệu bắt đầu tải, cả trong iframe có origin được hỗ trợ. Đây là phiên sẵn có, không phải một luồng cấp token mới. JWE opaque vẫn cần capture ChatHub gắn đúng tài khoản.

1. Sau khi cài hoặc Reload extension, **reload tab M365 trước khi mở/gửi chat** để observer có mặt từ đầu.
2. Mở một hội thoại Copilot bằng tài khoản cần quản lý, hoàn tất sign-in và gửi một tin nhắn bình thường để mở kết nối chat.
3. Trên M365, kể cả root `https://m365.cloud.microsoft/`, mở popup extension và bấm **M365 session / history tools**. Hoặc chọn tab trong workspace rồi bấm **M365 history tools**. Với userscript độc lập, mở panel ISC4 trên trang. **Capture current tab** là thao tác lưu nội dung hội thoại riêng. Đọc **Browser session status**; nút **Check session status (local only)** chỉ kiểm tra cục bộ, không import token và không gửi request API.
4. Khi capture sẵn sàng và tài khoản đúng, bấm **Use browser session token**. ISC4 kiểm tra origin, tài khoản, resource/thời hạn và binding ChatHub với JWE, sau đó xác minh bằng request lịch sử chỉ-đọc. JWT hợp lệ từ HTTP/cache không cần socket. Trạng thái ready chỉ nói capture có thể dùng để thử; chỉ kết quả xác minh API thành công mới xác nhận request đó được chấp nhận.

Capture đã quá 5 phút, thiếu capture hoặc đã bị 401 từ chối: reload tab M365 rồi mở/gửi chat bình thường để observer thấy hoạt động HTTP/cache mới hoặc socket ChatHub mới, quay lại history tools và làm mới status rồi bấm **Use browser session token**. Quét lại cùng JWT hay gửi tin nhắn qua socket đã mở không bảo đảm token/capture mới. Reload không bảo đảm Microsoft cấp token khác; làm mới status hoặc import lại không bỏ chặn token đã bị từ chối trong phiên công cụ hiện tại. Không có tự import, tự gia hạn credential hoặc tự tiếp tục thao tác khi status thay đổi.

JWT phải có resource M365 phù hợp, `oid`/`tid` trùng tài khoản đang hoạt động và còn thời hạn sử dụng. JWE cá nhân hỗ trợ dạng direct/RSA nhưng không đọc được claims/expiry; cửa sổ 5 phút tính từ thời điểm capture gốc chỉ là giới hạn tuổi capture, không chứng minh thời hạn mật mã của token. Token bị API từ chối sẽ bị chặn dùng lại; đổi tài khoản yêu cầu lấy và kiểm tra phiên phù hợp. Kiểm tra thành công không chứng minh quyền liệt kê toàn bộ lịch sử và không tự chạy hoặc tiếp tục xóa.

ISC4 ưu tiên token tự khám phá trong bộ nhớ trang. Profile `m365copilot.capture.v1` ở page-origin `localStorage` của browser companion khác vẫn có thể là fallback sau kiểm tra. Kho riêng `GM_getValue`/`GM_setValue` của donor Tampermonkey không phải page `localStorage`; donor báo captured không làm profile đó xuất hiện trong ISC4. Không cần copy token hoặc bật donor để dùng khám phá native. ISC4 không chép token/profile vào extension storage, clipboard hoặc log, không giữ chat invocation template, không gửi localhost và không reset phiên đăng nhập.

Khi mở history tools, extension chỉ nhận cờ có/không capture từ từng frame. Nó ưu tiên frame chính có capture, hoặc chọn duy nhất một document M365 có capture; nhiều ứng viên sẽ bị từ chối. Injection được chốt theo document ID để không rơi sang trang vừa điều hướng. Token vẫn nằm trong frame được chọn và frame đó phải nhận diện được tài khoản đang hoạt động. Nếu giao diện nằm trong iframe nhỏ/ẩn hoặc có nhiều frame giữ phiên, mở Copilot dự định dùng ở tab riêng, reload rồi thử lại; không có chuyển token xuyên origin lên frame chính. Checklist [tenant chỉ-đọc](M365-BROWSER-3.1.3.md#live-tenant-read-only-acceptance--not-run) hiện là **NOT RUN**; chỉ ghi version, trạng thái và kết quả tổng quát, không gửi credential hay log mạng thật.

**Sao lưu:** mở M365 history tools, tải lịch sử hoặc scan page để lấy ID đã xuất hiện. Kiểm tra Scope, xuất Full backup/Review ZIP trước khi dọn nếu cần giữ dữ liệu. Với Review ZIP, giải nén toàn bộ rồi mở `report.html`. Giữ `backup.json`/raw, không chỉ Markdown; attachment có thể chỉ có metadata/link.

**Delete selected:** chọn hội thoại và chế độ direct/backup. Luồng đọc mới để đếm records, yêu cầu review riêng trên 10 records, giữ hai xác nhận và kiểm tra nội dung trước POST. Chế độ backup cần chuẩn bị file và xác nhận đã lưu. Khi `CONTENT_CHANGED`, review lại, tạo backup mới khi cần.

**Prune all:** đọc số ID/Scope rồi Cancel hoặc **Accept một lần**. Accept bắt đầu xóa, không đọc nội dung, review từng chat, gõ cụm xác nhận hay backup. Prune bỏ qua bộ lọc và dòng tick. `known IDs only` chỉ là tập đã biết, không chứng minh toàn bộ lịch sử. ID đến sau không tự thêm vào phiên đã chốt.

Cả hai luồng giữ kiểm tra tài khoản, request tuần tự và không tự gửi lại POST lỗi/không rõ. **Stop after current** cho request hiện tại kết thúc rồi không gửi mục tiếp. API accepted không chứng minh dữ liệu đã biến mất khỏi mọi giao diện/retention Microsoft. Provider khác không có chức năng xóa.

## Xử lý lỗi và dữ liệu riêng

| Dấu hiệu | Kiểm tra |
|---|---|
| Không thấy tab/capture rỗng | Refresh tabs, kiểm tra host/path và nội dung đã render; không suy luận lịch sử rỗng |
| UI/hook M365 trùng | Tắt userscript cũ, chỉ giữ một workflow rồi refresh trang |
| Root M365 chưa có nội dung để capture | Chọn M365 session / history tools trong popup; Capture current tab chỉ lưu hội thoại đọc được |
| Không thấy nút mới trên Edge | Kiểm tra bản 3.1.5, đúng thư mục dist/isc4-extension hoặc ZIP đã giải nén; Reload extension rồi reload M365 |
| Donor userscript đã báo captured nhưng ISC4 chưa sẵn sàng | Kho GM riêng không chia sẻ cho ISC4; mở/gửi chat sau khi ISC4 đã cài và dùng khám phá native, không copy token |
| Browser session status chưa sẵn sàng / hết tuổi capture | Reload tab M365, mở/gửi chat để tạo socket mới, làm mới status; chỉ bấm Use browser session token khi muốn xác minh API |
| Session đã bị 401 từ chối | Hoàn tất sign-in/quyền, tạo kết nối mới; refresh status hoặc import lại cùng token không gỡ chặn |
| Asset không tải | Xem permission và manifest lỗi; URL hết hạn/quyền đăng nhập có thể ngăn tải |
| Notion đọc thiếu hoặc tạo page không rõ | Giữ cảnh báo, kiểm tra quyền/page trực tiếp trước thao tác tiếp |
| `EMPTY_LIST_UNVERIFIED` / known IDs only | Danh sách chưa chứng minh đầy đủ; kiểm tra Scope trước xóa |
| 401/403 | Hoàn tất sign-in hoặc kiểm tra quyền/chính sách, không đổi profile để vượt quyền |
| `AMBIGUOUS_LIST_SHAPE` | Scope mơ hồ bị chặn, không suy diễn mục tiêu xóa |
| Timeout POST M365 | Kiểm tra trạng thái trên website; không tự replay request |

Log có thể còn ID riêng. Không đưa archive, token, cookie hoặc nội dung thật lên issue. Báo phiên bản, trình duyệt, thao tác và lỗi đã lọc. Kết quả theo phiên bản nằm trong [TEST-REPORT.md](../TEST-REPORT.md); không dùng số đếm cũ làm bằng chứng.
