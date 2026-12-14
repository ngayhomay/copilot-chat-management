# ISC4 Chat Exporter 3.2.0

Lưu hội thoại đang mở, tìm lại trong thư viện và xuất các tin nhắn bạn chọn. **M365 Copilot** có mục riêng trong popup ISC4, mở được cả khi tab hiện tại không chứa hội thoại.

| Bạn muốn làm gì? | Mở ở đâu? | Kết quả |
| --- | --- | --- |
| Kiểm tra tài khoản công ty hoặc trường học | **M365 Copilot → Account & Session** | Xác nhận hồ sơ qua Microsoft Graph. |
| Lưu cuộc trò chuyện đang mở | **Save visible chat** | Lưu các tin nhắn trang đang hiển thị vào thư viện. |
| Tìm lại hội thoại M365 | **M365 Copilot → Saved M365 history** | Tìm trong các hội thoại M365 đã lưu hoặc nhập vào ISC4. |
| Khôi phục hoặc sao lưu thư viện | **Library & backup** | Nhập tệp hoặc tải bản sao JSON về máy. |
| Xuất tài liệu hoặc gửi sang Notion | **More tools → Export** hoặc **Notion** | Xem lại nội dung đã chọn trước khi xuất hoặc gửi. |

**Bạn có thể thử lưu, tìm và xuất ngay, kể cả khi chưa cấu hình Microsoft trong ISC4.** Đăng nhập Microsoft trong extension chỉ kiểm tra hồ sơ của tài khoản đã chọn. ISC4 không tải toàn bộ lịch sử từ Microsoft và không xóa hội thoại trên dịch vụ.

## Cài trên Edge hoặc Chrome

1. Nếu có thư viện cũ, sao lưu trước khi nâng cấp. Tắt các bản ISC4 khác và userscript cũ để chỉ còn một giao diện. Giữ lại bản cài cũ cho đến khi bạn kiểm tra được dữ liệu.
2. Nếu dùng ZIP, giải nén `ISC4-Chat-Exporter-3.2.0-extension.zip` vào một thư mục cố định. Nếu đã build dự án, dùng trực tiếp `dist/isc4-extension`. Cả hai cách đều dùng thư mục chứa `manifest.json` và `background.js` đã build.
3. Mở `edge://extensions` hoặc `chrome://extensions`, bật **Developer mode**, chọn **Load unpacked** và trỏ tới thư mục đó. Nếu đang dùng đúng thư mục vừa cập nhật, bấm **Reload** trên thẻ ISC4.
4. Kiểm tra **ISC4 Chat Exporter 3.2.0**. Tải lại các tab trò chuyện cũ rồi mở biểu tượng ISC4. Nếu thư viện của bản cài mới trống, vào **Library & Backup → Import files** và chọn bản sao đã lưu.

Xem [hướng dẫn test thủ công](HUONG-DAN-VI.txt) để kiểm tra từng bước trên Edge. Cài từ ZIP hoặc thư mục đã build không cần Bun.

## Lưu và tìm một hội thoại M365

1. Chọn **M365 Copilot → Open Copilot**. Mở một cuộc trò chuyện và chờ tin nhắn hiển thị.
2. Trong tab đó, mở ISC4 và chọn **Save visible chat**. Để chọn tab khác, vào **More tools → Choose a conversation tab**, chọn **Conversation tab** rồi **Save visible messages**. Kiểm tra số tin nhắn và nội dung đã lưu, nhất là với các cuộc trò chuyện dài. Trang có thể chỉ hiển thị một phần lịch sử tại mỗi thời điểm.
3. Mở **M365 Copilot → Saved M365 history**. Nhập tiêu đề vào **Search saved M365 conversations**, mở kết quả và chọn các tin nhắn cần giữ.
4. Mở **Export**, chọn **Readable Markdown** rồi **Export selected**. Mở tệp đã tải để đối chiếu các tin nhắn đã chọn.

Nếu trang đã hiện tin nhắn mà ISC4 vẫn không lưu được, chọn lại tab ở **Capture conversation → Refresh tabs** rồi mở **Troubleshoot capture → Download diagnostics**. Tệp chẩn đoán chứa số lượng phần tử trên trang để hỗ trợ kiểm tra lỗi nhận diện hội thoại.

Thư viện thuộc về bản cài ISC4 trong hồ sơ trình duyệt này. Khi đổi tài khoản Microsoft, các bản đã lưu vẫn ở trong thư viện. Nếu không thấy hội thoại, kiểm tra **Library & Backup** và xác nhận bạn đang dùng đúng hồ sơ trình duyệt.

## Kết nối Microsoft cho tổ chức

Chỉ cần cấu hình khi dùng **Account & Session**. Bạn cần **Application (client) ID** công khai của ứng dụng ISC4 do tổ chức đăng ký và **Redirect URI** của đúng bản extension đang dùng.

1. Trong **M365 Copilot → Account & Session**, chọn **Set up Microsoft**. Trong **Advanced settings**, bấm **Copy redirect URI**.
2. Người quản lý ứng dụng mở **Microsoft Entra ID → App registrations**, chọn ứng dụng ISC4 hoặc **New registration**. Với ứng dụng mới, chọn **Multiple Entra ID tenants** cho tài khoản cơ quan hoặc trường học rồi đăng ký.
3. Trong **Authentication → Add Redirect URI**, chọn **Single-page application (SPA)**, dán nguyên URI vừa sao chép và lưu. Trong **API permissions**, kiểm tra quyền **Microsoft Graph → Delegated permissions → User.Read**. Nếu tổ chức yêu cầu phê duyệt, quản trị viên thực hiện theo chính sách của tổ chức.
4. Trong **Overview**, sao chép **Application (client) ID** vào ô cùng tên trong ISC4 rồi chọn **Save settings**. ISC4 dùng OAuth 2.0 với PKCE. Bạn chỉ cần ID công khai, không cần tạo client secret.
5. Chọn **Sign in with Microsoft**, hoàn tất đăng nhập rồi bấm **Check connection**. Kiểm tra tên tài khoản hiển thị. **Advanced settings → Disconnect** ngắt kết nối trong ISC4 và giữ cấu hình ứng dụng.

Nếu Microsoft báo URI không khớp, lấy lại URI từ bản cài đang dùng và đối chiếu với mục SPA trong Entra, bao gồm cả phần `/m365`. Trình duyệt hoặc thư mục cài khác có thể tạo ra URI khác. Xem [đăng ký ứng dụng](https://learn.microsoft.com/en-us/entra/identity-platform/quickstart-register-app), [cấu hình URI chuyển hướng](https://learn.microsoft.com/en-us/entra/identity-platform/how-to-add-redirect-uri) và [quyền đọc hồ sơ Microsoft Graph](https://learn.microsoft.com/en-us/graph/api/user-get?view=graph-rest-1.0).

## Thư viện và định dạng xuất

- **Library & Backup** hỗ trợ chọn, sắp xếp và gộp nhiều tài liệu. **Remove local copy** chỉ xóa bản trong thư viện. Bản sao JSON có thể chứa dữ liệu gốc và nội dung riêng tư, hãy giữ ở nơi phù hợp.
- Nhập JSON của ISC4, M365 archive v1, một số bản xuất ChatGPT có cấu trúc mapping, Markdown, TXT và HTML. ISC4 lấy phần nội dung đọc được từ HTML. Tệp nhập không khôi phục hội thoại lên máy chủ.
- **Export** hỗ trợ Markdown, văn bản, JSON, HTML, DOCX, PNG, in PDF và ZIP kèm ảnh. Khi in PDF, chọn **Save as PDF** trong hộp thoại in. HTML thể hiện toán bằng MathML và dùng liên kết cho ảnh từ xa. DOCX giữ công thức TeX và liên kết ảnh. PNG là ảnh chụp phần chữ.
- **Markdown + assets ZIP** tải ảnh khi được cấp quyền. Xem `manifest.json` bên trong ZIP để biết ảnh nào đã tải. Tệp đính kèm và ảnh dùng liên kết tham chiếu có thể vẫn là đường dẫn.
- **Notion** dùng API chính thức. Chia sẻ trang đích với integration của bạn, nhập thông tin kết nối trong ISC4 và chọn **Connect & check**. Kiểm tra trang đích, chọn **Review & send**, đọc bản xem trước và xác nhận tạo trang nếu muốn gửi. Khóa trang đích chỉ lưu lựa chọn trong ISC4.

## Build từ mã nguồn

Các bước này dành cho người sửa mã. Từ thư mục gốc dự án, dùng Bun và Python qua uv.

```sh
bun install --frozen-lockfile
bun run build
uv run scripts/package-release.py
```

Build tạo `dist/isc4-extension`. Đóng gói tạo `dist/ISC4-Chat-Exporter-3.2.0-extension.zip`. Kiểm tra phiên bản và thư mục thực tế mà trình duyệt đang nạp sau mỗi lần build.

[Danh sách trang và đường dẫn được hỗ trợ](src/providers/registry.js) gồm ChatGPT, Claude, Gemini, DeepSeek, Grok, Microsoft Copilot, Microsoft 365 Copilot, GitHub Copilot, Perplexity, Yuanbao, NotebookLM, Kimi, Qwen, Doubao, Google AI Studio và Google Search AI. Chức năng lưu phụ thuộc vào cấu trúc nội dung trang hiện tại. [Mã đọc hội thoại](src/providers/capture.js) và [định dạng tài liệu](src/document.js) mô tả phạm vi dữ liệu.

ISC4 là dự án cộng đồng của **minh8356** ([ngayhomay](https://github.com/ngayhomay/copilot-chat-management)). Xem [thay đổi](CHANGELOG.md), [giấy phép MIT](LICENSE) và [ghi nhận bên thứ ba](THIRD-PARTY-NOTICES.txt). ISC4 không phân phối mã, dịch vụ hoặc tài nguyên SaveAI.
