# M365 Copilot Exporter

**Sao lưu, đọc lại và quản lý lịch sử Microsoft 365 Copilot ngay trong trình duyệt.**

[English](docs/README.en.md) | [Kiến trúc](docs/ARCHITECTURE.md) | [Hướng dẫn](docs/USAGE.md) | [Kiểm thử](TEST-REPORT.md) | [Thay đổi](CHANGELOG.md)

Đây là userscript cài bằng Tampermonkey, dựa trên các dự án MIT của
[ganyuke](https://github.com/ganyuke/copilot-exporter) và
[Tim Moss](https://github.com/site-speed/M365-Copilot-Chat-Export-userscript).
Đây là bản bảo trì cộng đồng, không phải sản phẩm hoặc bản phát hành chính thức của Microsoft.

## Dự án dùng để làm gì?

Copilot lưu hội thoại trên dịch vụ Microsoft. Công cụ này giúp người dùng lấy
dữ liệu mà tài khoản hiện tại được phép đọc, lưu thành tệp do mình quản lý,
đọc lại ngoại tuyến và chủ động xóa các hội thoại khi cần.

| Nhu cầu | Chức năng | Lợi ích thực tế |
|---|---|---|
| Giữ bản sao hội thoại | Backup JSON giữ phản hồi gốc, dữ liệu chuẩn hóa, lỗi và metadata | Có bản lưu kiểm tra được, không chỉ ảnh chụp màn hình |
| Đọc và chia sẻ nội dung | Review ZIP với HTML liên kết, Markdown đầy đủ hoặc dễ đọc | Duyệt nhiều hội thoại, tìm nội dung và gửi bản đọc phù hợp |
| Chuyển đổi dữ liệu | Raw JSON và JSON dạng ChatGPT | Phục vụ xử lý tiếp bằng công cụ khác; không phải API khôi phục lịch sử |
| Mở lại bản sao | Import / restore locally | Đọc, tìm và xuất lại archive mà không ghi lên Copilot |
| Dọn một số hội thoại | Delete selected có review và tùy chọn backup | Kiểm tra đúng dữ liệu trước khi xóa có chọn lọc |
| Dọn nhanh tập ID đã biết | Prune all rồi Accept một lần | Xóa theo phạm vi hiển thị mà không tải nội dung từng hội thoại |
| Chẩn đoán danh sách rỗng hoặc đăng nhập | Kiểm tra sign-in, so sánh request profile, log có lọc | Phân biệt lỗi xác thực, lỗi cấu trúc và danh sách chưa xác minh |

Không cần triển khai backend hay cung cấp API key riêng. Userscript dùng phiên
đăng nhập Copilot đang có và chỉ gọi các endpoint Microsoft mà mã hỗ trợ.

## Cài đặt

1. Cài Tampermonkey trong trình duyệt Chromium phù hợp với chính sách của bạn.
2. Tải file `.user.js` tại [GitHub Releases](https://github.com/ngayhomay/copilot-chat-management/releases).
3. Mở Tampermonkey → Dashboard → exporter → Editor, thay **toàn bộ mã**, rồi Save.
4. Chỉ bật **một** bản exporter; tải lại trang Copilot bằng Ctrl+F5.
5. Mở **Copilot Backup** để quét, xuất, import hoặc quản lý hội thoại.

File `Copilot-<version>.txt` là bản dự phòng có nội dung byte-identical với
`.user.js`. Cập nhật tệp trên ổ đĩa không tự cập nhật userscript đã cài.
Các URL auto-update của upstream được bỏ để tránh ghi đè bản tùy biến.

Các trang được khai báo trong userscript: `m365.cloud.microsoft`,
`copilot.cloud.microsoft` và các đường dẫn chat được hỗ trợ trên
`microsoft365.com` / `www.microsoft365.com`. Cần đăng nhập tài khoản có quyền
Microsoft 365 Copilot; khả năng API thực tế còn phụ thuộc tenant và chính sách.

## Prune all và Delete selected khác nhau thế nào?

**Prune all → Accept là bắt đầu xóa, không tạo backup.** Hộp xác nhận hiển thị
số hội thoại và phạm vi ID trước khi bạn bấm Accept. Cancel không gửi lệnh xóa.

| Hành vi | Prune all | Delete selected |
|---|---|---|
| Đọc nội dung để đếm records | Không | Có |
| Duyệt riêng hội thoại trên 10 records | Không | Có |
| So sánh nội dung sau review | Không | Có |
| Xác nhận | Một nút Accept | Hai bước, gồm cụm xác nhận |
| Backup trước xóa | Không | Theo chế độ đã chọn, kèm xác nhận đã lưu |
| Bộ lọc và các dòng đang tick | Bỏ qua | Dùng tập được chọn |
| Tập ID | Chốt trước Accept | Chốt trong phiên review |

Nếu GetChats trả danh sách rỗng hợp lệ nhưng có ID đã biết từ trang/cache,
prune vẫn dùng các ID đó và ghi **Scope: known IDs only**. Đây không phải bằng
chứng rằng toàn bộ lịch sử tài khoản đã được liệt kê. ID phát hiện sau Accept
không tự được thêm vào lần xóa đang chạy.

Cả hai luồng giữ kiểm tra tài khoản và xác thực, gửi tuần tự và không tự gửi
lại lệnh xóa đã thử trong cùng tab/tài khoản. Kết quả lỗi hoặc không rõ sẽ dừng
lô. **Stop after current** cho request đang gửi kết thúc rồi không gửi mục kế
tiếp. API accepted không đồng nghĩa đã kiểm chứng độc lập việc biến mất ở mọi
giao diện hoặc hệ thống lưu giữ của Microsoft.

## Kiến trúc

```text
Trang Copilot + phiên đăng nhập
              |
         CopilotCore
   auth / discovery / API / log
              |
           ExportUI
    +---------+-----------+----------------+
    |                     |                |
 ArchiveCore          DeleteCore      QuickPruneCore
 raw + schema         review chọn     ID snapshot
 import + hash        hai xác nhận    một Accept
    |
 Markdown + ReportCore + ZIP
    |
 Tệp tải về do người dùng quản lý
```

Các lớp dữ liệu và renderer xử lý dữ liệu thuần; UI điều phối thao tác;
state machine xóa kiểm soát trạng thái và mục tiêu; lớp API quản lý xác thực và
ranh giới request. Bản phân phối là một userscript để cài trực tiếp.
Chi tiết module, luồng dữ liệu và giới hạn nằm trong [ARCHITECTURE.md](docs/ARCHITECTURE.md).

## Dữ liệu và giới hạn

- `backup.json` là archive chính; Markdown và ChatGPT JSON là định dạng phái sinh.
- Archive không mã hóa và chứa nội dung hội thoại gốc. Giữ riêng các file backup;
  không đưa chúng vào issue công khai.
- SHA-256 giúp phát hiện thay đổi dữ liệu, không chứng minh nguồn gốc hoặc mã hóa.
- Log lọc tokens, cookies và nội dung thông điệp; ID hội thoại vẫn có thể xuất hiện.
- Attachment chỉ có metadata/link, không có toàn bộ bytes của tệp đính kèm.
- Danh sách API có thể thiếu vì giới hạn, quyền, retention hoặc thay đổi endpoint.
- Import / restore locally **không hoàn tác xóa server và không tạo lại lịch sử Copilot**.
- Không có standalone viewer HTML đi kèm gói hiện tại; import JSON bằng exporter.
- Tất cả bằng chứng trình duyệt trong dự án dùng tài khoản và request giả lập.
  Chưa xác minh Tampermonkey/CORS/quyền xóa trên tenant thật.

## Phát triển và kiểm thử

Bun >=1.3 build từ module ES trong `src/`; Node >=22.12 chạy bộ logic.
`uv` quản lý Python cho Chromium runner và đóng gói phát hành.

```sh
bun run build
node --check M365-Copilot-Exporter-2.3.0.user.js
node --test tests/*.test.cjs
uv run --with playwright==1.58.0 playwright install chromium
uv run tests/browser_225.py
uv run scripts/package-release.py
```

Trên máy đã có Chrome, có thể đặt `CHROMIUM_EXECUTABLE` trỏ tới executable.
Xem [hướng dẫn phát triển](CONTRIBUTING.md) và [báo cáo kiểm thử](TEST-REPORT.md)
để biết phiên bản, kết quả hiện tại và cách phân biệt bằng chứng cũ với lần chạy mới.

Build tạo `M365-Copilot-Exporter-2.3.0.user.js` và `Copilot-2.3.0.txt`
có nội dung giống hệt nhau. Gói ZIP nằm trong `dist/`; đóng gói không chạy test
và không tự phát hành. `source/` chỉ giữ lịch sử, không tham gia build hiện tại.
Bản 2.3.0 đã đạt 170 kiểm thử logic và 35 ca Chromium giả lập; xem
`TEST-REPORT.md` để biết lệnh, phạm vi và giới hạn kiểm chứng.

Bản 2.3.0 tách module nhỏ theo trách nhiệm, dùng chung tiện ích ID/snapshot trong
`src/data.js` và lựa chọn thuần trong `src/selection.js`. `DeleteCore` chỉ giữ
selected direct/backup; mọi prune thuộc `QuickPruneCore`. Cách tách này giúp sửa
và kiểm thử từng phần mà không vá chuỗi trên bản cũ. Quyết định đã được chấp nhận,
được triển khai trong mã nguồn: [REDESIGN.md](docs/REDESIGN.md).

## Giấy phép và đóng góp

Phát hành theo [MIT](LICENSE), giữ bản quyền và ghi nhận upstream trong
[THIRD-PARTY-NOTICES.txt](THIRD-PARTY-NOTICES.txt). Báo lỗi kèm phiên bản,
bước tái hiện và log đã kiểm tra loại bỏ dữ liệu riêng. Không gửi token, cookie
hay archive hội thoại thật lên GitHub.
