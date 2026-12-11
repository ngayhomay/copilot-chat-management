# Đóng góp cho ISC4 Chat Exporter 3.1.4

Chủ sản phẩm minh8356, GitHub ngayhomay. Đọc [contract](docs/ISC4-CONTRACT.md) và [kiến trúc hiện tại](docs/ARCHITECTURE.md) trước khi thay đổi. `docs/MIGRATION-4.5.1.md` là khảo sát lịch sử, không phải danh sách capability đã triển khai.

## Môi trường và kiểm tra

- Bun >=1.3 build module ES trong `src/` và `extension/`.
- Node >=22.12 chạy `node:test`.
- `uv` quản lý Python cho runner trình duyệt và packager. Runner khai báo dependency riêng.

```sh
bun run build
node --test tests/*.test.cjs
python -m unittest discover -s tests -p test_release.py
uv run tests/browser_225.py
uv run tests/extension_checks.py
uv run scripts/package-release.py
```

Nếu runner yêu cầu cài Chromium, làm theo dependency/version khai báo trong runner; có thể dùng `CHROMIUM_EXECUTABLE` khi runner hỗ trợ. Kiểm tra extension bằng Load unpacked `dist/isc4-extension` trong Chromium tương thích Chrome 116+. Tắt userscript cũ trước khi thử M365 history tools. Sau cài/nâng cấp, reload tab M365 trước khi mở/gửi chat để observer `document_start` có mặt trước kết nối ChatHub.

Tách bằng chứng logic, fixture/browser, extension thật và tài khoản thật. Fixture provider chỉ chứng minh parser contract, không xác nhận DOM/API live. Không dùng lịch sử hoặc token thật trong fixture. Async test dùng sự kiện/trạng thái chính xác với timeout, không sleep cố định. Không khóa câu chữ tài liệu bằng test.

Kết quả theo phiên bản nằm trong [TEST-REPORT.md](TEST-REPORT.md). Không mang số đếm 2.3 sang bản mới. Ghi đúng lệnh, phạm vi và lỗi khi báo kết quả; packager không thay kiểm thử và không xác minh tenant thật.

## Ranh giới thay đổi

Build từ source graph hiện tại, không vá JS/TXT đã sinh. `source/` giữ bản 2.3 và lịch sử, không phải đầu vào build. `4.5.1_0/` là khảo sát bị ignore; không sao chép bundle, code, services, ảnh/font hay assets SaveAI vào sản phẩm.

16 adapter DOM độc lập có scope visible-only, history unknown. ChatGPT có loader active-branch API cho hội thoại hiện tại; provider khác có thể dùng response thụ động khớp route. Visible snapshot only luôn bỏ qua API. Không ghi full-history/API parity hay live-verified nếu chưa có bằng chứng. Poe/Tongyi chưa được hỗ trợ. Giữ lựa chọn ID chính xác, provenance, raw snapshot và không mở rộng tập xuất ngầm.

Library removal chỉ cục bộ. M365 history tools giữ prune một Accept, không đọc nội dung/backup; selected-delete giữ review, kiểm tra thay đổi, hai xác nhận và backup tùy chọn. Không thêm xóa ở provider khác hoặc retry POST lỗi/không rõ.

Browser-session capture của ISC4 là mã độc lập, chỉ nhận token từ socket ChatHub đã mở trên origin M365 được hỗ trợ. Giữ token trong bộ nhớ frame, xác minh cùng tài khoản/resource/thời hạn trước dùng và giữ giới hạn tuổi capture gốc cho JWE opaque; timestamp không phải expiry đã giải mã. Probe background chỉ được trả cờ có/không capture, không token/profile/nội dung. Không persist token, ghi log giá trị token, dùng clipboard/template/localhost hoặc reset sign-in. Companion CaptureStore chỉ là fallback tương thích. Không sao chép mã AGPL của project tham khảo vào bản MIT này.

Markdown không mang layout HTML. HTML an toàn; PDF là local print dialog. DOCX/PNG/assets phải báo đúng giới hạn, không hứa media fidelity. HTML import là nội dung readable qua inert parser, không khôi phục raw/role đã mất. Nội dung Notion dùng API chính thức với token phiên ở trusted extension storage, read/preview/create chủ động. Discovery phiên Notion chỉ đọc metadata trong tab đã đăng nhập; không xuất cookie, giả Origin, sync nền hoặc retry ghi tự động.

## Đóng gói, không publish

Sau build và các kiểm tra phù hợp, `uv run scripts/package-release.py` tạo:

- `dist/ISC4-Chat-Exporter-3.1.4-extension.zip` từ `dist/isc4-extension`.
- `dist/ISC4-Chat-Exporter-3.1.4-full.zip` với source/tài liệu và extension.
- Bản sao `ISC4-Chat-Exporter-3.1.4.user.js`, `.txt` và `SHA256SUMS.txt` trong `dist/`.

Root JS/TXT là cặp M365 tương thích byte-identical. Build ghi `build-info.json`; packager kiểm tra SHA-256 của source/output và inventory trước khi tạo archive, rồi kiểm tra phiên bản, manifest, từng entry ZIP và checksum, với timestamp cố định. Sửa source sau build phải build lại; không chỉnh fingerprint để bỏ qua lỗi. Không đóng gói thư mục bằng chứng `current`; bằng chứng lịch sử giữ nhãn phiên bản. Đóng gói không chạy test và không tạo GitHub release. [Ghi chú 3.1.2](docs/ISC4-RELEASE-3.1.2.md) là lịch sử migration trước đó, không tự chứng minh đã publish.

Giữ [LICENSE](LICENSE) và [THIRD-PARTY-NOTICES.txt](THIRD-PARTY-NOTICES.txt), kể cả attribution của mã M365 tái sử dụng. Branding UI ISC4 không thay nghĩa vụ giấy phép.

## Báo lỗi

Gửi phiên bản, trình duyệt, artifact đã cài, provider/host/path, bước tái hiện và mã lỗi. Với M365, ghi Scope từ API/known IDs/import; với export assets/Notion, ghi cảnh báo và trạng thái không rõ. Loại bỏ token, cookie, archive thật, nội dung chat và ID riêng trước khi chia sẻ.
