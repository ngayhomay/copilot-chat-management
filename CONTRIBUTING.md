# Phát triển và đóng góp

## Môi trường và lệnh

- Bun >=1.3 để build module ES bằng `scripts/build.js` và `Bun.build`.
- Node.js >=22.12 để chạy bộ `node:test`.
- `uv` quản lý Python cho Chromium runner và đóng gói.
- Python Playwright 1.58.0 khai báo trong metadata của runner; dùng Chromium đã cài hoặc `CHROMIUM_EXECUTABLE`.

```sh
bun run build
node --check M365-Copilot-Exporter-2.3.0.user.js
node --test tests/*.test.cjs
uv run --with playwright==1.58.0 playwright install chromium
uv run tests/browser_225.py
uv run scripts/package-release.py
```

Windows PowerShell dùng Chrome có sẵn:

```powershell
$env:CHROMIUM_EXECUTABLE = 'C:/Program Files/Google/Chrome/Application/chrome.exe'
uv run tests/browser_225.py
```

Runner chặn request ngoài, dùng storage, tài khoản và API giả lập. Không thay fixture
bằng token hay lịch sử tenant thật. Kết quả hiện tại nằm trong thư mục bị bỏ qua
`tests/browser-evidence/current/`; bằng chứng lịch sử 2.2.5 được ghi riêng.
`CASE_NAME`, `CASE_START`, `CASE_LIMIT` chọn ca cụ thể. Tập rỗng phải thất bại;
chạy một phần không phải bằng chứng cho cả bản phát hành. `SCRIPT_UNDER_TEST`
chọn userscript khác cho hai bộ kiểm thử. Ghi lệnh và kết quả thực tế trong
`TEST-REPORT.md`, không dùng số đếm baseline để xác nhận bản mới.

## Kỷ luật thay đổi

Đọc test của hành vi trước khi sửa. Source hiện tại nằm trong `src/`, còn `source/`
chỉ giữ lịch sử và nguồn gốc. Không sửa tay JS/TXT đã sinh hoặc vá bản lịch sử để build.
[Quyết định 2.3.0](docs/REDESIGN.md) đã được chấp nhận, triển khai và xác minh đang thực hiện.

Giữ module nhỏ, có trách nhiệm rõ. `data.js` chia sẻ tiện ích ID/snapshot;
`selection.js` giữ lựa chọn thuần. Chỉ chia sẻ helper khi các bên có cùng ngữ nghĩa,
không thêm abstraction cho nhu cầu giả định. `DeleteCore` chỉ giữ selected
direct/backup; mọi prune thuộc `QuickPruneCore`.

Chuẩn hóa biến thể giao thức đã hỗ trợ tại ranh giới. Không âm thầm chấp nhận
danh sách mơ hồ, tài khoản khác hoặc kết quả ghi không chắc chắn. Prune vẫn chỉ
một Accept, không đọc nội dung hay backup. Selected-delete vẫn có review,
hai xác nhận và backup tùy chọn. Dùng promise/event hoặc assertion trạng thái có
timeout cho test async, không dùng sleep cố định. Giữ raw backup đầy đủ và log đã lọc riêng.

Sửa văn bản thuần không cần test khóa câu chữ. Schema, metadata phiên bản,
JS/TXT giống hệt nhau và hành vi thật cần được kiểm tra. Giữ thông báo MIT upstream.

## Đóng gói

Sau khi kiểm tra bản phát hành, chạy `uv run scripts/package-release.py`.
Đầu ra gồm `M365-Copilot-Exporter-2.3.0.user.js`, `Copilot-2.3.0.txt` giống hệt
và ZIP trong `dist/`. Packager kiểm tra phiên bản filename/metadata/runtime,
các entry ZIP và checksum. Timestamp entry cố định giúp đầu vào không đổi tạo ZIP
giống nhau. Manifest trong ZIP bao phủ nội dung; `dist/SHA256SUMS.txt` bao phủ ZIP
và hai asset độc lập. `source/SHA256SUMS-2.2.5-original.txt` là manifest lịch sử,
không phải checksum mới.
Kết quả browser cục bộ hiện tại không được đóng gói; bằng chứng lịch sử giữ nhãn.
Đóng gói không chạy test và không publish GitHub. Ghi chú dùng cho
`gh release --notes-file` nằm ở `docs/RELEASE-2.3.0.md`.

## Báo lỗi

Gửi phiên bản đã cài, trình duyệt/userscript manager, bước tái hiện, kết quả mong
đợi, mã lỗi và log đã kiểm tra dữ liệu riêng. Nêu rõ danh sách từ API, known IDs
only hay import. Không đưa backup, token, cookie hoặc ID chưa kiểm tra lên issue công khai.
