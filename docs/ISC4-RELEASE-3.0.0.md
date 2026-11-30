# ISC4 Chat Exporter 3.0.0

Trạng thái: chuẩn bị bản 3.0.0 cục bộ, **chưa xác nhận publish GitHub/store**. Chủ sản phẩm **minh8356**, GitHub **ngayhomay**. Kết quả kiểm thử cuối chờ báo cáo chạy thực tế, không kế thừa số đếm 2.3.

## Thay đổi chính

- MV3 extension là bản chính, workspace/sidepanel và library cục bộ; UI dùng ISC4.
- Document schema v1, chọn message theo ID, thứ tự và combine snapshot có provenance.
- 16 adapter DOM độc lập: ChatGPT, Claude, Gemini, DeepSeek, Grok, Microsoft Copilot, Microsoft 365 Copilot, GitHub Copilot, Perplexity, Yuanbao, NotebookLM, Kimi, Qwen, Doubao, Google AI Studio, Google Search AI. Chỉ visible-only, history unknown, chưa live-verified. Không hỗ trợ Poe/Tongyi và không cam kết API/full-history parity với nguồn khảo sát 4.5.1.
- Semantic Markdown, safe HTML, local Print / Save as PDF, DOCX, PNG, JSON/TXT và assets ZIP.
- Notion official API: đọc, preview và xác nhận tạo page; token phiên trong trusted extension storage. Không cookie clipper, autonomous sync hay tự retry ghi; page thiếu được cảnh báo.
- Legacy reader giữ M365 archive v1/ChatGPT mapping; import ISC4 JSON/library và Markdown/TXT. Có HTML export import inert vào readable content.
- M365 history tools mở workflow riêng. Prune một Accept, không đọc nội dung/backup; selected-delete giữ review/hai xác nhận và backup tùy chọn. Provider khác không có xóa.

## Cài và nâng cấp

Chạy `bun run build`, bật Developer mode ở `chrome://extensions` hoặc `edge://extensions`, Load unpacked `dist/isc4-extension`. Chrome tối thiểu 116 hoặc Chromium tương thích. Giải nén extension ZIP trước nếu cài từ gói cục bộ.

Backup library trước cập nhật, build lại, Reload extension rồi refresh tab hội thoại. **Tắt userscript exporter cũ trước khi dùng M365 history tools**, tránh hook/giao diện trùng. Root `ISC4-Chat-Exporter-3.0.0.user.js` và `.txt` giống hệt là bản M365 tương thích độc lập, không thay workspace extension. Bản 2.3 được lưu dưới `source/`.

## Artifact cục bộ

```sh
bun run build
uv run scripts/package-release.py
```

Đầu ra gồm `dist/isc4-extension`, root JS/TXT nói trên; packager tạo `dist/ISC4-Chat-Exporter-3.0.0-extension.zip`, `dist/ISC4-Chat-Exporter-3.0.0-full.zip`, JS/TXT copies và `dist/SHA256SUMS.txt`. Đóng gói không chạy test hay publish.

## Giới hạn cần biết

PDF dùng hộp in trình duyệt, không tự tải PDF. DOCX chỉnh sửa được nhưng ảnh là link, toán TeX và nội dung lồng phức tạp làm phẳng. PNG là snapshot chữ, không nhúng media. HTML không thực thi script/HTML tùy ý; ảnh ngoài là link. Assets chỉ tải khi yêu cầu/cấp quyền, lỗi và mục chưa tải ở manifest; attachment/reference-style image có thể vẫn là link.

Library removal chỉ cục bộ; import không khôi phục server hoặc hoàn tác xóa. Archive/library không mã hóa. Fixture không chứng minh website hoặc tenant thật; cần đọc báo cáo kiểm thử theo đúng phiên bản, không gọi số đếm cũ là kết quả 3.0.0.

Không ship code/services/assets SaveAI; `4.5.1_0/` bị ignore và không phải đầu vào build. LICENSE và third-party notices được giữ theo nghĩa vụ pháp lý. Tài liệu khảo sát cũ mô tả phương án/nguồn, không phải capability hiện hành.
