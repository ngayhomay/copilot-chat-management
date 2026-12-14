# Changelog

## 3.2.0 - M365 workspace, 2026-12-14

- Open M365 Copilot from any tab. Show one account action at a time, with a separate saved history search and a shortcut to capture visible messages.
- Verify a work or school profile through an operator-configured Microsoft Entra app with PKCE and delegated Graph User.Read.
- Keep the existing library, document selection, export formats and explicit Notion API operations. Group advanced and removal actions under disclosures.
- Ship one extension ZIP. This replaces the previous userscript and browser-session tools. Server history loading, remote deletion, passive API capture, ChatGPT API loading and Notion web session discovery are unavailable in this build.

## 3.1.5 - Edge root pages and native session discovery, 2026-12-11

- Open M365 session/history tools from exact-host root and portal tabs in the popup/workspace; capture rendered Copilot cloud root and locale-root conversations.
- Discover JWTs from successful resource fetch/XHR headers and bounded page caches, including the cloud Substrate resource, without requiring a chat socket. Opaque JWE remains socket-bound.
- Select session candidates for the independently resolved account; preserve capture deadlines, explicit import, quarantine and account guards.
- Render shadow UI with constructable stylesheets under strict page CSP and Trusted Types. Page connection policies still apply.
- Deliver both the MV3 extension and top-document M365 userscript, with synthetic Chromium/Edge runtime coverage and installation guidance.

## 3.1.4 - M365 session status and recovery, 2026-12-11

- Show local browser-session readiness, expiry and rejection before explicit import, without displaying credentials or contacting Microsoft.
- Guide recovery through a fresh socket and **Use browser session token**; keep sign-in checks and deletion reviews explicit.
- Preserve rejected-token quarantine over account switches, suspend account-bound requests when a resolved identity disappears, and invalidate existing deletion guards.
- Keep the newest successfully opened capture when an older socket opens late; retain the original opaque-token deadline.
- Add synthetic MV3 recovery/expiry regressions and a live-tenant acceptance checklist whose live checks remain unrun.

## 3.1.3 - M365 browser session integration, 2026-12-11

- Capture JWT and supported direct/RSA JWE credentials from opened M365 ChatHub sockets in page memory, using independently authored ISC4 code.
- Add **Use browser session token** to the existing M365 history tools; validate the current account, resource and lifetime before read-only verification.
- Retain explicit compatibility with the upstream page CaptureStore format, while excluding it from automatic cache discovery.
- Select the owning M365 document using credential-free frame probes and document-ID injection; reject ambiguous candidates and ignore stale companion hints.
- Keep opaque-token freshness tied to its original capture and preserve 401 quarantine, account guards and existing deletion confirmations.
- Build and verify the new capture bundle, expand native/iframe/MV3 regressions, and document installation and supported scope in [the integration record](docs/M365-BROWSER-3.1.3.md).

## 3.1.2 - migration audit, 2026-11-30

- Enforce visible-only DOM capture and reject navigation/ChatGPT identity mismatches.
- Preserve metadata-only recaptures, existing v1 snapshot IDs and different hash collisions.
- Reject corrupt/duplicate-ID library storage without overwriting it; deduplicate nested collections by original provenance.
- Validate package/runtime/manifest identity and fingerprint build inputs/outputs before packaging.
- Install Chromium before browser-dependent module tests; derive runner versions from package.json.
- Pin verified Node 24 action revisions and uv 0.13.9; invalidate Python cache on inline dependency changes.
- Reconcile current documentation and record migration scope, configuration values and upgrade steps.

## 3.1.1 - auto capture / simplified Notion, 2026-10-29

- Main Capture auto-loads current ChatGPT chat,explicit visible-only secondary mode.
- Parser preserves tool/thinking/image references and marks unsupported blocks instead of rejecting the whole chat.
- Notion Connect & check includes destination verification;compact main flow,optional advanced tools.
- Clear valid-token/blocked-destination states,timeouts,no write replay.

## 3.1.0 - local full conversation / Notion workflow, 2026-10-29

- ChatGPT current conversation active API loader, explicit branch/raw coverage.
- Diagnose iframe/open-shadow structural counts, no content export.
- Notion persistent destination lock and verified connection/preflight before preview.
- Explicit manual token renew portal; web session/API/MCP remain separate credentials.

## 3.0.2 - bản sửa ChatGPT cục bộ, 2026-10-28

- Nhận dạng ChatGPT data-turn/content-unit bên trong main; giữ role và stable ID.
- Thêm Diagnose capture để tải structural counts an toàn, không cần Console.
- Regression hai cấu trúc ChatGPT từng bị bỏ sót;20 MV3 checks qua. Chưa live-verified.

## 3.0.1 - bản sửa cục bộ,2026-10-28

- Giữ nguyên lỗi collector qua executeScript, không hiện schema error khi không có result.
- Chuyển DOM capture sang isolated world; regression CSP/loading/page helpers.
- Browser-session Notion workspace/destination scan và search, phân biệt token API/MCP.
- Tài liệu kết nối: `docs/NOTION-CONNECTIONS.md`; không ghi dữ liệu Notion trong setup.

## 3.0.0 - chuẩn bị cục bộ, 2026-10-26

- Chốt ISC4 Chat Exporter, chủ sản phẩm minh8356, GitHub ngayhomay. Chưa xác nhận publish GitHub/store.
- Chuyển bản chính sang MV3 extension với workspace/sidepanel, library cục bộ, lựa chọn message, thứ tự và gộp snapshot có provenance.
- Thêm 16 adapter DOM viết độc lập, chỉ visible-only và history unknown. Chưa live-verified, không cam kết tương đương API/full-history với nguồn khảo sát 4.5.1; không khai báo hỗ trợ Poe/Tongyi.
- Tách semantic Markdown khỏi safe HTML; thêm local Print / Save as PDF, DOCX chỉnh sửa được, PNG snapshot chữ và assets ZIP có manifest lỗi. PDF không tự download; DOCX ảnh-link/toán-TeX/nested flattening; PNG không nhúng media.
- Thêm Notion API chính thức với token phiên trong trusted extension storage, thao tác read/preview/create chủ động và cảnh báo thiếu dữ liệu. Không cookie clipper, sync nền hoặc tự retry ghi.
- Import ISC4 document/library JSON, M365 archive v1, ChatGPT mapping và Markdown/TXT; chưa HTML import. Xóa library chỉ cục bộ, import không phục hồi server.
- Giữ M365 history tools riêng: prune một Accept không đọc nội dung/backup, selected-delete review và hai xác nhận; không xóa ở provider khác. Tắt userscript cũ trước khi mở workflow trong extension.
- Build `dist/isc4-extension` và root `ISC4-Chat-Exporter-3.0.0.user.js`/`.txt` tương thích M365. Package tạo extension/full ZIP trong `dist/`, không chạy test hay publish. Bản 2.3 được lưu dưới `source/`.
- Không ship code/services/assets SaveAI. Thư mục khảo sát `4.5.1_0/` bị ignore; giữ LICENSE/notices pháp lý.

Kết quả kiểm thử 3.0.0 chờ báo cáo chạy thực tế. Số đếm lịch sử bên dưới không xác nhận bản mới. Xem [ghi chú 3.0.0](docs/ISC4-RELEASE-3.0.0.md).

## 2.3.0 - 2026-10-26

- Chuyển sang module ES trong `src/`, build trực tiếp bằng Bun qua `scripts/build.js` thay vì vá bản lịch sử.
- Tách tiện ích ID/snapshot vào `data.js`, lựa chọn thuần vào `selection.js`; giữ module nhỏ theo trách nhiệm thực tế.
- `DeleteCore` chỉ quản lý selected direct/backup. `QuickPruneCore` quản lý mọi prune, không còn nhánh reviewed-prune trong `DeleteCore`.
- Giữ prune một Accept, không đọc nội dung hay backup; giữ review, hai xác nhận và tùy chọn backup của selected-delete.
- Chuyển đóng gói sang `scripts/package-release.py`; giữ bản JS/TXT giống hệt nhau và ZIP trong `dist/`.
- Chuẩn hóa biến thể giao thức đã hỗ trợ tại ranh giới, không nới quyền xóa hoặc tự gửi lại request không rõ kết quả.
- Sửa cột review bị ảnh hưởng bởi selector mobile của bảng lịch sử; các control review xếp dọc trên màn hình nhỏ.
- Sửa Stop trong khoảng xác thực cuối của selected-delete để không gửi POST mới sau khi đã hủy; thêm regression direct/backup ở module và trình duyệt.

Đạt 170 kiểm thử logic và 35 ca Chromium giả lập. Xem [quyết định kiến trúc](docs/REDESIGN.md),
[ghi chú phát hành](docs/RELEASE-2.3.0.md) và `TEST-REPORT.md` cho kết quả thực tế.

## 2.2.6 - local release preparation

- Add Vietnamese and English project overviews, architecture, usage and contributor documentation.
- Restore standalone MIT license and third-party notices referenced by the userscript.
- Correct the README generated inside review ZIPs to distinguish one-Accept prune from reviewed selected deletion.
- Correct readable Markdown exporter-version metadata and remove the claim that a standalone viewer is included.
- Make build input/output explicitly UTF-8 with LF line endings.
- Make the Chromium runner portable with pinned Python dependency metadata, optional executable path and a failing empty-case selection.
- Replace fixed test sleeps with completion/state signals; retain all 167 logic cases and the 33 browser scenarios.
- Preserve single-Accept prune, selected-delete review and archive schema behavior.

This local preparation was not published. The confirmed redesign is tracked as
2.3.0 in `docs/REDESIGN.md`.

## 2.2.5 - supplied baseline

- Introduce QuickPruneCore and one-Accept prune with no content reads, fingerprints or backup.
- Show a frozen API/known-ID scope before confirmation.
- Preserve account guards, stop-after-current behavior and no automatic delete replay.
- Keep the selected-delete state machine unchanged from 2.2.4.
- Supplied evidence records 167 passing Node tests and 33 synthetic Chromium cases.

## 2.2.4 - retained source

Retained as historical input and provenance for the supplied custom build;
see `CHANGES-2.2.4-to-2.2.5.diff` for its transition to 2.2.5.
