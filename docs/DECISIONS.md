# Sổ quyết định (Decision Log)

Mỗi quyết định đã chốt có mã `D-xxx`. Khi thay đổi quyết định cũ: **không xóa** — thêm mục mới
ghi rõ "thay thế D-xxx". Ngày chốt ban đầu: 2026-12-26.

---

## D-001 — Nền tảng kỹ thuật: .NET 10 LTS + C# + Avalonia 11 (MVVM)

- **Trạng thái:** Đã chốt (người dùng xác nhận).
- **Bối cảnh:** Cần ứng dụng desktop chuyên nghiệp, chạy Windows trước, kiến trúc đa nền tảng, xử lý ZIP/XML và UI mượt.
- **Quyết định:** Dùng .NET 10 LTS, C#, Avalonia 11 theo mô hình MVVM. UI Windows-first nhưng không dùng công nghệ khóa cứng vào Windows (không WPF/WinUI) để có thể mang sang macOS/Linux ở M4.
- **Hệ quả:** Cần cài .NET 10 SDK trên máy phát triển (hiện chỉ có runtime 10.0.16). Cấu trúc solution tách `WordKey.Engine` (không phụ thuộc UI) và `WordKey.App`.

## D-002 — Phạm vi MVP: chỉ Word, chỉ `.docx`; `.doc` bắt buộc ngay sau phát hành đầu tiên

- **Trạng thái:** Đã chốt (người dùng xác nhận).
- **Bối cảnh:** Người dùng muốn sản phẩm dùng được sớm nhưng vẫn cần tài liệu `.doc` cũ (Word 97–2003) phổ biến ở Việt Nam.
- **Quyết định:**
  - MVP (v1.0, M1–M3): chỉ xử lý `.docx`.
  - Ngoài phạm vi MVP: `.doc`, `.docm`, `.dotx`, file mã hóa/mật khẩu, tài liệu có chữ ký số, PDF, Excel, PowerPoint.
  - **M4 — ngay sau bản phát hành đầu tiên:** `.doc` là hạng mục ưu tiên số 1, bắt buộc, không gộp chờ cùng các tính năng khác. Sau đó mới đến `.docm`, thư mục đệ quy + CLI, preset/font khác, macOS/Linux.
- **Hệ quả:** Ghi rõ trong `README.md`, `AGENTS.md`, `docs/PLAN.md`, `docs/PROGRESS.md`. Engine phải được thiết kế tách lớp đọc/ghi định dạng để thêm backend `.doc` ở M4.

## D-003 — Đích chuẩn hóa mặc định: Unicode NFC + Times New Roman

- **Trạng thái:** Đã chốt (người dùng xác nhận), có thể mở rộng.
- **Bối cảnh:** Cần một đích rõ ràng cho MVP nhưng không khóa cứng tương lai.
- **Quyết định:** Preset mặc định `Unicode NFC · Times New Roman`. Mọi thành phần text thường được đưa về NFC và font Times New Roman ở tất cả các slot (ascii/hAnsi/eastAsia/cs), xóa thuộc tính theme. Preset/font khác (Arial, giữ font hiện tại, tùy chỉnh) để M4; engine dùng `NormalizationPreset` thay vì hard-code.
- **Hệ quả:** UI hiển thị preset hiện tại nhưng MVP không cần màn hình chọn preset.

## D-004 — Ngoại lệ mặc định: giữ công thức và font ký hiệu, có báo cáo và opt-in ghi đè

- **Trạng thái:** Đã chốt (người dùng xác nhận).
- **Quyết định:** Mặc định **không đổi**:
  - Run công thức OMML (`m:oMath`, `m:oMathPara`, `m:r`) — giữ `Cambria Math`.
  - Font ký hiệu: `Wingdings`, `Wingdings 2`, `Wingdings 3`, `Webdings`, `Symbol`, `Marlett`, `MT Extra` trong `w:sym`, run ký hiệu (kể cả ký tự PUA) và bullet numbering.
  - Danh sách ngoại lệ được **báo cáo** cho người dùng (số lượng/vị trí/font); có tùy chọn opt-in ghi đè về font đích (mặc định tắt).
- **Hệ quả:** Fixture 10 kiểm tra cả hai phía: text thường → TNR, math/symbol giữ nguyên. Validator phân biệt ngữ cảnh `math`/`symbol`/`numbering` với `normal`.

## D-005 — Không ghi đè file gốc; đặt tên `ten_Unicode.docx`; lưu atomic

- **Trạng thái:** Đã chốt.
- **Quyết định:** Kết quả luôn là file mới cùng thư mục: `ten_Unicode.docx`; nếu trùng tên → `ten_Unicode (2).docx`, `(3)`, … Ghi vào file tạm cùng thư mục → kiểm chứng → đổi tên/thay thế atomic. Không bao giờ sửa file nguồn (kể cả khi người dùng chọn trùng tên).
- **Hệ quả:** Engine có trách nhiệm cấp phát tên duy nhất an toàn (tránh race) và dọn file tạm khi lỗi.

## D-006 — Engine thao tác trực tiếp ZIP/XML; Open XML SDK để xác thực

- **Trạng thái:** Đã chốt.
- **Bối cảnh:** Cần giữ nguyên tối đa cấu trúc tài liệu (field, tracked changes, comment, ảnh, theme…) thay vì dựng lại từ đối tượng cấp cao.
- **Quyết định:** Engine đọc/ghi part XML trực tiếp; chỉ sửa text node, thuộc tính font, theme; giữ nguyên các part khác (copy byte-for-byte khi không đổi). Dùng Open XML SDK (`DocumentFormat.OpenXml`) để mở/validate cấu trúc sau khi sửa (và hỗ trợ phân tích nếu tiện), không dùng nó để dựng lại toàn bộ tài liệu.
- **Hệ quả:** Phải tự xử lý chi tiết namespace/part; đổi lại an toàn dữ liệu cao. `docx_kit.py` + `validate_fixtures.py` là bản tham chiếu hành vi.

## D-007 — Nhận diện theo từng run, kết hợp gợi ý font + chấm điểm tiếng Việt + độ tin cậy

- **Trạng thái:** Đã chốt.
- **Quyết định:** Phân tích theo run (và có thể theo cụm run cùng codec trong đoạn). Tín hiệu:
  - Gợi ý font legacy (`.VnTime`, `.VnArial`, `VNI-Times`, `VISCII…`) → ưu tiên codec tương ứng.
  - Chấm điểm tiếng Việt sau khi giải mã thử (tần suất âm tiết/dấu hợp lệ) cho mọi codec ứng viên.
  - Mẫu đặc trưng cho trường hợp không có gợi ý font: mojibake (`Ã`, `áº`, `â€”`…), NFD/thứ tự dấu, VIQR (`^ ( + ` ' . ~ ?`).
  - Ngưỡng tin cậy: chỉ tự sửa khi chắc chắn; độ tin cậy thấp → UI hiện selector chọn codec ngay cạnh run/đoạn, không đoán bừa.
- **Hệ quả:** Fixture 03, 06, 07, 12 là bộ kiểm thử cốt lõi. Chữ ASCII/tiếng Anh không bao giờ bị "giải mã".

## D-008 — Chiến lược fixture: tổng hợp, sinh tự động, manifest là nguồn sự thật

- **Trạng thái:** Đã chốt.
- **Bối cảnh:** Chưa có file mẫu thật; cần bộ kiểm thử đầy đủ và tái lập được cho mọi loại lỗi.
- **Quyết định:** Viết tooling Python 3.12 (`tools/fixtures/`) sinh 13 cặp source/expected `.docx` + `fixtures/manifest.json`. Golden được sinh song song từ cùng một mô tả rồi chuẩn hóa font bằng `normalize_docx_for_expected()`. Engine C# sau này được đánh giá **theo ngữ nghĩa** (text, NFC, font, ngoại lệ, part bảo toàn, cấu trúc đặc thù) so với golden, không so sánh byte thô — trừ part bảo toàn.
- **Hệ quả:** Fixture `.docx` được commit/giữ lại; báo cáo `validation-report.json` / `word-open-report.json` là artifact sinh lại được (git-ignore). Không sửa tay file `.docx`.

## D-009 — Kiểm chứng bằng Microsoft Word thật qua COM (Windows); không dùng LibreOffice

- **Trạng thái:** Đã chốt.
- **Bối cảnh:** Máy phát triển có Microsoft Word 16.0, không có LibreOffice. Word là chuẩn tham chiếu thực tế của người dùng.
- **Quyết định:** `tools/fixtures/verify-with-word.ps1` mở ẩn, read-only, không convert, kiểm tra thống kê từng file; fail nếu không mở được hoặc tài liệu rỗng. Dùng cho fixture và sau này cho file engine tạo ra trên Windows. Trên macOS/Linux (M4) thay bằng kiểm chứng nội bộ (+ LibreOffice nếu có).
- **Hệ quả:** Script chỉ chạy trên Windows có Word; không thay thế kiểm tra trực quan rendering.

## D-010 — Thương hiệu & UI: Word Blue, một màn hình, một CTA, logo tài liệu + chữ A có dấu tích

- **Trạng thái:** Đã chốt (người dùng xác nhận).
- **Quyết định:** Bảng màu Word Blue (`#185ABD` chính, hover `#124A9C`, tint `#EAF2FB`, nền `#F5F6F8`, bề mặt `#FFFFFF`, chữ `#1F2328`, viền `#E1E4E8`, thành công `#107C10`, cảnh báo `#C77700`, nguy hiểm `#C50F1F`), font Segoe UI Variable. Quy trình một màn hình: thả file → tự phân tích → một nút "Sửa N tệp" → mở file/thư mục. Bảng chi tiết bên phải. Logo: tài liệu bo góc + chữ "A" cách điệu, dấu của "A" biến thành dấu tích, màu Word Blue; xuất SVG + ICO. Copy ngắn gọn, không giải thích dài dòng, không dialog thừa.
- **Hệ quả:** Chi tiết tại `docs/UI_UX.md`.

## D-011 — Quy trình tài liệu & agent notes

- **Trạng thái:** Đã chốt.
- **Quyết định:** Duy trì `AGENTS.md`, `README.md`, `docs/PLAN.md`, `docs/PROGRESS.md`, `docs/DECISIONS.md`, `docs/ARCHITECTURE.md`, `docs/CODECS.md`, `docs/FIXTURES.md`, `docs/UI_UX.md`. Mọi agent phải đọc `AGENTS.md` → `PROGRESS.md` → `PLAN.md` trước khi làm và cập nhật `PROGRESS.md` sau khi làm. Quyết định mới ghi vào `DECISIONS.md`.
- **Hệ quả:** Tài liệu là một phần của sản phẩm, không phải phụ lục.

## D-012 — Nguồn bảng mã & rà soát giấy phép trước phát hành

- **Trạng thái:** Đã chốt hướng xử lý; còn việc rà soát trước phát hành.
- **Bối cảnh:** Bảng 134 ký tự được trích từ `EcoDynIZW/vietnameseConverter` (GPL-2.0+), gốc `vietunicode.sourceforge.net/charset/`.
- **Quyết định:** Chỉ trích **dữ liệu ánh xạ** (sự kiện bảng mã) và mã hóa lại thành JSON, không sao chép mã nguồn R. Ghi công nguồn trong `vn_legacy_tables.json`, CODECS, README. Trước khi phát hành thương mại: rà soát giấy phép/điều khoản, nếu cần thay bằng bảng đối chiếu độc lập (ví dụ từ Unicode/VNI/TCVN chính thức hoặc kiểm chứng thủ công).
- **Hệ quả:** Đây là rủi ro pháp lý trung bình được theo dõi trong `PLAN.md`.

## D-013 — Tooling Python là tham chiếu phát triển, không đóng gói vào sản phẩm

- **Trạng thái:** Đã chốt.
- **Quyết định:** `tools/fixtures/*.py` và `.ps1` chỉ dùng để sinh/kiểm chứng fixture và làm đặc tả hành vi. Sản phẩm phát hành viết hoàn toàn bằng C# .NET. Test C# phải tái lập các test vector của `vietnamese_codecs.py`.
- **Hệ quả:** Không phụ thuộc Python runtime trong bản cài; tránh lệch hành vi bằng cách port bảng mã trực tiếp từ JSON.

## D-014 — Xử lý văn bản sạch: không sửa nội dung, chỉ xác nhận; test no-op/idempotent

- **Trạng thái:** Đề xuất mặc định — chốt lại khi làm M1/M2 (hành vi "engine không đổi gì trên đầu vào sạch" thì đã rõ). Engine M1 đã hiện thực đúng hướng này: file sạch → `Changed=false`, `OutputPath=null`, không tạo bản sao; vẫn chờ người dùng xác nhận ở M2.
- **Quyết định:** Văn bản đã đúng Unicode NFC và font đích → engine không thay đổi nội dung/font (idempotent; fixture 13 kiểm tra điều này). Về sản phẩm: nếu file không có gì để sửa, UI ghi "Đã chuẩn" và **không tạo bản sao `_Unicode` thừa** (trừ khi người dùng yêu cầu); nếu file vừa sạch vừa có file khác trong batch cần sửa thì chỉ xử lý các file cần sửa.
- **Hệ quả:** `FixResult` cần cờ `Changed`; UI hiển thị trạng thái "Đã chuẩn" thay vì nút sửa cho riêng file đó. Cần xác nhận lại với người dùng ở M2.

## D-015 — Giới hạn an toàn & định dạng bị từ chối

- **Trạng thái:** Đã chốt.
- **Quyết định:** Từ chối với thông báo ngắn, rõ, không sửa: `.doc`, `.docm`, `.dotx`, file mã hóa/mật khẩu, tài liệu có chữ ký số, PDF/Excel/PPT, file không phải OOXML hợp lệ. Không thực thi macro, không gọi mạng, không upload dữ liệu. Áp dụng giới hạn chống zip bomb/file quá lớn và xử lý lỗi theo từng file trong batch (một file lỗi không chặn các file khác).
- **Hệ quả:** Fixture cho các trường hợp từ chối sẽ bổ sung ở M0.6/M1 (hiện chưa có file mẫu mã hóa/chữ ký). M1 đã có test dựng file lỗi trực tiếp (không cần fixture `.docx`): `.doc`/`.docm`/`.dotx`, CFB/OLE, ZIP hỏng/rỗng, thiếu `word/document.xml`, `_xmlsignatures/`, macro, content-type template, quá nhiều entry, file bị khóa. Thông báo từ chối ngắn gọn bằng tiếng Việt; `WordKeyException` mang `Code`, `FilePath`, `Message`.

## D-016 — Chuẩn hóa font & đếm ngoại lệ theo đúng cấu trúc OOXML

- **Trạng thái:** Đã chốt (hiện thực M1).
- **Quyết định:**
  - **Phạm vi part xử lý:** story parts (`document`, header/footer, footnotes, endnotes, comments, glossary), `styles.xml`, `stylesWithEffects.xml` (như styles, không giữ symbol), `numbering.xml`, `theme/themeN.xml`, chart (`word/charts/chartN.xml`), diagram (`word/diagrams/*.xml`). Part khác copy **byte-for-byte** từ file nguồn.
  - **Story part:** mọi `w:rFonts` bình thường → xóa 4 theme attr, gán `ascii/hAnsi/eastAsia/cs` = font đích (giữ attr khác); nằm trong `m:oMath`/`m:oMathPara` → ép đủ 4 slot = `Cambria Math` (kể cả khi nguồn thiếu/khác), trừ khi `OverrideExceptions` → font đích; `w:rFonts` có slot font ký hiệu → giữ nguyên khai báo trừ khi `OverrideExceptions`. `w:sym` và glyph PUA không bị đụng. DRAWINGML `a:latin|ea|cs|sym` trong story/chart/diagram → typeface đích.
  - **Numbering:** chỉ sửa `w:lvl/w:rPr/w:rFonts` (giữ symbol trừ khi override).
  - **Theme:** `majorFont`/`minorFont` → `a:latin`, `a:ea`, `a:cs` = font đích (thêm nếu thiếu).
  - **Ngoại lệ báo cáo:** `Kind` cố định `"equation"`, `"symbol-run"`, `"numbering-bullet"` + `FontName`; đếm theo **đơn vị người dùng**: số `m:oMath` có `m:r`, số run ký hiệu (có `w:sym` font ký hiệu hoặc `w:rFonts` font ký hiệu; run không có chữ và không có `w:sym` bị bỏ qua), số **level bullet ký hiệu thực sự được dùng** (đi theo `numPr` của paragraph → chuỗi style `basedOn` → `num`/`abstractNum`, xét `lvlOverride`, `numId=0` tắt đánh số). `OverrideExceptions=true` → danh sách ngoại lệ rỗng.
  - **`FontAuditor`** (verification) đếm theo **slot khai báo** giống `_font_audit` của validator Python: fixture 10 = `Cambria Math (48)` (12 `rFonts` × 4 slot), `Wingdings (6)`, `Symbol (2)`; không tính Symbol của numbering mặc định.
- **Hệ quả:** Báo cáo cho người dùng (ExceptionCollector) và audit nội bộ (FontAuditor) có đơn vị khác nhau nhưng cùng nguồn sự thật; test golden khóa cả hai (fixture 10).

## D-017 — Ngưỡng nhận diện, chống dương tính giả & dấu câu VIQR

- **Trạng thái:** Đã chốt (hiện thực M1, đã kiểm chứng trên 13 fixture).
- **Quyết định:**
  - `VietnameseScorer.Score` = `allowedRatio × (0.55 + 0.45 × min(1, specific/(letters×0.10)))`: tỷ lệ chữ cái hợp lệ nhân độ đặc dấu, bão hòa ở mật độ 10%; chữ ASCII thuần = 0.55.
  - Thứ tự nhận diện: (1) text không NFC → `Nfd` 0.99 (surface legacy luôn precomposed); (2) có font hint + có non-ASCII + **không phải tiếng Việt sạch** → decode theo hint, nhận khi `decodedScore ≥ 0.85 && decodedScore ≥ surfaceScore − 0.02`; (3) mojibake cần chữ ký mojibake, `TryUndoMojibakeCp1252` đổi được text, `decodedScore ≥ 0.90`, `decodedScore ≥ surfaceScore + 0.03`, ≥ 2 chữ Việt; (4) VIQR ASCII cần chữ ký marker + `^`/`(`/`+` hoặc `dd`, `decodedScore ≥ 0.90`, `decodedScore − surfaceScore ≥ 0.15`, ≥ 2 chữ Việt; (5) không hint → thử TCVN3/VNI/VISCII khi có non-ASCII và không phải tiếng Việt sạch, nhận khi `decodedScore ≥ 0.93 && decodedScore ≥ surfaceScore + 0.04`, confidence tối đa **0.88** → hòa/không chắc → `Ambiguous` (UI hiện selector, kèm tối đa 4 phương án `CodecPreview`).
  - **Khóa an toàn:** run chỉ ASCII không bao giờ bị decode (fixture 12); text đã là tiếng Việt Unicode hợp lệ (`IsLikelyCleanVietnamese`: mọi chữ cái thuộc bộ cho phép, có ≥ 1 chữ > U+007F) không bị decode dù run còn tên font legacy.
  - **VIQR:** chỉ dấu `.`/`?` ở **vị trí cuối run** mới là dấu câu (giữ nguyên `WordKey.`, `dda^u?`); bên trong run là dấu thanh (`ba.n`, `chu? nghi~a`, `Tu+. do`).
  - Run có trong `FixOptions.Selections` (người dùng chọn codec hoặc giữ nguyên) được **bỏ qua khi verification** (không bị gắn cờ lại).
- **Hệ quả:** Không có fixture nào phải decode sai; fixture 07 (6 codec, không hint cho nhiều run) phân tích đúng từng run. Giới hạn đã biết: từ bị Word tách giữa chừng nhiều run có thể không đủ tín hiệu → người dùng chọn tay.

## D-018 — Kiểm chứng đầu ra trước khi công bố (temp → verify → publish)

- **Trạng thái:** Đã chốt (hiện thực M1).
- **Quyết định:** `FixAsync` ghi file tạm `~wordkey-<guid>.tmp` cùng thư mục nguồn (chỉ thay các part "dirty", entry khác copy byte-for-byte, giữ nguyên thứ tự ZIP), rồi `OutputVerifier` kiểm tra:
  - ZIP đọc được, thứ tự/tập entry khớp nguồn, part không sửa giống hệt nguồn, part bảo toàn giống hệt nguồn;
  - mọi XML parse được; font audit (không font ngoài đích trừ ngoại lệ, không theme attr); text NFC;
  - chạy lại detector trên output: không còn issue tự sửa được ngoài các run người dùng đã quyết định;
  - fingerprint cấu trúc bảo toàn: `w:instrText`, `w:fldSimple/@w:instr`, bookmark, metadata `w:ins`/`w:del`/`w:moveFrom`/`w:moveTo`, `w:delText`, `w:sym`;
  - Open XML SDK `OpenXmlValidator` chạy trên nguồn và output; chỉ chấp nhận lỗi trùng với baseline nguồn (output không phát sinh lỗi mới).
  Nếu fail → `WordKeyException(VerificationFailed)` kèm `Data["VerificationErrors"]`, xóa file tạm, không công bố. Công bố bằng `File.Move(temp, dest, overwrite:false)` với tên `ten_Unicode.docx`, trùng → `ten_Unicode (2).docx`…
- **Hệ quả:** Không bao giờ để lại file lỗi hoặc ghi đè nguồn; test golden chạy qua đúng đường verify này trên cả 13 fixture.

## D-019 — Mojibake UTF-8 ↔ CP1258 bên cạnh CP1252

- **Trạng thái:** Đã chốt (hiện thực M1, đã kiểm chứng bằng unit test; fixture CP1258 riêng sẽ bổ sung ở M0.6).
- **Quyết định:**
  - Bổ sung bảng byte Windows-1258 (`0x80–0xFF`, khác CP1252 ở `C3/CC/D0/D2/D5/DD/DE/E3/EC/F0/F2/F5/FD/FE`; không định nghĩa `8A/8E/9A/9E` cùng các byte `81/8D/8F/90/9D`).
  - `VietnameseCodecs.MojibakeFromUtf8Cp1258` (tham chiếu/test) và `TryUndoMojibakeCp1258` (encode CP1258 → decode UTF-8 strict → NFC, từ chối nếu byte không thuộc bảng hoặc UTF-8 không hợp lệ).
  - Detector `IssueKind.MojibakeCp1258`: chạy sau `MojibakeCp1252`, cùng chữ ký mojibake mở rộng (`Ă`), cùng ngưỡng `decodedScore ≥ 0.90 && decodedScore ≥ surfaceScore + 0.03` và ≥ 2 chữ Việt. Nếu CP1252 và CP1258 cho cùng text sau giải mã thì chỉ thêm một phương án (CP1252 thắng) — không tạo preview trùng.
  - `TryUndoMojibakeCp1258` ưu tiên đúng bảng CP1258 (không thử CP1252 thay thế) để tránh đoán sai bảng mã; text không khả đảo (ví dụ còn ký tự `Đ`/`Ơ` sạch) bị từ chối.
  - `MojibakeCp1258` dùng được trong `FixOptions.Selections` như mọi codec cụ thể.
- **Hệ quả:** Test C# phủ round-trip CP1258, khác biệt CP1252, vùng byte dùng chung, câu tiếng Việt có `Đ` không mã hóa được CP1258 (ném lỗi rõ ràng ở hàm mã hóa tham chiếu). Fixture 06 vẫn là CP1252; chưa có fixture `.docx` CP1258.

## D-020 — M2: kiến trúc Avalonia MVVM, hàng đợi phân tích, CTA & quy tắc UI

- **Trạng thái:** Đã chốt (hiện thực M2, 45 test ViewModel xanh; D-014 vẫn là **đề xuất** chờ người dùng xác nhận).
- **Bối cảnh:** Cần UI một màn hình theo `docs/UI_UX.md`, không chặn UI, một CTA duy nhất, test được không cần màn hình.
- **Quyết định:**
  - **Tách lớp:** `IWordKeyEngine` (`AnalyzeAsync`/`FixAsync`) trong `WordKey.Engine`; `WordKeyEngine` hiện thực; `MainViewModel(IWordKeyEngine, IShellService)` không tham chiếu kiểu UI. `ShellService` bọc `StorageProvider` (picker `*.docx`, nhiều tệp) + `Process.Start` mở tệp/thư mục (`explorer /select,` trên Windows). `WordKeyEngine.PreviewCodec(text, kind)` là hàm thuần dùng cho preview chọn codec thủ công.
  - **Hàng đợi phân tích:** tuần tự FIFO; mỗi item có `TaskCompletionSource` nên `AddPathsAsync` chờ phân tích xong; xóa item đang phân tích hủy `CancellationTokenSource` riêng. `SetOverrideExceptionsAsync(value)` hủy/toggle bị bỏ qua khi đang sửa hoặc đang phân tích; bật/tắt ghi đè sẽ phân tích lại mọi item chưa sửa (Ready/NeedsChoice/Clean), giữ nguyên item đã Fixed.
  - **Sửa hàng loạt:** tuần tự trên các item `Ready`; một `CancellationTokenSource` cho cả lô. Hủy giữa chừng: item đang sửa trở lại `Ready`, item đã sửa giữ `Fixed`, item chưa tới lượt vẫn `Ready`; status `Đã hủy` / `Đã hủy · đã sửa N tệp`. Lỗi một item → hàng lỗi (có "Thử lại" nếu retryable) và lô tiếp tục. Trong lúc sửa: chặn thêm/xóa/đổi ghi đè; CTA thành `Hủy`.
  - **CTA & hành động phụ:** ưu tiên `đang sửa → Hủy`; `Ready > 0 → Sửa N tệp`; `Fixed > 0 → 1 item: Mở tệp (+ phụ Mở thư mục); nhiều item: Mở thư mục (+ phụ Mở tệp nếu item đang chọn là Fixed)`; tất cả Clean → ẩn CTA, status `Tất cả tệp đã đúng chuẩn.`; còn lại → disabled `Sửa 0 tệp`. `ExecuteEnterAsync`: ưu tiên sửa khi có Ready, nếu không thì mở tệp đang chọn (Fixed/Clean).
  - **Lựa chọn thủ công theo run:** lưu theo `RunIssue.Key` (`PartName#ParagraphIndex#RunIndex`), sống qua phân tích lại. Mỗi issue có `Tự động` + 7 codec cụ thể + `Giữ nguyên`; preview cập nhật ngay bằng `PreviewCodec`. Issue `Giữ nguyên` bị loại khỏi kế hoạch/nhóm/subline; nếu không còn việc text (chỉ còn font) → Ready font-only; nếu không còn cả font → Clean (D-014 áp dụng ở UI, vẫn chờ xác nhận). File `NeedsChoice` không bao giờ bị tự động sửa; chọn `TCVN3/ABC` (hoặc codec) cho từng run mới chuyển Ready.
  - **Nạp tệp:** `.docx` → phân tích; thư mục kéo thả → chỉ `.docx` cấp 1 (không đệ quy), bỏ qua tệp khác im lặng; `.doc/.docm/.dot/.dotm/.dotx` → hàng lỗi không retryable (`Không hỗ trợ .doc`, `.docm`… kèm hướng dẫn lưu `.docx`); phần mở rộng khác (PDF, ảnh, `.txt`…) → không thêm, hiện hint `Chỉ hỗ trợ .docx.` 3 giây (trong bottom bar hoặc trong vùng thả khi danh sách rỗng); đường dẫn trùng (không phân biệt hoa thường) bị bỏ qua. `.docx` có macro → engine từ chối `UnsupportedFormat`; `ErrorMessages.Describe(Exception, path)` dùng thông báo engine và tiêu đề `Tệp có macro (.docm)`.
  - **Copy lỗi:** `ErrorMessages.Describe` map `WordKeyErrorCode` → tiêu đề + chi tiết ngắn theo `UI_UX.md` §6 (`FileLocked` → `Tệp đang được mở khóa` / `Tệp đang được mở. Đóng tệp trong Word rồi thử lại.`, `IoError` → `Không ghi được vào thư mục`…). Không có dialog thông báo lỗi; lỗi file hiển thị tại hàng + panel chi tiết.
  - **Bàn phím & kéo thả:** `MainWindow` gắn `KeyDown` ở chế độ tunnel (Ctrl+O, Ctrl+Shift+O, F1, Esc, Delete, ↑/↓, Enter). Esc theo thứ tự: đóng overlay → hủy đang sửa → thu gọn chi tiết → bỏ chọn. Khi focus ở `ComboBox`/`TextBox`/`MenuItem` thì bỏ qua phím danh sách (trừ F1/Esc/Ctrl+O/Ctrl+Shift+O); Enter không kích hoạt khi focus ở Button/CheckBox. Kéo thả dùng API `DataTransfer` mới của Avalonia 11.3 (`IAsyncDataTransfer`, `DataFormat.File`, `TryGetFilesAsync`), có overlay viền primary + nền tint; không nhận thả khi đang sửa. Double-click hàng Fixed/Clean mở tệp; chuột phải có menu `Mở tệp / Hiện trong thư mục / Xóa khỏi danh sách`.
  - **Giao diện:** theme token Word Blue trong `Styles/Theme.axaml`; logo/icon sinh bằng `tools/branding/generate_icons.py` (Pillow) → `assets/branding/logo.svg`, `wordkey.ico` (16…256), `wordkey-256.png`; app nhúng `Assets/wordkey.ico` + `logo-256.png`. Vùng thả có viền nét đứt vẽ bằng `Rectangle` (vì `Border` không có nét đứt). Cửa sổ nhớ kích thước/vị trí trong `%LocalAppData%\WordKey\settings.json` (kẹp trong vùng màn hình hợp lệ). `--smoke-test` mở/đóng cửa sổ ẩn rồi thoát mã 0 để kiểm tra XAML khởi tạo.
  - **Kiểm thử:** `tests/WordKey.App.Tests` test ViewModel với engine thật trên bản sao fixture trong thư mục tạm + `FakeShellService` + `FakeEngine` (móc hủy/lỗi). Không cần Avalonia runtime cho test ViewModel. Kiểm tra giao diện bằng `Avalonia.Headless` + Skia (script tạm ngoài repo, snapshot 8 trạng thái + cửa sổ nhỏ 880×600) — chỉ dùng khi phát triển, không phải test CI.
- **Hệ quả:** UI không gọi mạng, không đọc/ghi gì ngoài tệp người dùng chọn và `settings.json`; D-014 vẫn phải xác nhận trước khi coi là chốt sản phẩm. UI copy `.docm` vẫn từ chối ở bản 1.0 (xử lý thật ở M4).

## D-021 — M3: phát hành v1.0.0 dạng zip portable tự chứa (chưa ký số), quy trình Release, test chịu lỗi

- **Trạng thái:** Đã chốt cho v1.0.0.
- **Bối cảnh:** Cần bản chạy được cho người dùng Windows mà chưa có chứng chỉ ký số (Velopack/MSIX cần ký trước khi phát hành đúng chuẩn M3.4).
- **Quyết định:**
  - **Đóng gói:** `tools/build/publish.ps1` → `dotnet publish src\WordKey.App -c Release -r win-x64 --self-contained true` với `PublishSingleFile=true`, `IncludeNativeLibrariesForSelfExtract=true`, `EnableCompressionInSingleFile=true`, `PublishTrimmed=false`, `DebugType=none`, `DebugSymbols=false` → `artifacts\publish\win-x64\WordKey.exe` (một tệp, ~47 MB; tự chứa .NET, không cần cài runtime). Script chạy chính tệp publish với `--smoke-test` (chờ tối đa 30 giây, yêu cầu exit 0), rồi đóng gói `artifacts\release\WordKey-v<Version>-win-x64.zip` (gồm `WordKey.exe` + `README.txt` UTF-8 có BOM, thay `__VERSION__`; tệp nằm ở gốc zip) và `…zip.sha256` (SHA-256 thường, 2 dấu cách, LF). Thư mục `artifacts/` bị git-ignore.
  - **Chưa ký số:** Không có chứng chỉ → bản v1.0.0 là zip portable **chưa ký**, không installer, không auto-update. Ghi rõ trong README.txt, README, CHANGELOG, release notes (SmartScreen có thể cảnh báo). Khi có chứng chỉ sẽ làm installer ký số ở bản sau (Velopack/MSIX).
  - **GitHub Release:** `v1.0.0` tạo tại `main`; ghi chú phát hành cố định trong `docs/releases/v1.0.0.md`; đính kèm zip + `.sha256`; `CHANGELOG.md` theo Keep a Changelog (tiếng Việt). Workflow `.github/workflows/release.yml` (trigger `push` tag `v*`, `windows-latest`, `contents: write`) chạy lại `publish.ps1` (kèm smoke-test) rồi `gh release create`/`upload --clobber` + `gh release edit` với notes tương ứng — để bản phát hành sau tái lập được từ tag; nếu release đã tồn tại thì cập nhật asset.
  - **Giấy phép:** Chưa chọn `LICENSE` cho mã nguồn — D-012 vẫn mở (nguồn bảng mã GPL-2.0+ cần rà soát); không tự ý gán giấy phép thay người dùng.
  - **Chịu lỗi (M3.3):** `RobustnessTests` trong `WordKey.Engine.Tests`: tệp cắt cụt (0/4/60/512 byte), `word/document.xml` hỏng XML, payload ZIP hỏng, và 40 biến thể lật 1–4 byte ngẫu nhiên (seed cố định 20261226) — mọi lỗi phải là `WordKeyException`, không rò rỉ exception khác, không để lại tệp tạm `~wordkey-*`.
  - **Hiệu năng (M3.1):** Đo một lần trên máy dev bằng tài liệu tổng hợp 3.007 đoạn (lặp 500 lần 6 đoạn của fixture 01; 42.031 byte; không ảnh): Analyze 659 ms, Fix 3.105 ms, Fix lần 2 trên output 212 ms (`Changed=false`). Chỉ là số tham khảo, chưa tối ưu/đo tài liệu lớn có ảnh hoặc batch hàng chục tệp.
- **Hệ quả:** Người dùng tải zip, giải nén, chạy `WordKey.exe`; chưa có installer/cập nhật tự động/ký số. M3.1 (dữ liệu lớn, batch), M3.4 (ký số), M3.5 (Word 2016/2019, xem trực quan/in ấn) vẫn để mở và được ghi trong `docs/PROGRESS.md`.

## D-022 — M4: hỗ trợ `.doc` (Word 97–2003) qua Microsoft Word COM, kiểm tra CFB/FIB trước khi chuyển đổi

- **Trạng thái:** Đã chốt và hiện thực (v1.1.0). D-014 (tệp sạch → không tạo bản sao) vẫn là **đề xuất**, áp dụng cho cả `.doc` sạch.
- **Bối cảnh:** Người dùng Việt Nam còn nhiều tài liệu `.doc` cũ dùng TCVN3/VNI; yêu cầu M4 bắt buộc `.doc` ngay sau v1.0. Đọc/ghi nhị phân `.doc` thuần .NET khó giữ định dạng (bảng, ảnh, field, tracked changes); máy đích Windows có Microsoft Word. Phương án chuyển đổi có kiểm soát qua Word cho định dạng trung thực nhất, giữ bản gốc `.doc`.
- **Quyết định:**
  - **Trừu tượng chuyển đổi:** `ILegacyDocConverter { bool IsAvailable; string DisplayName; void ConvertToDocx(sourceDocPath, outputDocxPath, ct) }` trong `WordKey.Engine.Legacy`. `WordKeyEngine(ILegacyDocConverter? = null)` — mặc định `WordComDocConverter`; test/tiện ích có thể inject converter khác.
  - **`WordComDocConverter`:** late-bound COM tới `Word.Application` (chỉ Windows); `Visible=false`, `DisplayAlerts=0`, `AutomationSecurity=ForceDisable`, mở `Documents.Open(path, ConfirmConversions=false, ReadOnly=true, AddToRecentFiles=false, …, NoEncodingDialog=true)`, lưu `SaveAs2(output, wdFormatXmlDocument=12, …)`, `Close(wdDoNotSaveChanges)`, `Quit(wdDoNotSaveChanges)`, giải phóng COM; lỗi → `InvalidOperationException` (engine map `ConversionFailed`); hủy → `OperationCanceledException`. `BuiltInComInteropSupport=true` bắt buộc ở project thực thi (App, Engine.Tests, tool sinh fixture).
  - **`LegacyDocProbe` (chạy trước khi gọi converter):** đọc CFB/OLE + stream `WordDocument` (FIB); từ chối: không phải CFB/FIB Word (`NotADocx`: "Tệp không phải tài liệu Word .doc hợp lệ."), CFB hỏng (`CorruptDocument`), tệp mã hóa — cờ FIB `fEncrypted` (0x0100) hoặc entry `EncryptedPackage`/`EncryptionInfo` (`EncryptedDocument`), macro — storage `Macros` hoặc `_VBA_PROJECT_CUR` (`UnsupportedFormat`: "Tệp có macro (.doc)…"), tệp > 200 MB (`TooLarge`). Nhờ vậy Word không bao giờ nhận tệp mã hóa/macro. File thiếu/quyền/khoá map `FileNotFound`/`AccessDenied`/`FileLocked`.
  - **Thư mục tạm:** `%TEMP%\WordKey\convert\<guid>\converted.docx`; engine tự tạo/xóa (kể cả khi lỗi/hủy) trong `DocxSource.Dispose`; output của converter phải tồn tại và không rỗng, nếu không → `ConversionFailed`.
  - **Kết quả & cảnh báo:** với `.doc`, engine chạy đúng pipeline OOXML trên bản chuyển đổi, xác minh trên bản chuyển đổi (`OutputVerifier.Verify(temp, source.DocxPath, …)`) rồi công bố `ten_Unicode.docx` cạnh `.doc` gốc (trùng → `ten_Unicode (2).docx`); không bao giờ sửa `.doc`. `DocumentAnalysis.ConvertedFromLegacy` / `FixResult.ConvertedFromLegacy = true`; `FixResult.Warnings` thêm `Tệp .doc đã được chuyển sang .docx bằng <DisplayName>.` (cả khi tệp sạch/no-op). Mọi `WordKeyException` (kể cả lỗi intake của bản chuyển đổi) báo `FilePath` = đường dẫn `.doc` gốc. Tệp `.doc` sạch → theo D-014: `Changed=false`, `OutputPath=null`, không tạo bản sao.
  - **Mã lỗi mới:** `ConverterUnavailable` (máy không có Word; UI: `Cần Microsoft Word để chuyển .doc` + hướng dẫn lưu `.docx`, không retryable), `ConversionFailed` (chuyển đổi lỗi; UI: `Không chuyển được tệp .doc`, retryable).
  - **App/UI:** chấp nhận `.doc` ở picker (`*.docx`, `*.doc` + MIME `application/msword`), kéo thả tệp/thư mục (cấp 1, không đệ quy); `.docm/.dot/.dotm/.dotx` vẫn là hàng lỗi không retryable; hint đổi thành `Chỉ hỗ trợ .docx và .doc.`. Panel kế hoạch (Ready/NeedsChoice) hiện ghi chú `Tệp .doc sẽ được chuyển sang .docx bằng Microsoft Word trước khi sửa.`; kết quả Fixed hiện cảnh báo dưới mục **LƯU Ý**. `ErrorMessages.Describe(Exception, path)` ưu tiên thông báo engine cho `.doc`/`.docx` `UnsupportedFormat` với tiêu đề `Tệp có macro (.doc)` / `Tệp có macro (.docm)`.
  - **Fixture & test:** 3 fixture `.doc` tổng hợp (`fixtures/legacy-doc/01_tcvn3_vntime.doc`, `05_unicode_nfd.doc`, `12_english_in_legacy_fonts.doc`) sinh từ fixture `.docx` tương ứng bằng Word COM qua `tools/fixtures/make_doc_fixtures.ps1` → `tools/fixtures/make_doc_fixtures/` (C# chạy ổn định hơn PowerShell COM trong môi trường này); `.doc` đánh dấu binary trong `.gitattributes`. Test engine: CFB/FIB dựng tay + converter giả + test Word thật (tự bỏ qua nếu `!IsAvailable`); App test dùng `FakeLegacyConverter` headless; App tests và engine test chạy được trên Linux CI (nhánh Word trả về sớm).
  - **Version:** `1.1.0` (App csproj, `publish.ps1` mặc định); tag `v1.1.0` → `release.yml` đăng GitHub Release mới.
- **Hệ quả:**
  - `.doc` phụ thuộc Microsoft Word trên máy; máy không có Word nhận thông báo rõ thay vì đoán. Định dạng sau chuyển đổi do Word quyết định (Word có thể thêm theme/style riêng); engine chỉ chuẩn hóa trên `.docx` do Word tạo.
  - Chưa hỗ trợ `.docm/.dot/.dotm/.dotx`; chưa có converter thay thế (LibreOffice/thư viện thuần .NET); chưa kiểm chứng `.doc` có ảnh/bảng/field phức tạp, macro/mã hóa thật hay tài liệu thật của người dùng; chưa đo hiệu năng `.doc` lớn. Ghi trong `docs/PROGRESS.md` và `docs/FIXTURES.md`.
  - Chuyển đổi chạy trên luồng nền tuần tự (hàng đợi phân tích/sửa của app), không chặn UI; hủy giữa chừng dọn thư mục tạm.
