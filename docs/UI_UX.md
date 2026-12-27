# Thiết kế UI/UX WordKey

Cập nhật: 2026-12-27 · Nền tảng: Avalonia 11 (MVVM) · Ngôn ngữ UI: tiếng Việt · Phong cách: Office-style, Word Blue · Hỗ trợ `.docx` + `.doc` (từ v1.1.0)

## 1. Nguyên tắc trải nghiệm

1. **Một màn hình, một CTA.** Thả file → app tự phân tích → nút duy nhất **"Sửa N tệp"** → xong có ngay "Mở file" / "Mở thư mục". Không wizard, không bước xác nhận thừa, không dialog chúc mừng.
2. **Không giải thích dài dòng.** Copy ngắn, cụ thể, tiếng Việt tự nhiên; nhãn nút là động từ + kết quả; lỗi nói rõ file nào + vì sao + làm gì tiếp.
3. **Tin cậy bằng sự minh bạch.** Người dùng thấy rõ file nào sửa được, sửa gì (bảng mã, số đoạn/run, font sẽ đổi), cái gì được giữ nguyên (công thức, ký hiệu), và kết quả nằm ở đâu. Không giấu ngoại lệ.
4. **Không bao giờ ghi đè.** UI nói rõ "Bản gốc được giữ nguyên" ở nơi kết quả xuất hiện; tên file kết quả là `ten_Unicode.docx`.
5. **Mượt như native.** Không chặn UI khi phân tích/sửa; có skeleton/tiến trình theo file; chuyển trạng thái nhẹ nhàng 120–200 ms; không giật layout.
6. **Mặc định đúng, tùy chọn sâu.** Các tùy chọn ít dùng (ghi đè ngoại lệ, chọn font khác, chọn codec thủ công) nằm ở nơi ngữ cảnh cần, không chiếm chỗ mặc định.

## 2. Thương hiệu

### 2.1 Logo
- **Ý tưởng:** tờ tài liệu bo góc (góc gấp nhẹ ở đỉnh phải) + chữ **"A"** cách điệu ở giữa; nét chéo/dấu của "A" kéo dài thành **dấu tích (✓)** — thể hiện "chữ đúng, đã sửa xong".
- **Màu:** Word Blue `#185ABD` làm nét chính; dấu tích dùng cùng màu hoặc trắng trên nền xanh; có thể nhấn nhẹ `#107C10` (rất tiết chế) hoặc chỉ một sắc xanh.
- **Định dạng:** SVG gốc (24/32/48/256 viewBox), xuất `.ico` đa kích thước 16/20/24/32/48/64/128/256; bản monochrome trắng cho taskbar/tray; bản đơn sắc đen cho in.
- **Vùng an toàn:** ≥ 15% cạnh; không đổ bóng nặng, không gradient cầu kỳ; phẳng, sắc nét ở 16px.
- **Sử dụng:** icon app + taskbar + installer + header màn hình chính (logo 24px + wordmark "WordKey" 16px semibold, màu text chính; chữ "Key" không đổi màu cầu kỳ).

### 2.2 Bảng màu (design tokens)

| Token | Hex | Dùng cho |
|---|---|---|
| `Brand.Primary` | `#185ABD` | Nút chính, logo, link, trạng thái chọn, focus ring |
| `Brand.Hover` | `#124A9C` | Hover nút chính, pressed |
| `Brand.Tint` | `#EAF2FB` | Nền vùng kéo thả khi hover, highlight nhẹ, badge thông tin |
| `Bg.Canvas` | `#F5F6F8` | Nền cửa sổ |
| `Surface` | `#FFFFFF` | Thẻ file, panel chi tiết, thanh trên |
| `Text.Primary` | `#1F2328` | Chữ chính |
| `Text.Secondary` | `#5B6470` (đề xuất) | Chữ phụ, metadata (đảm bảo ≥ 4.5:1 trên nền trắng) |
| `Border` | `#E1E4E8` | Viền thẻ, phân cách |
| `Success` | `#107C10` | File đã sửa xong, "Đã chuẩn" |
| `Warning` | `#C77700` | Cần chọn codec, ngoại lệ, cảnh báo |
| `Danger` | `#C50F1F` | Lỗi không xử lý được |
| `Brand.TintHover` | `#DCEAF8` (đề xuất) | Hover trong vùng tint |
| `Focus` | `#185ABD` (2px ring, offset 2px) | Bàn phím |

- Nền tối: **không** trong MVP (có thể thêm sau; token hóa màu để sẵn sàng).
- Độ tương phản: chữ chính trên nền trắng ≥ 12:1; chữ phụ ≥ 4.5:1; chữ trắng trên `#185ABD` đạt ≥ 4.5:1; không dùng màu làm tín hiệu duy nhất (luôn kèm icon/nhãn).

### 2.3 Typography
- **Font:** Segoe UI Variable (fallback Segoe UI) trên Windows. Số dùng tabular numerals khi hiển thị đếm/tiến trình.
- **Thang chữ:** Display/Title 20–24 semibold; Heading 16 semibold; Body 14 regular; Secondary/meta 12; Badge 11–12 medium. Line-height 1.35–1.5. Không dùng quá 3 cỡ trong một vùng.

### 2.4 Iconography
- Line icon 16/20px, nét 1.5–1.75px, bo góc; dùng bộ icon đồng nhất (Fluent-style). Không trộn emoji vào UI.
- Icon trạng thái file: sẵn sàng (tài liệu), cần chọn (dấu hỏi/cảnh báo), đã sửa (tích xanh), đã chuẩn (tích xanh nhạt), lỗi (chấm than đỏ), bỏ qua (gạch ngang).

## 3. Bố cục cửa sổ chính

Cửa sổ mặc định **1040 × 700**, min **880 × 600**; nhớ kích thước/vị trí; hỗ trợ kéo giãn, DPI 100–200%, màn hình hẹp thu panel chi tiết thành drawer.

```
┌──────────────────────────────────────────────────────────────────────┐
│ [Logo] WordKey        Unicode NFC · Times New Roman        [⋯] [— □ ×]│  48px title bar (custom, kéo cửa sổ được)
├──────────────────────────────────────────────────────────────────────┤
│                                                                      │
│   Vùng thả (khi chưa có file)                                        │
│   ┌──────────────────────────────────────────────────────────────┐   │
│   │        [icon kéo thả]                                        │   │
│   │        Kéo thả tài liệu Word vào đây                         │   │
│   │        hoặc Chọn tệp                                         │   │
│   │        .docx, .doc · xử lý ngoại tuyến, không ghi đè bản gốc  │   │
│   └──────────────────────────────────────────────────────────────┘   │
│                                                                      │
│   Khi đã có file: thanh tóm tắt + danh sách bên trái, chi tiết bên phải
│   ┌──────────────────────────────────┬─┬──────────────────────────┐  │
│   │ 4 tệp · 3 cần sửa · 1 cần chọn   │ │ Chi tiết tệp đang chọn   │  │
│   │ ┌──────────────────────────────┐ │ │ Tên file                 │  │
│   │ │ [icon] BaoCao.docx      [x]  │ │ │ ─────────────────────    │  │
│   │ │ 12 đoạn · TCVN3 (.VnTime)    │ │ │ Bảng mã: TCVN3 · 0.98    │  │
│   │ │ [Sửa]                        │ │ │ Font sẽ đổi: .VnTime →   │  │
│   │ └──────────────────────────────┘ │ │   Times New Roman        │  │
│   │ …                                │ │ │ Giữ nguyên: 2 công thức, │  │
│   │                                  │ │ │   1 ký hiệu             │  │
│   │                                  │ │ │ [Xem chi tiết ▾]         │  │
│   └──────────────────────────────────┴─┴──────────────────────────┘  │
│                                                                      │
├──────────────────────────────────────────────────────────────────────┤
│  [ + Thêm tệp ]            [ trạng thái ngắn ]      [  Sửa 3 tệp  ]  │  64px bottom bar (CTA duy nhất)
└──────────────────────────────────────────────────────────────────────┘
```

- **Title bar:** logo + wordmark; giữa là preset hiện tại dạng text nhẹ `Unicode NFC · Times New Roman` (không phải nút to; có tooltip "Định dạng đích"); bên phải menu `⋯` (Giới thiệu, Phím tắt, Ghi đè ngoại lệ…), nút min/max/close theo chuẩn Windows (có thể dùng title bar hệ thống + AppBar; ưu tiên tích hợp đẹp với Windows 11).
- **Vùng thả (trạng thái rỗng):** rộng gần hết cửa sổ, viền nét đứt 1.5px `Border`, bo 12px, nền `Surface`; hover/kéo file vào → nền `Brand.Tint`, viền `Brand.Primary`. Click để mở hộp thoại chọn file (lọc `.docx`, `.doc`). Toàn bộ cửa sổ cũng là drop target (kéo vào bất kỳ đâu khi đang rỗng hoặc khi đã có danh sách).
- **Khi có file:** vùng thả thu lại thành nút `+ Thêm tệp` ở bottom bar (và drop target toàn cửa sổ vẫn hoạt động; kéo vào danh sách hiện đường chèn).
- **Danh sách file (trái, ~58%):** mỗi file là một hàng cao ~64px trong card trắng bo 10px, hover `#F9FAFB`/viền nhạt; hàng gồm: icon trạng thái, tên file (ellipsis giữa), dòng phụ 12px (số đoạn liên quan · codec · độ tin cậy hoặc "Đã chuẩn" / lý do lỗi), nút `×` xóa khỏi danh sách khi hover/focus. File đang chọn có nền `Brand.Tint`, viền trái 3px `Brand.Primary`.
- **Panel chi tiết (phải, ~42%, min 320px):** card trắng bo 12px, padding 20px. Chỉ hiện khi có file được chọn. Nội dung theo trạng thái file (xem §5). Không hiển thị mọi thứ cùng lúc: phần "Xem chi tiết" mới bung danh sách run/đoạn.
- **Bottom bar:** trái `+ Thêm tệp`; giữa trạng thái ngắn (ví dụ "Đang phân tích 2/4…", "Đã sửa 3 tệp"); phải CTA chính **"Sửa N tệp"** (N = số file sẵn sàng sửa; nếu có file "Cần chọn" thì CTA vẫn sửa các file chắc chắn và hiển thị phụ đề nhỏ hoặc gộp thành "Sửa N tệp" + link "1 tệp cần chọn" — xem §4.4). Nút disabled khi không có file nào sẵn sàng.

## 4. Luồng chính & trạng thái

### 4.1 Vòng đời một file

```
Đang đọc → Đang phân tích → ┬→ Sẵn sàng sửa (xanh/primary) → Đang sửa → Đã sửa (success)
                           ├→ Cần chọn codec (warning) ──(người dùng chọn)──→ Sẵn sàng sửa
                           ├→ Đã chuẩn (success nhạt, không cần sửa)
                           └→ Không hỗ trợ / Lỗi (danger) — không chặn file khác
```

### 4.2 Thả file & phân tích tự động
- Thả file hoặc thư mục (nhận `.docx` và `.doc`; thư mục thì quét `.docx`/`.doc` không đệ quy — bỏ qua thư mục con; báo nhẹ nếu bỏ qua định dạng khác).
- Bỏ qua file trùng đường dẫn đã có trong danh sách (không báo lỗi).
- Ngay khi thả: file xuất hiện với trạng thái "Đang phân tích…" (spinner nhỏ), hàng chữ skeleton nhẹ; phân tích chạy nền có `CancellationToken`, ưu tiên file đầu tiên và file đang chọn để panel chi tiết có nội dung nhanh.
- Kết quả phân tích điền vào hàng + panel; tổng hợp thanh tóm tắt (ví dụ `4 tệp · 3 cần sửa · 1 cần chọn`).
- Không hiện dialog khi phân tích xong; mọi thứ tại chỗ.

### 4.3 File "Sẵn sàng sửa"
- Hàng: icon tài liệu, tên file, dòng phụ `TCVN3 · 12 đoạn · 0.98` (hoặc `VNI + NFD · …` khi nhiều codec), badge nhỏ "Sẵn sàng".
- Panel chi tiết:
  - Tên file + đường dẫn rút gọn (tooltip đầy đủ) + nút "Mở tệp" (mở bằng app mặc định) và "Hiện trong thư mục".
  - **Kết quả sẽ áp dụng:** `Unicode NFC · Times New Roman`; với tệp `.doc`, thêm ghi chú `Tệp .doc sẽ được chuyển sang .docx bằng Microsoft Word trước khi sửa.`; danh sách vấn đề: `TCVN3 (12 đoạn, 48 run)` / `NFD (3 đoạn)`… kèm độ tin cậy thấp nhất.
  - **Font sẽ đổi:** `.VnTime → Times New Roman` (gộp theo font gốc, hiển thị tối đa 4 + "+n").
  - **Giữ nguyên (ngoại lệ):** `Cambria Math · 3 công thức`, `Wingdings · 2 ký hiệu` — nếu có. Nếu không có, ẩn mục này.
  - **Xem chi tiết ▾:** danh sách đoạn/run có vấn đề (trích đoạn ngắn trước → sau, font gốc, codec, độ tin cậy) + selector codec cho từng cụm (xem §4.5). Cuộn trong panel.
- Không có nút "Sửa" riêng trên từng file (tránh trùng CTA); hàng chỉ có `×`. (Tùy chọn: nhấp đúp hàng = mở panel chi tiết/focus.)

### 4.4 File "Cần chọn codec" (độ tin cậy thấp)
- Hàng: icon cảnh báo `#C77700`, badge "Cần chọn", dòng phụ `Không chắc bảng mã · 3 đoạn`; không tự động tính vào N của CTA cho đến khi được chọn (hoặc được đánh dấu "Bỏ qua").
- Panel chi tiết hiển thị ngay (không cần bung): đoạn nghi vấn đầu tiên với 2–3 lựa chọn codec (radio/segmented) kèm **xem trước** kết quả từng lựa chọn (ví dụ `VIQR → "Tiếng Việt"`, `VNI → "Tieáng Vieät"`? chỉ hiện phương án hợp lệ), mặc định gợi ý phương án điểm cao nhất nhưng chưa chọn. Có lựa chọn **"Giữ nguyên nội dung"** (chỉ đổi font).
- Khi người dùng chọn → file chuyển "Sẵn sàng sửa" (hoặc "Đã chuẩn" nếu giữ nguyên + font đã đúng).
- CTA: khi còn file "Cần chọn", CTA vẫn hiện "Sửa N tệp" cho các file chắc chắn; dưới CTA hoặc cạnh thanh tóm tắt có link `1 tệp cần chọn` (click để focus file đó). Không bao giờ tự đoán bừa.

### 4.5 Selector codec inline
- Dạng segmented control nhỏ hoặc menu thả xuống: `Tự động` (mặc định) · `TCVN3/ABC` · `VNI` · `VISCII` · `VIQR` · `NFD` · `Mojibake` · `Giữ nguyên`.
- Đặt trong dòng chi tiết của đoạn/run và trong panel chi tiết (khi bung "Xem chi tiết"). Thay đổi có hiệu lực ngay với phần xem trước và số liệu tóm tắt; không cần nút Lưu.
- Hiển thị độ tin cậy bằng chữ + màu (ví dụ `0.62 · thấp`) chứ không chỉ màu.

### 4.6 File "Đã chuẩn"
- Hàng: icon tích xanh nhạt, dòng phụ `Không có lỗi · Times New Roman`; không có trong N của CTA. Panel chi tiết ghi ngắn "Tệp đã đúng Unicode NFC và Times New Roman." + "Mở tệp".
- Nếu tất cả file đều đã chuẩn: CTA disabled/đổi thành nút phụ "Đóng" hoặc ẩn; hiển thị trạng thái "Tất cả tệp đã đúng chuẩn."

### 4.7 File lỗi / không hỗ trợ
- Hàng: icon lỗi `#C50F1F`; dòng phụ nêu lý do ngắn: `Không hỗ trợ .docm` / `Tệp có macro (.doc)` / `Cần Microsoft Word để chuyển .doc` / `Không chuyển được tệp .doc` / `Tệp được mã hóa` / `Có chữ ký số` / `Không đọc được tệp` / `Tệp đang được mở khóa`.
- Panel chi tiết: giải thích một câu + gợi ý hành động (ví dụ `.docm`: "Bản này chỉ hỗ trợ .docx và .doc. Không xử lý tệp .docm."; `.doc` khi máy thiếu Word: "Không tìm thấy Microsoft Word trên máy. Mở tệp .doc bằng Word và lưu thành .docx rồi thử lại."; `.doc` chuyển đổi lỗi: "Không chuyển được tệp .doc sang .docx. Hãy mở tệp bằng Word và lưu thành .docx."; file khóa: "Đóng tệp trong Word rồi thử lại."). Nút "Thử lại" nếu lỗi tạm thời (ví dụ lỗi chuyển đổi `.doc`).
- Không tính vào N; không chặn file khác. File lỗi có thể xóa khỏi danh sách bằng `×`.

### 4.8 Đang sửa & hoàn tất
- Bấm **"Sửa N tệp"**: khóa thao tác thêm/xóa trong lúc sửa (hoặc cho phép hủy); CTA chuyển thành nút "Hủy" (secondary) + tiến trình theo file trên từng hàng (thanh tiến trình mảnh hoặc spinner + "Đang sửa…"); bottom giữa hiển thị `Đang sửa 2/3…`.
- Khi xong: mỗi file chuyển "Đã sửa" (icon tích xanh `#107C10`), dòng phụ hiển thị tên file kết quả: `Đã lưu BaoCao_Unicode.docx`.
- CTA đổi thành **"Mở thư mục"** (primary) + nút phụ **"Mở tệp"** cho file đang chọn (hoặc trong panel chi tiết: "Mở tệp" / "Mở thư mục"). Không tự động mở file; không hiện dialog chúc mừng. Nếu chỉ 1 file được sửa: CTA thành "Mở tệp" (primary) + link "Mở thư mục".
- Panel chi tiết file đã sửa: tên file kết quả, đường dẫn, `Đã sửa 12 đoạn · 48 run · font .VnTime → Times New Roman`, `Giữ nguyên: …` (nếu có), nút "Mở tệp", "Hiện trong thư mục". Ghi chú nhỏ: "Bản gốc được giữ nguyên." Với tệp `.doc`, mục **LƯU Ý** hiện `Tệp .doc đã được chuyển sang .docx bằng Microsoft Word.`
- Sau khi hoàn tất, thả thêm file mới sẽ quay lại trạng thái phân tích bình thường (danh sách cộng dồn; các file đã sửa giữ trạng thái "Đã sửa" cho tới khi người dùng xóa/add lại).
- Hủy giữa chừng: file đang xử lý dở bị hủy (xóa tmp), các file đã xong giữ "Đã sửa"; file chưa xử lý quay lại "Sẵn sàng sửa". Không có file nào bị hỏng.

### 4.9 Lỗi khi sửa
- Hàng chuyển lỗi `#C50F1F` với lý do ngắn (`Tệp đang được mở khóa`, `Không ghi được vào thư mục`, `Không thể xác minh kết quả`); panel có "Thử lại". Các file khác vẫn tiếp tục.

## 5. Thành phần & chi tiết

### 5.1 Hàng file (FileRow)
- Cao 64px, padding 12–14px, radius 10px; selected: `Brand.Tint` + viền trái 3px primary; hover: viền `#D0D7DE`/nền `#FAFBFC`.
- Trạng thái tập trung ở icon trái + dòng phụ; badge ở góc phải (nếu cần) + nút `×` hiện khi hover/focus (luôn có trong cây focus bàn phím, chỉ ẩn mờ khi không hover).
- Tên file: 1 dòng, ellipsis giữa; tooltip tên đầy đủ + đường dẫn.

### 5.2 Panel chi tiết
- Rộng 42% (min 320, max 460), tự cuộn; tiêu đề file 16 semibold; các nhóm thông tin có nhãn 12px uppercase nhạt hoặc chữ thường đậm nhẹ, cách nhau 16–20px.
- Trích đoạn trước/sau dùng font UI (không render font legacy), 2 dòng cắt ellipsis; "trước" màu danger nhạt/gạch nhẹ? Không gạch chân chữ vì khó đọc — dùng nền `#FDF2F2` cho trước, nền `#EAF7EA` cho sau, hoặc chỉ cần mũi tên `→`.
- Nút trong panel là secondary (viền nhạt, nền trắng), không cạnh tranh với CTA dưới đáy.

### 5.3 Bottom bar
- Cao 64px, nền `Surface`, viền trên `Border`; CTA chính cao 40px, radius 8px, nền `Brand.Primary`, chữ trắng 14 semibold, padding 20px; hover `Brand.Hover`; disabled nền `#C9D3E0` chữ trắng 70%; focus ring 2px.
- Trạng thái giữa dùng chữ 12–13px `Text.Secondary`; có thể kèm spinner 14px.
- `+ Thêm tệp` là nút ghost/secondary viền nhạt, icon `+`.

### 5.4 Menu `⋯`
- `Phím tắt`, `Ghi đè ngoại lệ (nâng cao)…` (mở panel nhỏ/toggle có cảnh báo ngắn: "Công thức và ký hiệu sẽ đổi sang Times New Roman."), `Giới thiệu WordKey`, `Thoát`. Không nhồi cài đặt vào MVP.
- `Ghi đè ngoại lệ` cũng có thể đặt trong panel chi tiết cạnh mục "Giữ nguyên (ngoại lệ)" dưới dạng link nhỏ "Đổi font cả phần này" → xác nhận nhẹ trong panel (không dialog modal).

### 5.5 Toast / thông báo
- Tránh toast cho luồng chính. Chỉ dùng thông báo nhẹ (inline) cho lỗi không gắn với file cụ thể (ví dụ không đọc được thư mục). Không có notification hệ thống khi xong.

## 6. Copy & microcopy

Giọng: ngắn, lịch sự, chuyên nghiệp, xưng "bạn" hoặc không xưng (ưu tiên câu trực tiếp không đại từ). Không dùng từ kỹ thuật khi có từ thường; nhưng tên bảng mã/font thì giữ nguyên.

| Ngữ cảnh | Dùng |
|---|---|
| Vùng thả | **Kéo thả tài liệu Word vào đây** · hoặc *Chọn tệp* · `.docx, .doc · xử lý ngoại tuyến, không ghi đè bản gốc` |
| CTA | **Sửa 3 tệp** · **Mở tệp** · **Mở thư mục** · **Hủy** |
| Tóm tắt | `4 tệp · 3 cần sửa · 1 cần chọn` |
| Đang phân tích | `Đang phân tích…` |
| Sẵn sàng | `TCVN3 · 12 đoạn · 0.98` |
| Cần chọn | `Chưa chắc bảng mã · chọn bảng mã cho 3 đoạn` |
| Đã chuẩn | `Tệp đã đúng Unicode NFC và Times New Roman.` |
| Giữ nguyên | `Giữ nguyên: 2 công thức (Cambria Math), 1 ký hiệu (Wingdings)` |
| Đã sửa | `Đã lưu BaoCao_Unicode.docx` · `Bản gốc được giữ nguyên.` |
| Ghi chú `.doc` (trước khi sửa) | `Tệp .doc sẽ được chuyển sang .docx bằng Microsoft Word trước khi sửa.` |
| Lưu ý `.doc` (sau khi sửa) | `Tệp .doc đã được chuyển sang .docx bằng Microsoft Word.` |
| Thiếu Word cho `.doc` | `Cần Microsoft Word để chuyển .doc` · `Không tìm thấy Microsoft Word trên máy. Mở tệp .doc bằng Word và lưu thành .docx rồi thử lại.` |
| Chuyển `.doc` lỗi | `Không chuyển được tệp .doc` · `Không chuyển được tệp .doc sang .docx. Hãy mở tệp bằng Word và lưu thành .docx.` |
| Lỗi `.doc` có macro | `Tệp có macro (.doc)` · `Tệp có macro (.doc). Lưu tệp không có macro thành .docx trong Word rồi thử lại.` |
| Lỗi định dạng khác | `Không hỗ trợ .docm` · `Bản này chỉ hỗ trợ .docx và .doc. Không xử lý tệp .docm.` |
| Bỏ qua tệp khác | `Chỉ hỗ trợ .docx và .doc.` |
| Lỗi mã hóa | `Tệp được mã hóa nên không xử lý được.` |
| Lỗi chữ ký | `Tệp có chữ ký số nên không xử lý được.` |
| Lỗi khóa | `Tệp đang được mở. Đóng tệp trong Word rồi thử lại.` |
| Lỗi chung | `Không đọc được tệp này.` |

- Không dùng: "Vui lòng chờ trong giây lát", "Chúc mừng!", "Bạn có chắc chắn muốn…?" cho hành động không phá hủy, "Đã xảy ra lỗi không xác định" (thay bằng lý do cụ thể nếu có).
- Nhãn phải khớp kết quả (nút "Sửa 3 tệp" không đổi thành "Bắt đầu").

## 7. Tương tác & bàn phím

- `Ctrl+O`: thêm tệp; `Delete`: xóa file đang chọn khỏi danh sách; `↑/↓`: di chuyển chọn trong danh sách; `Enter`: hành động chính (khi focus không ở nút khác) — khi sẵn sàng: bắt đầu sửa; khi xong: mở tệp đang chọn; `Esc`: hủy đang sửa (nếu đang sửa) hoặc bỏ chọn panel; `Ctrl+Shift+O`: mở thư mục kết quả sau khi sửa; `F1`: phím tắt/trợ giúp ngắn.
- Kéo thả: toàn cửa sổ nhận file; hiển thị overlay viền primary + nền tint khi kéo vào; thả nhiều file/thư mục cùng lúc được.
- Focus luôn nhìn thấy (2px ring); thứ tự tab hợp lý: title bar → danh sách → panel → bottom bar; nút `×` có nhãn accessibility "Xóa BaoCao.docx khỏi danh sách".
- Chuột phải hàng file: `Mở tệp`, `Hiện trong thư mục`, `Xóa khỏi danh sách` (menu ngắn).
- Double-click hàng file: mở tệp gốc (trước khi sửa) hoặc tệp kết quả (sau khi sửa)? **Đề xuất:** trước khi sửa → mở panel chi tiết + focus; sau khi sửa → mở tệp kết quả. Ghi rõ tooltip.

## 8. Chuyển động

- Thời lượng 120–180ms, easing ease-out; chỉ animate opacity/transform/height nhẹ (không animate layout nặng).
- Thả file: hàng mới fade+slide 8px; trạng thái đổi icon cross-fade 150ms; panel chi tiết đổi nội dung fade 100ms.
- Spinner 16px cho phân tích/sửa; tiến trình tổng có thể là thanh mảnh 2px ở đáy title bar (indeterminate khi chưa rõ số lượng).
- Tôn trọng "Reduce motion" của Windows: tắt slide, giữ fade tối thiểu hoặc không animate.

## 9. Khả dụng & accessibility

- Tương phản đạt WCAG AA; trạng thái không chỉ dựa vào màu (icon + chữ).
- Screen reader: tên + trạng thái hàng file đọc được; panel có heading; CTA đọc số lượng; thông báo hoàn tất qua live region (không modal).
- Vùng bấm ≥ 32×32px (nút `×` 32px hit area dù icon 16px); hỗ trợ DPI 200%; text scale hệ thống.
- Ngôn ngữ tài liệu UI `vi-VN`; định dạng số/ngày theo `vi-VN`.

## 10. Trạng thái biên & lỗi hệ thống

- **File đang mở trong Word:** phát hiện khi ghi (hoặc kiểm tra lock file `~$ten.docx` trước); báo lỗi rõ, gợi ý đóng Word, cho "Thử lại" — không tự đóng Word.
- **Thư mục chỉ đọc/không có quyền ghi:** lỗi file đó với thông báo "Không ghi được vào thư mục"; không đề nghị đổi chỗ lưu phức tạp.
- **Tên file kết quả đã tồn tại:** tự động `BaoCao_Unicode (2).docx`; hiển thị đúng tên đã lưu; không hỏi.
- **File rất lớn/nhiều file:** hàng hiển thị spinner + "Đang phân tích…"; không treo UI; cho phép hủy.
- **Thả file không phải Word** (PDF, ảnh, .txt): không thêm vào danh sách; hiện dòng nhắc nhẹ cạnh vùng thả/nút thêm tệp: "Chỉ hỗ trợ .docx và .doc." (3 giây, không toast hệ thống). `.docm/.dot/.dotm/.dotx`: thêm hàng lỗi để người dùng thấy lý do (`Không hỗ trợ .docm`, …). `.doc`: được phân tích bình thường; nếu máy không có Microsoft Word hoặc chuyển đổi lỗi → hàng lỗi kèm lý do và hướng dẫn.
- **App khởi động lại:** MVP không lưu danh sách file giữa các phiên; nhớ kích thước/vị trí cửa sổ.

## 11. Ngoài phạm vi MVP (ghi nhận cho M4)

- Chọn preset/font đích trong UI (Arial, giữ font hiện tại…).
- Màn hình cài đặt đầy đủ, lịch sử đã sửa, xử lý thư mục đệ quy, CLI. (`.doc` đã hỗ trợ từ v1.1.0.)
- Chế độ tối, ngôn ngữ tiếng Anh.
- So sánh trước/sau toàn văn dạng diff trực quan.

## 12. Checklist nghiệm thu UI (M2)

Trạng thái 2026-12-27 (M2 + M4 `.doc`): đã kiểm chứng bằng 52 test ViewModel + `--smoke-test` + snapshot headless (8 trạng thái, cửa sổ 880×600; snapshot chưa chụp lại trạng thái `.doc`). Các mục ghi chú "chưa" là phần còn thiếu minh bạch, không tuyên bố quá mức.

- [x] Từ mở app đến mở file kết quả ≤ 3 thao tác (thả/chọn → Sửa → Mở tệp) — test `Picker_Adds_Files_And_Enter_On_Ready_Starts_Fix`, `Fix_Single_Tcvn3_File_Produces_Output_And_Open_File_Cta`.
- [x] Không có dialog thừa; không có nút trùng chức năng CTA; copy đúng bảng §6 — lỗi hiển thị tại hàng/panel, overlay chỉ cho phím tắt/giới thiệu/ghi đè ngoại lệ.
- [x] Mọi trạng thái file trong §4 có hiển thị đúng icon, màu, dòng phụ, panel chi tiết (snapshot headless: rỗng, Ready + ngoại lệ, Cần chọn, Đã sửa, phím tắt, ghi đè, giới thiệu, chi tiết mở rộng).
- [x] File "Cần chọn" không bao giờ bị tự động sửa; chọn codec xong cập nhật ngay — `SelectionTests` (chọn codec → Ready, `Giữ nguyên nội dung` → Clean, không gọi Fix).
- [x] Ngoại lệ hiển thị rõ; ghi đè ngoại lệ mặc định tắt — `Fix_Fixture10_...`, `Override_Toggle_Reanalyzes_...`.
- [x] Không chặn UI; hủy giữa chừng an toàn; lỗi một file không ảnh hưởng file khác — test hủy 1 file / lô nhiều file, lỗi `IoError` giữa lô.
- [x] Bàn phím dùng được toàn bộ luồng — Ctrl+O, Ctrl+Shift+O, F1, Esc (overlay → hủy sửa → thu gọn → bỏ chọn), Delete, ↑/↓, Enter; focus ring qua style `:focus-visible`.
- [x] Screen reader đọc đúng trạng thái — `AutomationProperties.Name` cho hàng/CTA/nút ×; **chưa** kiểm thử bằng trình đọc màn hình thật (Narrator).
- [x] Cửa sổ 880×600 vẫn dùng được (panel cuộn, không vỡ layout — snapshot 880×600).
- [ ] DPI 150/200% trên màn hình vật lý — chưa kiểm chứng; panel dạng drawer cho màn hình hẹp chưa làm (MinWidth 880, panel cố định 420px, danh sách co giãn).
- [x] Logo/icon sắc nét ở 16/32/256px; đúng bảng màu token — `assets/branding/wordkey.ico` (16…256), `logo.svg`, `wordkey-256.png`; màu theo token §2.2.
