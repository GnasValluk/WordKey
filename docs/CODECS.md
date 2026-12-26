# Bảng mã & quy tắc nhận diện

Cập nhật: 2026-12-26 · Nguồn dữ liệu: `tools/fixtures/vn_legacy_tables.json` (134 ký tự tiếng Việt dựng sẵn) · Codec tham chiếu: `tools/fixtures/vietnamese_codecs.py`

## 1. Cách lưu trữ legacy trong `.docx`

Word không lưu "bảng mã" cho từng run. Một tài liệu TCVN3/VNI/VISCII thực chất là:

- Ký tự Unicode là **byte legacy được diễn giải qua Latin-1** (`0x00–0xFF` → `U+0000–U+00FF`).
- Font run là font legacy (`.VnTime`, `VNI-Times`, `VISCII 1.1`…), font này ánh xạ các mã byte đó thành glyph tiếng Việt đúng.

Ví dụ: chữ "Tiếng Việt" ở TCVN3 có byte `T i 0xD5 n g   V i 0xD6 t`, lưu trong XML là `TiÕng ViÖt` (vì `0xD5` = `Õ`, `0xD6` = `Ö`). Vì vậy:

- **Không có metadata bảng mã** để đọc trực tiếp; phải suy luận từ font + nội dung.
- Khi giải mã: gom chuỗi surface (các ký tự Latin-1) → ánh xạ sang NFC → thay text; sau đó đổi font về Times New Roman.
- Ký tự ASCII (`0x20–0x7E`) giữ nguyên nghĩa trong mọi bảng mã.

## 2. Bảng tổng quan các bảng mã

| Codec | Font gợi ý (ví dụ) | Surface "Tiếng Việt" | Độ dài mã | Ghi chú |
|---|---|---|---|---|
| **TCVN3 / ABC** | `.VnTime`, `.VnArial`, `.VnTimes`, `.VnCourier`, `.VnHelvet`, `.VnTahoma`… | `TiÕng ViÖt` | 74 ký tự 1 byte, **60 ký tự 2 byte** (toàn bộ chữ hoa có dấu) | Chữ hoa có dấu = chữ gốc + glyph dấu (ví dụ `À` = `A` + `0xB5`) |
| **TCVN3 heading (`.VnTimeH`)** | `.VnTimeH`, `.VnArialH`, `.VnTimesH`… | `CéNG HßA X· HéI CHñ NGHÜA VIÖT NAM` (gõ thường, font hiển thị hoa) | như TCVN3 | Sau khi giải mã TCVN3 → `.upper()` (NFC). Chỉ áp dụng cho font có hậu tố `H` |
| **VNI** | `VNI-Times`, `VNI-Arial`, `VNI-Helve`, `VNI-Courier`… | `Tieáng Vieät` | 18 ký tự 1 byte, **116 ký tự 2 byte** | Dấu là byte cao đứng sau nguyên âm (ví dụ `ế` = `e` + `0xE1`, `ệ` = `e` + `0xE4`, `đ` = `0xD1`) — không phải chữ số ASCII |
| **VISCII** | `VISCII 1.1`, `VISCII Times`, `VISCII Arial`… | `Tiªng Vi®t` | **Tất cả 134 ký tự đều 1 byte** | 38 ký tự rơi vào byte `< 0xA0` (C0/C1 controls — xem mục 4) |
| **VIQR** | không có (ASCII thuần) | `Tie^'ng Vie^.t` | 74 chuỗi 2 ký tự, 60 chuỗi 3 ký tự (`a^'`, `e^.`, `o+`, `dd`…) | Không phụ thuộc font; dễ nhầm với dấu câu/email/mã |
| **Unicode NFD** | bất kỳ (Calibri, Arial, TNR…) | `Tiếng Việt` (ký tự tổ hợp U+0300–U+0363) | — | Chuẩn hóa NFC; chấp nhận cả thứ tự dấu tổ hợp sai |
| **Mojibake UTF-8 ↔ CP1252** | bất kỳ | `Tiáº¿ng Viá»‡t` | — | UTF-8 bytes bị đọc nhầm là Windows-1252; đảo ngược bằng `encode(cp1252).decode(utf8)` rồi NFC |

Ví dụ câu đầy đủ (đã kiểm chứng bằng codec tham chiếu):

| Codec | "Cộng hòa xã hội chủ nghĩa Việt Nam" |
|---|---|
| TCVN3 | `Céng hßa x· héi chñ nghÜa ViÖt Nam` |
| VNI | `Coäng hoøa xaõ hoäi chuû nghóa Vieät Nam` |
| VISCII | `Cµng hòa xã hµi chü nghîa Vi®t Nam` |
| VIQR | `Co^.ng ho`a xa~ ho^.i chu? nghi~a Vie^.t Nam` |
| Mojibake | `Cá»™ng hÃ²a xÃ£ há»™i chá»§ nghÄ©a Viá»‡t Nam` |

## 3. Thuật toán giải mã

1. **Xác định chuỗi surface của run** (các `w:t`, nối theo thứ tự).
2. **Chọn codec** (xem mục 5). Nếu người dùng chọn thủ công → dùng codec đó.
3. **Giải mã legacy / VIQR:** duyệt surface từ trái sang phải, **khớp chuỗi dài nhất** (greedy longest-match) theo bảng ánh xạ đã sắp xếp giảm dần độ dài; không khớp thì giữ nguyên ký tự. Ví dụ TCVN3 `A` + `0xB5` → `À`; VNI `e` + `0xE1` → `ế`. Cuối cùng chuẩn hóa **NFC**.
4. **VnTimeH:** giải mã như TCVN3 rồi `.upper()` và NFC. (Chỉ dùng cho font kết thúc bằng `H`; nếu run đã có chữ hoa ASCII thì `.upper()` không đổi gì.)
5. **Mojibake:** với mỗi đoạn nghi vấn, thử `Latin-1/CP1252 → bytes → UTF-8` (và CP1258 nếu hỗ trợ); chỉ chấp nhận nếu kết quả là chuỗi tiếng Việt hợp lệ và điểm tiếng Việt tăng rõ rệt.
6. **NFD / thứ tự dấu:** `UnicodeNormalizationForm.FormC`; nếu chuỗi chứa dấu tổ hợp không ghép được do thứ tự lạ, chuẩn hóa theo CCC (canonical combining class) trước khi NFC (NFC đã tự sắp xếp lại các dấu theo CCC; fixture 05 dùng `scramble_combining_order`).
7. **NFC bắt buộc** cho mọi text đầu ra, kể cả text vốn đã là Unicode.

> **Lưu ý khi port sang C#:** bảng giải mã phải sắp xếp chuỗi theo độ dài giảm dần **ổn định** (giữ thứ tự khai báo khi bằng nhau) để tái lập đúng hành vi của codec tham chiếu. Không dùng bảng `Dictionary` không đảm bảo thứ tự.

### Bảng mã có mơ hồ không?

Có. Cùng một surface có thể giải mã được bằng nhiều bảng mã (ví dụ byte `0xD5` là `Õ` với Latin-1, là `ế` với TCVN3, có thể là dấu trong VNI). Vì vậy **không bao giờ giải mã chỉ dựa vào surface**: luôn cần font gợi ý hoặc điểm tiếng Việt vượt trội + ngưỡng tin cậy. Thứ tự ưu tiên khi có font gợi ý rõ ràng: font hint thắng; khi không có font hint: thử tất cả và so điểm.

## 4. Trường hợp đặc biệt & cạm bẫy

### 4.1 TCVN3 / ABC
- Chữ hoa có dấu chiếm **2 byte** (base + glyph dấu). Ví dụ `À` = `A` + `0xB5`; `Ằ` = `0xA1` + `0xBB`. Chữ thường có dấu thường 1 byte (`ế` = `0xD5`). Cần greedy match để không tách rời cặp `A` + glyph dấu.
- Font họ ABC thường có tiền tố dấu chấm: `.VnTime`, `.VnArial`, `.VnTimes`, `.VnCourier`, `.VnHelvet`, `.VnTahoma`. Một số biến thể không có dấu chấm hoặc viết hoa khác — so khớp không phân biệt hoa thường, chuẩn hóa khoảng trắng.
- `.VnTimeH` (và các font `H` khác): người dùng gõ chữ thường, font hiển thị chữ hoa. Surface có chữ hoa ASCII + byte dấu thường (ví dụ `CéNG HßA`). Giải mã TCVN3 → `Cộng hòa` → `.upper()` → `CỘNG HÒA`. **Không** áp dụng `.upper()` cho font không có hậu tố `H`.

### 4.2 VNI
- 116/134 ký tự có dấu dùng **2 byte**: nguyên âm + byte dấu cao (`0xC0–0xF5`), ví dụ `ế` = `e` + `0xE1`, `ệ` = `e` + `0xE4`, `ă` = `a` + `0xEA`, `â` = `a` + `0xE2`. Không phải quy tắc "VNI gõ số" (`a1`, `e6`…) như một số bộ gõ hiện đại.
- `đ` = `0xF1`, `Đ` = `0xD1`, `ư` = `0xF6`, `ơ` = `0xF4` (1 byte). Luôn tra bảng, không tự suy diễn.
- Tên font VNI thường bắt đầu `VNI-` (`VNI-Times`, `VNI-Arial`, `VNI-Helve`, `VNI-Courier`…).

### 4.3 VISCII
- Mỗi ký tự tiếng Việt là **1 byte**. 96 ký tự dùng byte `≥ 0xA0` (vùng Latin-1 mở rộng); **38 ký tự dùng byte `< 0xA0`**:
  - C0 controls: `Ẫ`=0x06, `Ẳ`=0x02, `Ẵ`=0x05, `Ỵ`=0x1E, `Ỷ`=0x14, `Ỹ`=0x19.
  - C1 controls (0x80–0x9F): `Ạ`=0x80, `Ắ`=0x81, `Ằ`=0x82, `Ặ`=0x83, `Ấ`=0x84, `Ầ`=0x85, `Ẩ`=0x86, `Ậ`=0x87, `Ẽ`=0x88, `Ẹ`=0x89, `Ế`=0x8A, `Ề`=0x8B, `Ể`=0x8C, `Ễ`=0x8D, `Ệ`=0x8E, `Ố`=0x8F, `Ồ`=0x90, `Ổ`=0x91, `Ỗ`=0x92, `Ộ`=0x93, `Ợ`=0x94, `Ớ`=0x95, `Ờ`=0x96, `Ở`=0x97, `Ị`=0x98, `Ỏ`=0x99, `Ọ`=0x9A, `Ỉ`=0x9B, `Ủ`=0x9C, `Ũ`=0x9D, `Ụ`=0x9E, `Ỳ`=0x9F.
- **Ràng buộc XML 1.0:** ký tự C0 (trừ tab/LF/CR) **không hợp lệ trực tiếp trong XML**. Trong `.docx`, OOXML mã hóa ký tự điều khiển dạng escape `_xHHHH_` (ví dụ `_x0006_`). Vì vậy:
  - Bảng mã VISCII trong engine phải đủ 134 ký tự (kể cả C0).
  - Fixture 04 chỉ dùng câu có byte `≥ 0xA0` để XML hợp lệ. Khi gặp tài liệu thật dùng các từ như "Ẫ", "Ỷ", "Ỵ"… cần xử lý escape `_xHHHH_` của OOXML (ghi nhận là **khoảng trống fixture**, M0.6/M1). C1 (0x80–0x9F) hợp lệ trong XML 1.0 nhưng hiếm và dễ nhầm; chỉ nhận là VISCII khi có font gợi ý.
- Font gợi ý: bắt đầu bằng `VISCII` (`VISCII 1.1`, `VISCII Times`, `VISCII Arial`…).

### 4.4 VIQR
- Thuần ASCII: `^` (mũ), `(` (trăng), `+` (móc), `` ` `` (huyền), `'` (sắc), `~` (ngã), `.` (nặng), `?` (hỏi), `dd`/`DD` (đ/Đ). Ví dụ: `Tie^'ng Vie^.t`, `Co^.ng ho`a xa~ ho^.i chu? nghi~a Vie^.t Nam`, `Cha`o mu+`ng ba.n dde^'n vo+'i ta`i lie^.u WordKey.`, `So^' ddie^.n thoa.i: 024 3826 1234`.
- Thứ tự dấu: `a^'` (mũ rồi sắc), `a(` (trăng), `A^?`… tối đa 3 ký tự.
- Không có font legacy để gợi ý → phải nhận diện theo mẫu + điểm tiếng Việt. Cạm bẫy: dấu câu tiếng Anh (`'`, `?`, `.`, `~`, `^`, `(`, `+`) và mã như `A1`, `B2`, `a4`, `a5` (không phải dấu VNI/VIQR) — **không được giải mã** (fixture 12). Email (`lienhe@example.vn`), số điện thoại, URL phải giữ nguyên.
- Ngưỡng tin cậy cho VIQR nên chặt hơn các codec có font hint; trường hợp mơ hồ → để người dùng chọn.

### 4.5 Unicode NFD & thứ tự dấu
- Văn bản NFD tách `ế` thành `e` + U+0302 + U+0301; một số trường hợp bị đảo thứ tự dấu (ví dụ `ệ` = `e` + U+0302 + U+0323 thay vì `e` + U+0323 + U+0302). `NFC` sẽ sắp xếp lại theo CCC (dấu dưới CCC 220 đứng trước dấu trên CCC 230) rồi ghép thành ký tự dựng sẵn.
- Luôn chuẩn hóa NFC cho **mọi** run text, kể cả khi không phải legacy, để bảo đảm idempotent và nhất quán.
- Lưu ý: không phải mọi chuỗi có dấu tổ hợp đều "lỗi" (một số ngôn ngữ khác dùng dấu tổ hợp hợp lệ) — nhưng đích của WordKey là Unicode NFC nên vẫn chuẩn hóa; không giải mã thành tiếng Việt khác.

### 4.6 Mojibake UTF-8 ↔ CP1252 / CP1258
- UTF-8 của tiếng Việt (2–3 byte/ký tự) bị đọc nhầm thành Windows-1252 → chuỗi như `Tiáº¿ng Viá»‡t`, `Cá»™ng hÃ²a`, `HÃ  Ná»™i`, `â€”` (dấu gạch ngang), `â€“`. Đặc trưng: các cụm `Ã`, `Â`, `áº`, `á»`, `á»‡`, `á»™`, `Æ°`, `Æ¡`, `â€`.
- Đảo ngược: `mojibake.encode(cp1252).decode(utf8)` → NFC. CP1252 không định nghĩa 5 byte `0x81, 0x8D, 0x8F, 0x90, 0x9D`; nếu chuỗi UTF-8 gốc chứa các byte này, Python `cp1252` báo lỗi giải mã. Trong thực tế một số ứng dụng giải mã chúng như C1 control (kiểu Latin-1) — vì vậy engine nên thử cả hai cách ánh xạ byte khi khôi phục mojibake. Fixture chỉ chọn câu có thể mã hóa tròn qua CP1252.
- **CP1258** (Windows Vietnamese 8-bit): bảng byte `0x80–0xFF` khác CP1252 ở `C3/CC/D0/D2/D5/DD/DE/E3/EC/F0/F2/F5/FD/FE` (ký tự Việt + dấu tổ hợp) và không định nghĩa `8A/8E/9A/9E` (cùng `81/8D/8F/90/9D`). M1 đã hiện thực giải mã mojibake UTF-8 ↔ CP1258 (`IssueKind.MojibakeCp1258`, xem D-019): sau CP1252, cùng ngưỡng, khử trùng lặp theo text kết quả; `TryUndoMojibakeCp1258` chỉ dùng bảng CP1258. Chưa có fixture `.docx` riêng (mới có unit test C#).
- Mojibake không có font hint → nhận diện bằng mẫu + thử giải mã + điểm tiếng Việt. Cảnh giác chuỗi tiếng Pháp/Tây Ban Nha/Bồ Đào Nha có `Ã`, `áº`… — chỉ nhận khi kết quả là tiếng Việt hợp lệ.

### 4.7 ASCII / tiếng Anh trong font legacy
- Run chỉ gồm ASCII in được, không có mẫu mojibake/VIQR → **không giải mã**, chỉ đổi font.
- Ví dụ fixture 12: `Invoice 2026-12-26`, `Total: 1,250,000 VND`, `Notes: A1, B2, C3, a4, a5 are plan codes, not Vietnamese marks.` trong `.VnTime` / `VNI-Times` → giữ nguyên text, font thành Times New Roman.
- Run hỗn hợp ASCII + legacy trong cùng một font legacy: chỉ decode phần chuỗi legacy; ASCII giữ nguyên (ví dụ `Đơn vị: Tr-êng... — Email: lienhe@example.vn` trong fixture 01).

## 5. Nhận diện & độ tin cậy

### 5.1 Font hiệu dụng
Font của run không chỉ nằm ở `w:rFonts` trực tiếp; phải phân giải theo chuỗi kế thừa:
`rFonts` của run → character style (`w:rStyle`, theo `basedOn`) → paragraph style (`w:pStyle`, theo `basedOn`, kể cả table style) → `docDefaults` → theme (`majorFont`/`minorFont`).
Khi gặp thuộc tính `asciiTheme`/`hAnsiTheme`/… → tra theme. Chỉ cần font chính (`ascii`/`hAnsi`); `cs`/`eastAsia` ít liên quan tiếng Việt nhưng vẫn chuẩn hóa khi sửa.

### 5.2 Tín hiệu theo codec

| Tín hiệu | tcvn3 | vni | viscii | viqr | mojibake | nfd |
|---|---|---|---|---|---|---|
| Font legacy khớp | `.Vn*` (không `H`) | `VNI-*` | `VISCII*` | — | — | — |
| Font heading `*H` | `.Vn*H` → tcvn3 + uppercase | — | — | — | — | — |
| Điểm tiếng Việt sau giải mã | ✔ | ✔ | ✔ | ✔ (bắt buộc) | ✔ (bắt buộc) | — |
| Mẫu ký tự đặc trưng | byte Latin-1 mở rộng | cặp nguyên âm + byte cao | byte C1 / Latin-1 lạ | `^ ( + ` ' . ~ ?` + `dd` | `Ã`, `áº`, `á»`, `â€`, `Æ°`… | dấu tổ hợp U+0300–U+0363 |
| Ràng buộc thêm | — | — | cần font hint nếu có byte C0/C1 | không decode nếu điểm thấp | thử được encode ngược CP1252 | luôn áp dụng cho mọi text |

### 5.3 Thang điểm & ngưỡng (đề xuất, tinh chỉnh ở M1)

- Mỗi codec ứng viên: decode thử toàn bộ run → tính điểm tiếng Việt (0–1) dựa trên: tỷ lệ âm tiết hợp lệ theo cấu trúc âm đầu–vần–thanh, tần suất ký tự/dấu tiếng Việt, phạt ký tự không thuộc bảng/không hợp lệ, phạt tỷ lệ dấu bất thường.
- Nếu có font hint khớp codec: cộng điểm ưu tiên lớn; nếu decode theo font hint cho điểm tiếng Việt rất thấp (ví dụ run là tiếng Anh thuần) → không decode.
- **Ngưỡng tự động** (đề xuất): `≥ 0.85` và cách codec kế tiếp `≥ 0.15` → tự sửa. Dưới ngưỡng → `Ambiguous`: UI hiện selector codec (kèm xem trước) tại run/đoạn đó.
- **Không bao giờ** decode run ASCII thuần không có mẫu mojibake/VIQR.
- Người dùng luôn có thể **ghi đè codec** cho từng run/đoạn trước khi sửa; engine ghi lại lựa chọn vào `ManualCodec`.

### 5.4 Ca kiểm thử then chốt

| Fixture | Điều cần đúng |
|---|---|
| 01 | TCVN3 có font hint + VnTimeH `.upper()`; ASCII/email trong font legacy giữ nguyên |
| 02 | VNI 2 byte; run Unicode TNR và ASCII `Q4/2026` trộn trong cùng đoạn không bị đổi sai |
| 03 | VIQR không có font hint vẫn nhận diện; câu Unicode đúng giữ nguyên; số điện thoại không hỏng |
| 04 | VISCII nhận theo font hint; ASCII tiếng Việt đúng sẵn giữ nguyên |
| 05 | NFD + thứ tự dấu sai → NFC ở mọi font |
| 06 | Mojibake không có font hint → giải mã đúng, không còn `Tiáº¿ng`, `â€”` |
| 07 | Trộn 6 codec trong 1 tài liệu, có đoạn 5 codec trong cùng paragraph → phân tích theo từng run |
| 12 | Tiếng Anh/ASCII trong font legacy: không decode, chỉ đổi font |
| 13 | Đã sạch: không đổi gì (idempotent) |

## 6. Dữ liệu bảng mã & port sang C#

`tools/fixtures/vn_legacy_tables.json`:

```json
{
  "description": "Vietnamese legacy encoding map: 134 precomposed Vietnamese letters ...",
  "provenance": "Derived from EcoDynIZW/vietnameseConverter (R, GPL-2.0+), itself adapted from vietunicode.sourceforge.net/charset/ ...",
  "surface": "Legacy byte values are surfaced as Unicode code points U+0000..U+00FF ...",
  "entries": [
    {"u": "00C0", "char": "À", "tcvn3": [65, 181], "vni": [65, 216], "viscii": [192], "viqr": "A`"}
  ]
}
```

- 134 phần tử; `u` là codepoint Unicode dựng sẵn (NFC); trường `char` là ký tự tương ứng; `tcvn3`/`vni`/`viscii` là mảng byte (surface = nối `chr(b)`); `viqr` là chuỗi ASCII.
- Thống kê độ dài: TCVN3 60×2 byte + 74×1 byte; VNI 116×2 byte + 18×1 byte; VISCII 134×1 byte (38 byte < 0xA0); VIQR 60 chuỗi 3 ký tự + 74 chuỗi 2 ký tự.
- **Port sang C#:** nhúng JSON làm `EmbeddedResource` (hoặc sinh file C# từ JSON bằng script, giữ nguyên nguồn JSON là single source of truth). Dựng bảng encode/decode một lần khi khởi tạo; sắp xếp chuỗi decode theo độ dài giảm dần ổn định. Viết test C# tái lập toàn bộ `self_test()` của bản Python và thêm test cho 134 ký tự (encode→decode round-trip từng ký tự).
- **Giấy phép:** xem `DECISIONS.md` D-012 — cần rà soát trước phát hành thương mại.

## 7. Việc còn thiếu (theo dõi ở PROGRESS)

- Fixture cho VISCII có ký tự C0/C1 (escape `_xHHHH_`).
- Fixture CP1258 (mojibake UTF-8 ↔ CP1258) và ca mojibake có ký tự `â€”`, `Æ°`, `Æ¡` (một phần đã có trong 06/07).
- Fixture cho VnTimeH khi trộn chữ hoa ASCII và chữ thường, hoặc heading `.VnArialH`.
- Fixture cho văn bản không dấu/tiếng Anh trong VNI-Times và tiếng Anh có dấu câu dễ nhầm VIQR.
- Bộ test âm tiết tiếng Việt hợp lệ cho scoring (cần thiết kế ở M1, có thể dùng danh sách vần hợp lệ).
