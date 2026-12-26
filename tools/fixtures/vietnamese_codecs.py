"""Reference Vietnamese codec helpers for fixture generation and validation.

These tables are NOT the production engine. They exist so the fixture corpus can
be generated deterministically and so reviewers/tests can verify expected text.

Supported:
  * tcvn3  - TCVN3 / ABC surface (fonts: .VnTime, .VnArial, ...)
  * vntimeh - TCVN3 typed under an "H" heading font, where the font renders
              lowercase ASCII and lowercase accented glyphs as uppercase
  * vni    - VNI-Windows surface (font: VNI-Times, ...)
  * viscii - VISCII surface
  * viqr   - VIQR plain ASCII
  * mojibake_utf8_cp1252 - UTF-8 bytes mis-read as Windows-1252
  * mojibake_utf8_cp1258 - UTF-8 bytes mis-read as Windows-1258 (Vietnamese 8-bit)

Legacy byte encodings are surfaced in OOXML as Latin-1 code points
(0x00..0xFF -> U+0000..U+00FF), matching how Word stores legacy font text.
"""

from __future__ import annotations

import json
import unicodedata
from functools import lru_cache
from pathlib import Path
from typing import Iterable

TABLES_PATH = Path(__file__).with_name("vn_legacy_tables.json")

LEGACY_CODECS = ("tcvn3", "vni", "viscii")
ALL_CODECS = ("tcvn3", "vni", "viscii", "viqr")


@lru_cache(maxsize=1)
def _load_entries() -> list[dict]:
    data = json.loads(TABLES_PATH.read_text(encoding="utf-8"))
    return data["entries"]


def _surface(byte_values: Iterable[int]) -> str:
    return "".join(chr(b) for b in byte_values)


@lru_cache(maxsize=None)
def _encode_map(codec: str) -> dict[str, str]:
    entries = _load_entries()
    if codec == "viqr":
        return {e["char"]: e["viqr"] for e in entries}
    if codec in LEGACY_CODECS:
        return {e["char"]: _surface(e[codec]) for e in entries}
    raise ValueError(f"unsupported codec: {codec}")


@lru_cache(maxsize=None)
def _decode_sequences(codec: str) -> tuple[tuple[str, str], ...]:
    pairs = sorted(_encode_map(codec).items(), key=lambda kv: len(kv[1]), reverse=True)
    return tuple((surface, char) for char, surface in pairs)


def nfc(text: str) -> str:
    return unicodedata.normalize("NFC", text)


def nfd(text: str) -> str:
    return unicodedata.normalize("NFD", nfc(text))


def encode_legacy(text: str, codec: str) -> str:
    """Encode NFC Vietnamese text to a legacy surface / VIQR string."""
    text = nfc(text)
    mapping = _encode_map(codec)
    out: list[str] = []
    for ch in text:
        out.append(mapping.get(ch, ch))
    return "".join(out)


def decode_legacy(surface: str, codec: str) -> str:
    """Decode legacy surface / VIQR text to Unicode NFC (greedy longest match)."""
    seqs = _decode_sequences(codec)
    out: list[str] = []
    i = 0
    n = len(surface)
    while i < n:
        for seq, ch in seqs:
            if surface.startswith(seq, i):
                out.append(ch)
                i += len(seq)
                break
        else:
            out.append(surface[i])
            i += 1
    return nfc("".join(out))


def encode_vntimeh(lower_text: str) -> str:
    """Surface typed under a TCVN3 heading font such as .VnTimeH.

    The caller passes lowercase text; ASCII letters are upper-cased, accented
    glyph bytes are kept as-is. Example: "cộng hòa" -> "CéNG HßA".
    """
    lowered = nfc(lower_text).lower()
    surface = encode_legacy(lowered, "tcvn3")
    return "".join(ch.upper() if "a" <= ch <= "z" else ch for ch in surface)


def decode_vntimeh(surface: str) -> str:
    return nfc(decode_legacy(surface, "tcvn3").upper())


def mojibake_utf8_cp1252(text: str) -> str:
    """Return text as UTF-8 bytes mis-interpreted as Windows-1252.

    Raises UnicodeDecodeError when the UTF-8 bytes include a CP1252-undefined
    byte (0x81, 0x8D, 0x8F, 0x90, 0x9D); fixtures pick sentences that avoid
    those bytes so the corruption stays fully reversible.
    """
    return nfc(text).encode("utf-8").decode("cp1252")


def undo_mojibake_utf8_cp1252(mojibake: str) -> str:
    return nfc(mojibake.encode("cp1252").decode("utf-8"))


def mojibake_utf8_cp1258(text: str) -> str:
    """Return text as UTF-8 bytes mis-interpreted as Windows-1258.

    Raises UnicodeDecodeError when the UTF-8 bytes include a CP1258-undefined
    byte (0x81, 0x8A, 0x8D, 0x8E, 0x8F, 0x90, 0x9A, 0x9D, 0x9E). In particular
    "Đ" (U+0110 = C4 90) cannot be represented in CP1258 mojibake.
    """
    return nfc(text).encode("utf-8").decode("cp1258")


def undo_mojibake_utf8_cp1258(mojibake: str) -> str:
    return nfc(mojibake.encode("cp1258").decode("utf-8"))


def scramble_combining_order(text: str) -> str:
    """NFD text whose combining marks are deliberately out of canonical order.

    Example: "ệ" -> e + U+0302 (circumflex, CCC 230) + U+0323 (dot below, CCC 220).
    NFC must reorder and compose these sequences back to precomposed letters.
    """
    out: list[str] = []
    for ch in nfc(text):
        parts = list(nfd(ch))
        if len(parts) > 2:
            marks = parts[1:]
            ccc = [unicodedata.combining(m) for m in marks]
            # Only swap when canonical combining classes differ; marks with the
            # same CCC keep their relative order (e.g. circumflex + acute).
            if len(set(ccc)) > 1:
                marks = marks[::-1]
            out.append(parts[0] + "".join(marks))
        else:
            out.append(nfd(ch))
    return "".join(out)


def self_test() -> None:
    samples = [
        "Tiếng Việt",
        "Cộng hòa xã hội chủ nghĩa Việt Nam",
        "Độc lập – Tự do – Hạnh phúc",
        "Báo cáo tổng kết công tác chuyển đổi số năm 2026",
    ]
    for codec in ALL_CODECS:
        for s in samples:
            enc = encode_legacy(s, codec)
            assert decode_legacy(enc, codec) == s, (codec, s, enc)
    for s in samples:
        try:
            m = mojibake_utf8_cp1252(s)
        except UnicodeDecodeError:
            continue
        assert undo_mojibake_utf8_cp1252(m) == s
        try:
            m8 = mojibake_utf8_cp1258(s)
        except UnicodeDecodeError:
            continue
        assert undo_mojibake_utf8_cp1258(m8) == s
    # CP1258 differs from CP1252 on bytes C3/CC/D0/D2/D5/DD/DE/E3/EC/F0/F2/F5/FD/FE.
    s8 = "Báo cáo tổng kết công tác chuyển đổi số năm 2026"
    assert mojibake_utf8_cp1258(s8) == (
        "BĂ¡o cĂ¡o tá»•ng káº¿t cĂ´ng tĂ¡c chuyá»ƒn Ä‘á»•i sá»‘ nÄƒm 2026"
    )
    assert undo_mojibake_utf8_cp1258(mojibake_utf8_cp1258(s8)) == s8
    s = "Tiếng Việt — Cộng hòa xã hội chủ nghĩa Việt Nam"
    assert nfc(nfd(s)) == s
    assert nfc(scramble_combining_order(s)) == s
    assert decode_vntimeh(encode_vntimeh("cộng hòa xã hội chủ nghĩa việt nam")) == (
        "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM"
    )
    print("vietnamese_codecs self-test OK")


if __name__ == "__main__":
    self_test()
