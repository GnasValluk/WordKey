# AGENTS.md — WordKey agent notes

Read this first, then `docs/PROGRESS.md` (current state) and `docs/PLAN.md` (what is next).
Update `docs/PROGRESS.md` whenever you finish, start, or block a meaningful unit of work.

## Project in one paragraph

**WordKey** is a production desktop app (Windows first) that detects and fixes Vietnamese
font / legacy-encoding errors in Word documents and normalizes everything to one
font/encoding. Default target for now: **Unicode NFC + Times New Roman** (architecture must
allow future presets/fonts). Supported formats: **`.docx` and, since v1.1.0, `.doc`**
(Word 97–2003, converted to `.docx` via Microsoft Word COM after CFB/FIB validation; see
D-022). `.docm`/`.dotx`, recursive folders, CLI, presets and macOS/Linux remain M4.

## Hard rules (do not violate)

1. **Never overwrite the source file.** Output is a new file named `ten_Unicode.docx` (name
   collision → `ten_Unicode (2).docx`, …). Save atomically (temp file in target folder →
   validate → replace).
2. **Do not modify the workspace blindly.** The folder started empty; the user later asked
   for it to be published on GitHub, so it is now a git repo (`origin` = GnasValluk/WordKey).
   Do not delete or rewrite user files, force-push, or rewrite history unless explicitly asked.
3. **Preserve default exceptions**:
   - OMML math runs (`m:oMath`/`m:oMathPara`, `m:r`) keep **Cambria Math**.
   - Symbol fonts (`Wingdings`, `Wingdings 2/3`, `Webdings`, `Symbol`, `Marlett`, `MT Extra`)
     in `w:sym`, literal symbol runs, and numbering bullet levels stay unchanged.
   - Exceptions must be **reported** to the user; offer opt-in override (UI toggle / CLI flag).
   - Everything else (body, headers/footers, first-page header/footer, footnotes, endnotes,
     comments, textboxes, hyperlinks, styles, numbering, table styles, `docDefaults`, theme
     major/minor, DrawingML/chart text, paragraph-mark `rPr`, tracked `w:ins`/`w:del`) is
     normalized to Times New Roman.
4. **Never alter** field instructions (`w:instrText`, `w:fldSimple/@w:instr`), bookmarks,
   tracked-change metadata, relationships, embedded binaries (images, xlsx, OLE), customXml.
   Golden outputs must keep these byte/structure-equivalent.
5. **All fixture content is synthetic.** No real user documents exist yet. Do not invent
   claims of real-world test coverage. Gaps are listed in `docs/FIXTURES.md`.
6. **Legacy detection must not corrupt clean text.** Plain ASCII/English inside `.VnTime` /
   `VNI-Times` only gets a font change (fixture 12). Low-confidence runs must surface an
   inline codec selector rather than guessing silently.
7. **Vietnamese UI copy is short, professional, non-verbose.** No redundant dialogs or
   explanatory paragraphs. Follow `docs/UI_UX.md`.
8. **Codec tables are data, not code.** `tools/fixtures/vn_legacy_tables.json` is the single
   source of truth for the 134 precomposed Vietnamese letters; port it to the engine data
   format rather than retyping tables.

## Current state (2026-12-27)

- **Git / GitHub:** repo `main` at **https://github.com/GnasValluk/WordKey** (public),
  remote `origin`. `.gitattributes` forces LF for text, binary for `.docx`/`.doc`/images.
- **Done (M0, tooling side):** reference codecs (`vietnamese_codecs.py`), 134-entry mapping
  JSON, OOXML fixture kit, **13 source + 13 expected fixtures**, `fixtures/manifest.json`,
  validator (`13/13 PASS`), real Word COM smoke test (`26/26` open cleanly, Word 16.0).
- **Done (docs):** `README.md`, this file, `docs/*` (PLAN, PROGRESS, DECISIONS, ARCHITECTURE,
  CODECS, FIXTURES, UI_UX).
- **Done (M1, complete):** .NET 10 SDK 10.0.405 installed; `WordKey.slnx`,
  `src/WordKey.Engine` (codecs incl. CP1258 mojibake, detector/scorer, intake/rejection,
  font normalizer, exception collector, output verifier,
  `WordKeyEngine.AnalyzeAsync`/`FixAsync`), `tests/WordKey.Engine.Tests` (**126/126 PASS**:
  101 M1 + 7 robustness tests added in M3 + 18 `.doc` tests added in M4).
  Engine outputs match golden fixtures semantically **13/13**, fixture 13 is a no-op,
  second pass is idempotent, and all 12 engine outputs open cleanly in Word COM with
  statistics equal to the goldens.
- **Done (tooling/CI):** `tools/engine/run-fixtures.cs`,
  `tools/fixtures/verify-engine-outputs-with-word.ps1` (12/12 PASS), `.github/workflows/ci.yml`.
- **Done (M2, complete except noted):** Avalonia 11.3.24 UI in `src/WordKey.App` +
  `tests/WordKey.App.Tests` (**52/52 PASS** incl. 7 `.doc` UI tests, build 0 warnings, `--smoke-test` exit 0, headless
  Skia snapshots reviewed for 8 states + 880×600). Branding: `tools/branding/generate_icons.py`
  → `assets/branding/*` and `src/WordKey.App/Assets/*`. `IWordKeyEngine` +
  `WordKeyEngine.PreviewCodec` added to Engine. D-020 records UI rules. M2.7 (resx) is partial;
  `docs/UI_UX.md` §12 shows what is NOT verified (real screen reader, physical DPI 150/200%,
  real user documents, narrow-screen drawer). D-014 still **proposed** (UI implements it).
- **Done (M3, main part; D-021):** `tools/build/publish.ps1` → self-contained single-file
  `win-x64` `WordKey.exe` (~47 MB) + `WordKey-v1.0.0-win-x64.zip` (~42 MB, contains
  `WordKey.exe` + `README.txt`) + `.sha256`; published exe smoke-tested (`--smoke-test` exit 0).
  `CHANGELOG.md`, `docs/releases/v1.0.0.md`, `.github/workflows/release.yml` (tags `v*`,
  windows-latest, `gh release create`/`upload --clobber`), GitHub Release `v1.0.0`.
  `RobustnessTests` (7 tests). Benchmark (dev machine, synthetic 3,007 paragraphs, 42 KB, no
  images): analyze 659 ms, fix 3,105 ms, second pass 212 ms. Still open: code signing, installer/
  auto-update, Word 2016/2019, visual/print check, large real-document perf, LICENSE (D-012).
- **Done (M4 `.doc`, v1.1.0; D-022):** `ILegacyDocConverter` + `WordComDocConverter`
  (late-bound Word COM: hidden, read-only, alerts off, `AutomationSecurity=ForceDisable`,
  `SaveAs2(..., 12)`; `BuiltInComInteropSupport=true` needed in App, Engine.Tests and the
  fixture tool). `LegacyDocProbe` validates CFB/FIB before conversion (rejects non-Word `.doc`
  → `NotADocx`, corrupt CFB/FIB → `CorruptDocument`, encrypted → `EncryptedDocument`, macros
  → `UnsupportedFormat`, >200 MB → `TooLarge`). Temp conversion under
  `%TEMP%\WordKey\convert\<guid>\converted.docx`, deleted on dispose/error/cancel; output is
  `ten_Unicode.docx` next to the `.doc` (collision `(2)`); `ConvertedFromLegacy` flags +
  `Warnings` entry `Tệp .doc đã được chuyển sang .docx bằng Microsoft Word.`; new error
  codes `ConverterUnavailable` (non-retryable) and `ConversionFailed` (retryable).
  3 synthetic `.doc` fixtures generated by `tools/fixtures/make_doc_fixtures.ps1` →
  `tools/fixtures/make_doc_fixtures/` (C# `BuiltInComInteropSupport`, `NoWarn CA1416`).
  App: `.doc` accepted in picker/drag-drop/folder scan (non-recursive), `LegacyConversionNote`
  in plan panel, **LƯU Ý** section for warnings, `.docm/.dot/.dotm/.dotx` stay error rows,
  hint `Chỉ hỗ trợ .docx và .doc.`, version `1.1.0`. `LegacyDocTests` (18) +
  `LegacyDocAppTests` (7). Real Word test passes on dev machine (Word 16.0), auto-skips
  without Word. Build 0 warnings, Engine 126/126, App 52/52, `--smoke-test` exit 0.
  **v1.1.0 released 2026-12-27** (tag `v1.1.0` → commit `2282fc9`; CI run `52035737226`
  green, Release run `52035870869` success; asset `WordKey-v1.1.0-win-x64.zip` 44,094,071 bytes,
  SHA-256 `4ad0d8862f8d902b4f60710caf7ac458d2e2e085205a92b550de2798abd9bce6`; downloaded asset
  hash matches `.sha256` and extracted exe `--smoke-test` exit 0).
  Known gap: published exe only smoke-tested; `.doc` flow verified via engine Word COM test and
  headless app test with fake converter, not manual GUI interaction on the published exe.
- **Not started:** M0.6 extra fixtures; remaining M4 items (`.docm`, recursive folder + CLI,
  other presets/fonts, macOS/Linux); `.doc` fixtures with tables/images/fields/real
  encryption/macros. Signing needs a certificate (not available).
- **Environment facts:** Python 3.12.10 with python-docx 1.2.0, lxml, Pillow, fontTools,
  openpyxl; **.NET SDK 10.0.405** installed. Word is at
  `C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE`; no LibreOffice; legacy
  fonts (`.VnTime`, `VNI-Times`, …) are not installed on this machine, so opening
  **source** fixtures in Word shows boxes/sans-serif glyphs — that is expected.
  Word's own rendering was not visually inspected; the COM smoke test only verifies clean
  open/statistics.

## Layout

```
docs/            PLAN, PROGRESS, DECISIONS, ARCHITECTURE, CODECS, FIXTURES, UI_UX
fixtures/        manifest.json + source/*.docx + expected/*.docx + legacy-doc/*.doc (generated; do not hand-edit)
src/WordKey.Engine/   net10.0 engine (codecs, intake, detection, normalization, verification, Legacy/)
src/WordKey.App/      Avalonia 11.3.24 MVVM desktop app (Views/XAML, ViewModels, Services, Styles, Assets)
tests/WordKey.Engine.Tests/  xUnit: 126 tests (incl. LegacyDocTests for .doc / Word COM / CFB probe)
tests/WordKey.App.Tests/     xUnit: 52 ViewModel tests (real engine on fixture copies + fakes, LegacyDocAppTests)
assets/branding/      logo.svg, wordkey.ico, wordkey-256.png (generated by tools/branding/generate_icons.py)
tools/fixtures/  Python 3.12 fixture toolchain (see below)
tools/branding/  generate_icons.py (Pillow)
```

## Commands

```powershell
# Always force UTF-8 in PowerShell before piping/printing Vietnamese text.
$env:PYTHONUTF8 = '1'
$OutputEncoding = [System.Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)

python tools\fixtures\vietnamese_codecs.py        # codec self-test
python tools\fixtures\generate_fixtures.py        # rebuild all fixtures + manifest.json (deletes stale *.docx)
python tools\fixtures\validate_fixtures.py        # static validation -> fixtures/validation-report.json
powershell -NoProfile -ExecutionPolicy Bypass -File tools\fixtures\verify-with-word.ps1
#   -> opens all 26 docs read-only in hidden Word, writes fixtures/word-open-report.json
powershell -NoProfile -ExecutionPolicy Bypass -File tools\fixtures\verify-engine-outputs-with-word.ps1
#   -> runs engine over fixtures, opens outputs + goldens in Word, writes fixtures/engine-word-report.json
powershell -NoProfile -ExecutionPolicy Bypass -File tools\fixtures\make_doc_fixtures.ps1
#   -> regenerates fixtures/legacy-doc/*.doc via Word COM (Windows + Word only; check no hidden WINWORD.EXE remains)
```

Reports (`fixtures/validation-report.json`, `fixtures/word-open-report.json`) are generated
and git-ignored; the `.docx` fixtures + `manifest.json` + `legacy-doc/*.doc` are the artifacts to keep.

## Fixture toolchain map

| File | Role |
|---|---|
| `tools/fixtures/vietnamese_codecs.py` | Reference encode/decode: `tcvn3`, `vni`, `viscii`, `viqr`; `encode/decode_vntimeh`; `mojibake_utf8_cp1252` / `undo_mojibake_utf8_cp1252`; `nfc`/`nfd`; `scramble_combining_order`. |
| `tools/fixtures/vn_legacy_tables.json` | 134 entries `{u, char, tcvn3, vni, viscii, viqr}`; byte arrays use Latin-1 surface (`U+0000..U+00FF`). |
| `tools/fixtures/docx_kit.py` | python-docx + raw OOXML helpers: fonts, theme runs, comments, notes, VML textbox, OMML, `w:sym`, hyperlink, fields, tracked changes, sdt, Wingdings numbering, zip editing, `normalize_docx_for_expected()` which produces goldens from sources. |
| `tools/fixtures/generate_fixtures.py` | The 13 fixture builders. Each builds **source and expected in parallel** (`FixtureBuilder.expected` swaps encoded→NFC text and legacy→TNR font, then `normalize_docx_for_expected` rewrites every remaining font slot). |
| `tools/fixtures/validate_fixtures.py` | ZIP/XML/relationship checks, expected text present / broken surface gone, NFC check, font audit (normal vs math vs symbol contexts, theme attrs, theme1.xml, DrawingML), protected part hashes, feature-specific assertions (09/10/11/13). `.docx` only. |
| `tools/fixtures/make_doc_fixtures.ps1` + `make_doc_fixtures/` | C# tool (`BuiltInComInteropSupport=true`, `NoWarn CA1416`) that opens `fixtures/source/<id>.docx` read-only/hidden in Word and saves `fixtures/legacy-doc/<id>.doc` (`wdFormatDocument97=0`). Default ids: 01, 05, 12. |

## Pitfalls learned the hard way

- **PowerShell + Python Unicode:** default console/pipe encoding mangles Vietnamese. Set the
  three variables above in every shell call that involves Vietnamese literal text, or write
  files with the `write` tool instead of here-strings.
- **python-docx default template** uses theme fonts (`minorHAnsi`/`majorHAnsi`) in
  `docDefaults`; goldens must therefore rewrite theme1.xml (latin/ea/cs → TNR) **and** strip
  `w:asciiTheme`/`w:hAnsiTheme`/`w:eastAsiaTheme`/`w:cstheme` from every `w:rFonts`.
  Default numbering has a `Symbol` bullet — the font audit counts symbol fonts only when
  declared on non-numbering parts.
- **Word COM cleanup:** open hidden, `DisplayAlerts = 0`, open `(path, $false, $true, $false)` =
  no conversion prompt / read-only / not added to MRU, `$doc.Close($false)`, `$word.Quit()`,
  release COM objects and `[GC]::Collect()`. A script that throws before `Quit()` leaves a
  hidden `WINWORD.EXE`.
- **`$PSScriptRoot` is empty in `param()` defaults** under Windows PowerShell 5.1 when run
  via `-File`; compute defaults in the body from `$MyInvocation.MyCommand.Path`.
- **Manifest fields:** source path is `file` (`source/<id>.docx`), golden path is `expected`
  (`expected/<id>.docx`). There is no `source` key.
- **`parse_xml` in python-docx** needs declared prefixes (`w`, `r`, `m`, `wp`, `a`, `pic`, `v`);
  `docx_kit.w_nsdecls()` provides them. Don't add a duplicate `xmlns:v` inside fragments.
- **VISCII** maps some letters into C0/C1 control bytes; fixtures only use sentences whose
  bytes are XML-safe, but the engine codec must still cover the full table.
- **Mojibake fixtures** only use sentences whose UTF-8 bytes all exist in CP1252 (no
  `0x81 0x8D 0x8F 0x90 0x9D`) so the corruption round-trips.
- **Generated `.docx` are deterministic-looking but binary**; compare text/fonts/structure in
  tests, not raw bytes, unless the engine preserves untouched parts byte-for-byte.
- **Word COM from .NET (`WordComDocConverter`, fixture tool, Engine.Tests)** needs
  `<BuiltInComInteropSupport>true</BuiltInComInteropSupport>` in every executing project
  (already set in `src/WordKey.App`, `tests/WordKey.Engine.Tests`, `make_doc_fixtures`), else
  late-bound `Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"))` throws.
  Tests must keep the real-Word path guarded so Linux CI skips it cleanly.
- **`.doc` tests on Linux CI:** all `.doc` behavior except the real-Word test uses
  `ILegacyDocConverter` fakes and crafted CFB bytes; never require `WINWORD.EXE` in tests
  without an early return when `WordComDocConverter.IsAvailable` is false.

## Next actions (in order)

1. Remaining M4 after v1.1.0: `.docm`/`.dotx`, recursive folders + CLI, extra
   presets/fonts, macOS/Linux. Extra M0.6 fixtures + richer `.doc` fixtures
   (chart/DrawingML/SmartArt/glossary/even-page/CP1258 `.docx`; `.doc` tables/images/fields/real macros/encryption).
2. Remaining M3 gaps: code-signed installer (Velopack/MSIX) when a certificate exists, large-document/
   batch benchmarks, Word 2016/2019 and visual/print checks, LICENSE decision (D-012).
3. Confirm D-014 with the user (clean file → no `_Unicode` copy); update `docs/DECISIONS.md` when confirmed.
4. Update `docs/PROGRESS.md` at every step; log new decisions in `docs/DECISIONS.md`.
5. Commit and push to `origin/main` after each meaningful unit (CI runs on push/PR).

## Engine commands

```powershell
$env:DOTNET_CLI_TELEMETRY_OPTOUT = '1'; $env:DOTNET_NOLOGO = '1'
dotnet build WordKey.slnx -v m
dotnet test tests\WordKey.Engine.Tests\WordKey.Engine.Tests.csproj
dotnet test tests\WordKey.App.Tests\WordKey.App.Tests.csproj
dotnet run --project src\WordKey.App\WordKey.App.csproj          # run the app
Start-Process src\WordKey.App\bin\Debug\net10.0\WordKey.exe -ArgumentList '--smoke-test' -PassThru -Wait
dotnet run tools\engine\run-fixtures.cs -- --fixtures fixtures --out artifacts\engine-out
powershell -NoProfile -ExecutionPolicy Bypass -File tools\build\publish.ps1 -Version 1.1.0
#   -> artifacts\publish\win-x64\WordKey.exe, smoke-test, artifacts\release\WordKey-v1.1.0-win-x64.zip(+ .sha256)
```

- App tests run headless (no Avalonia runtime): `MainViewModel(IWordKeyEngine, IShellService)` with
  `FakeShellService`/`FakeEngine` over real fixture copies in temp folders. `tests/WordKey.App.Tests/TestSupport.cs`
  has `TempWorkspace`, `FakeShellService`, `FakeEngine` (hooks for cancel/error), `TestDocx.CreateAmbiguousDocx`.
- UI copy: `ViewModels/CodecCatalog.cs` + `ErrorMessages.cs` centralize codec labels and error copy; other
  strings live in `MainWindow.axaml`. Keep Vietnamese copy short per `docs/UI_UX.md` §6.
- GUI snapshot check (optional, dev-only, not in repo): an `Avalonia.Headless` + `Avalonia.Skia` console app that
  configures `AppBuilder.Configure<WordKey.App.App>().UseHeadless(...).UseSkia()`, runs `SetupWithoutStarting()`,
  shows `MainWindow(vm)`, calls `Dispatcher.UIThread.RunJobs()` and saves `window.CaptureRenderedFrame()`.
  Important: do async VM prep (fixture copies) *before* `SetupWithoutStarting()` to avoid deadlock; call
  `Environment.Exit(0)` at the end. The earlier probe was in `%TEMP%\opencode\ui_shot` (outside repo).
