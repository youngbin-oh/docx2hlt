# docx2hlt — DOCX → NKEditor .hlt converter

Converts Microsoft Word `.docx` files into `.hlt` files that open in
NKEditor (지식재산처 전자문서 작성 S/W, KIPO e-filing editor).

The document type is detected first and printed (`document type: ...`);
each kind has its own output path:

- **국내 특허 명세서 (spec)** — a `.docx` that contains patent-section
  headings (【발명의 명칭】, 【기술분야】, 【배경기술】, 【발명의 내용】,
  【청구항 …】, 【요약】, 【도면 …】 …) is converted into a **real
  structured 특허명세서**: the structure pane (구조창) populates with
  발명의 설명 → 청구범위 → 청구항 1…N, and **제출파일(생성/변환)** runs
  on it without the "문서 종류가 잘못되었습니다" error.
  (KIPO XML root `<KIPO><PatentCAFDOC>`.)
- **국문 PCT 명세서 (pct)** — PCT명세서(국제출원) 한글서식. The same
  parse, emitted as WIPO ST.36 `<application-body lang="ko">`
  (application-body-v1-6.dtd): 【청구의 범위】, 【기술적 해결방법】,
  【발명의 실시를 위한 형태】, 【요약서】 without 【요약】/【대표도】.
  NKEditor builds that import as document kind **03** (header byte 0x20;
  PctPat.frm, PCT번역문 제출서 = 국내진입), and 제출파일 변환 then fails
  with E-259 "이 문서는 특허법 시행규칙에 따라 작성되지 않았습니다". A new
  국제출원 한글서식 document (PctPatHD.frm) saves as kind **0x48** with an
  otherwise identical header, so after the save docx2hlt sets that byte
  03 -> 48 (`set_pct_intl_kind`); verified: a patched Korean PCT file
  passes 제출파일 변환. Any other value is left alone with a warning.
  Claim lines are separate sibling `<claim-text>` elements (this import
  drops `<br/>` inside claim-text). `<disclosure>` and
  `<mode-for-invention>` replace the domestic `<summary-of-invention>` /
  `<description-of-embodiments>`; each `<figure>` holds one image (extra
  images are dropped with a warning); a docx 【대표도】 is ignored.
  (`<KIPO><PCTPatentCAFDOC>` does not work - NKEditor builds a domestic
  spec from it; `PCTPatentDOC` comes out as raw text.)
- **영문 PCT 명세서 (pct_en)** — PCT명세서(국제출원) 영문서식. Same
  ST.36 build with `<application-body lang="en">`, from English
  headings (【DESCRIPTION】, 【Invention Title】, 【Technical Field】,
  【Background Art】, 【Disclosure】, 【Technical Problem】, 【Technical
  Solution】, 【Advantageous Effects】, 【Description of Drawings】,
  【Best Mode】, 【Mode for Invention】, 【Industrial Applicability】,
  【CLAIMS】, 【Claim N】, 【ABSTRACT】, 【DRAWINGS】, 【Figure N】/【FIGURE
  1A】; case and spacing are ignored, see `HEAD2XML_EN`). NKEditor saves
  this import as kind **0x49** directly - the kind of filed
  English PCT .hlt files - so no header patch is needed (a 03 would be
  set to 49). Text right under 【ABSTRACT】 is the abstract. A claim set
  without 【Claim N】 headings ("1. A method ..." paragraphs under
  【CLAIMS】 in a filed spec) is split on the numbers, which must run 1, 2, 3...
  (a "2." inside a claim body does not start claim 2). Figure numbers keep
  their letter in upper case (1A).
- **의견서 (opinion)** — emitted as `<KIPO><OpinionDOC><Opinion>`, the
  vocabulary of an NKEditor-exported 의견서: `<P indent align>`, `<B>`,
  `<U>`, `<I>`, `<SB>`/`<SP>`, `<BR/>`, images as `<EMI>` (JPEG,
  `opnNNNNN.jpg`, mm), tables as **native OASIS tables** (column widths,
  horizontal/vertical merges) instead of images. The docx 【의견내용】
  line is dropped (the Opinion element is that item). Indent follows the
  docx2hml rule: 【…】 lines, bare [청구항 N], 인용발명N captions 0,
  other paragraphs 14. Header kind byte 07.
- **보정서 (amend)** — only detected: 보정서 .hlt files are made from the
  .fin, so an amendment docx goes flat (its 【청구항 N】 lines would
  otherwise pass it off as a spec).
- **Flat** — any other `.docx` is converted as a plain NKEditor
  document (no element tree), preserving text/formatting/images.

Kind detection (`detect_kind`), first match wins:

1. a 【의견내용】 marker -> opinion; a line starting with 【보정대상 항목】 /
   【보정방법】 / 【보정내용】 -> amend;
2. filename contains 의견서 -> opinion, 보정서 -> amend;
3. with patent-section headings: a `WO` or `PCT` token anywhere in the path
   (`SP00001-WO0`, `...-WO_SP00002`, `SP00003-PCT`) -> pct; a `KR` token
   (`P0000001-KR0`, `-KR1`, `_KR_`) -> spec (KR working drafts sometimes
   carry PCT headings but were filed as domestic specs); PCT-only headings
   (【청구의 범위】, 【기술적 해결방법】, 【발명의 실시를 위한 형태】,
   【발명의 실시를 위한 최선의 형태】) -> pct; else spec (【산업상
   이용가능성】 is no cue: the domestic form has that item too);
4. otherwise flat.

English ST.36 headings (at least 3, outnumbering the Korean ones) mean
pct_en before step 3, whatever the case folder says.

Only WO, PCT and KR are looked at: .hlt is for KIPO filings, so other
country codes (national-stage and foreign cases) never need converting. A
token is the code with no Latin letter right before or after it (digits
may follow: `KR0`, `WO1`); WO/PCT win over KR. Override with `--kind=spec|pct|pct_en|opinion|flat` (`--flat` =
`--kind=flat`).

Headings the form has no element for (e.g. 【배경 및 요약】, 【Summary of
the Drawings】) are not items: the line stays as plain `[...]` text inside
the section before it, and the run reports each one as a warning. Body
text right under a container heading (【청구범위】, 【도면】, 【요약서】,
【CLAIMS】, ...) that is not a numbered claim has no XML slot and is also
reported. 【수학식 N】 / 【표 N】 / 【화학식 N】 lines become items in
domestic specs (see below); in PCT, and in a domestic spec when no
picture follows, they stay `[ ]` lines (only the domestic fallback is
reported). 【Equation N】 / 【Table N】 lines are not reported.

## Usage

```
docx2hlt.bat input.docx output.hlt
```

or directly:

```
python docx2hlt.py input.docx output.hlt
```

Batch (sequential — the structured path drives the NKEditor GUI):

```
python docx2hlt.py a.docx b.docx c.docx    # each -> <same name>.hlt beside it
```

Right-click also accepts multiple selected `.docx` files (one window, files
converted one after another) once `register_ctx.ps1` has been re-run.

## Right-click (Explorer) usage

Run `register_ctx.ps1` once (PowerShell) to add a **"HLT 파일로 변환"**
verb to the `.docx` right-click menu. After that, right-click any
`.docx` in Explorer → **HLT 파일로 변환** — it writes `<same name>.hlt`
in the same folder. Remove it with `unregister_ctx.ps1`.

## Drag-and-drop window (docx2hlt_gui.exe)

Run `docx2hlt_gui.exe` (or a shortcut to it) and drop `.docx` files or
folders (top-level `.docx` only) on the window, or on the exe's icon.
They are converted one after another, with the same live log the console
shows. No right-click registration is needed, so sharing this whole
folder is enough to install it on another PC.

- Output: next to each `.docx` by default; **저장 위치 → 지정한 폴더**
  sends the `.hlt` and its review files to one folder instead. Two
  same-named `.docx` from different folders become `name.hlt` and
  `name (2).hlt` there. The choice is kept per user in
  `%APPDATA%\docx2hlt\gui.ini`.
- 문서 종류: 자동 판별 by default; the other entries pass `--kind=...`.
- 이미지 자동 변환 (checked by default, kept in `gui.ini` as
  `image_convert`): unchecked passes `--no-image-convert` (see Images).
- 검토 파일 (checked by default, `make_review`): unchecked passes
  `--no-review` - no `.rtf` / `.compare.docx`, about 35 s less per file.
- NKEditor 창 보이기 (unchecked by default, `nk_visible`): checked passes
  `--nk-visible` - NKEditor runs on the normal desktop, minimized,
  instead of the hidden one.
- 로그 (checked by default, `save_log`): passes
  `--log-dir=%APPDATA%\docx2hlt\logs`; each run writes
  `<YYYYMMDD-HHMMSS>_<docx name>.log` there - the console output with
  progress redraws collapsed, plus nkwin's step trace (dialogs, save
  paths, hidden-desktop clean-up) that the console shows only with
  `NKWIN_DEBUG=1`. Logs older than 90 days are deleted. 로그 폴더 열기
  opens the folder.
- 변환 후 열기 (`open_after`: 0 열지 않음, 1 .hlt in NKEditor, 2
  .compare.docx in Word, 3 both): after a successful conversion.
- 표 (`tables`: `image` 그림으로 넣기, `table` 표로 넣기): passes
  `--tables=...` (see "Tables and 【표 N】"). docx2hlt.py reads this key
  from `gui.ini` when no `--tables` is given, so the right-click menu
  follows the window's choice.
- Every option is saved in `gui.ini` as soon as it changes and restored
  at the next start.
- Python: `python\python.exe` in this folder when bundled, otherwise
  `python.exe` on PATH (the WindowsApps store stub is skipped), then the
  `py` launcher. The window logs which one it uses and whether Pillow is
  there. `docx2hlt.bat` and the right-click `docx2hlt_ctx.cmd` also use
  the bundled one first.
- On start it sets NKEditor's per-user `RUNASINVOKER` compatibility flag
  (HKCU) when missing, and warns when NKEditor or Word is absent.
- Run it with normal rights: an elevated window cannot receive drops
  from Explorer.
- Rebuild with:
  `C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe /nologo
   /target:winexe /codepage:65001 /win32icon:docx2hlt.ico
   /out:docx2hlt_gui.exe /r:System.Windows.Forms.dll
   /r:System.Drawing.dll docx2hlt_gui.cs`

## Requirements

- Windows with **NKEditor** installed (default `C:\KipoNet\NKEditor`).
  - Patent documents need the full NKEditor app — it builds the
    element tree and writes the `.hlt` itself via Save-As automation.
  - Non-patent (flat) conversion only needs `hwplt32.dll` from that
    directory. If installed elsewhere, pass the dir as a 3rd arg to
    `TerConv.exe` or edit `NK_DIR` in `docx2hlt.py`.
- Python 3 (stdlib) **plus Pillow** (`pip install Pillow`) — used to
  normalize embedded images. Or no install at all: the `python\` folder
  holds the official embeddable Python 3.12.10 (python.org
  `python-3.12.10-embed-amd64.zip`, PSF-signed) with Pillow 12.3.0 in
  `python\Lib\site-packages`. An embeddable Python does not put the
  script's folder on `sys.path`, so `python\python312._pth` lists `..`
  (this folder) for `import nkwin`; keep that line when upgrading it.
- `TerConv.exe` — prebuilt 32-bit helper in this folder (flat path).
- `nkwin.py` — ctypes/Win32 driver that imports the generated KIPO XML
  into NKEditor and triggers Save-As (structured path).
- **Microsoft Word** — needed when the docx contains OMML equations
  (`m:oMath`) or tables (`w:tbl`): `EqRender.exe` renders each
  equation **and each table** to a trimmed 300dpi TIFF (equations G4;
  tables gray, made 1-bit G4 with dot-screen shading by docx2hlt):
  equations via `Range.EnhMetaFileBits` / `Range.CopyAsPicture` → EMF →
  rasterize → crop, tables page by page via XPS (next paragraph). Tables
  keep their full visual layout (grid, borders, merged cells) as an
  inline image at their original document position — the alternative
  (flattening cells into paragraphs) loses the table structure.
  **Tables, page by page** (`TABLE_METHOD = 'pages'` in docx2hlt.py,
  handed to EqRender as `EQRENDER_TABLES`; the way the Word add-in's
  `TableInlineTiffTransformer` works). Word itself breaks the table into
  pages and every page becomes one picture. EqRender gives every section
  of its temp copy a text area as tall as one picture (220 mm; margins
  36 pt, no header/footer offset, no page border, mirror margins off),
  keeps the rows whole (`Rows.AllowBreakAcrossPages` off, "keep with
  next" and text wrapping cleared) and exports the table's range to XPS
  (`Range.ExportAsFixedFormat`): Word lays a range out from the top of a
  page of its section, without header and footer, over as many pages as
  it takes. A page ends at a row border, heading rows marked "repeat"
  are repeated, and nothing is copied anywhere, so the table keeps the
  layout Word shows. (The add-in pastes the table into a blank document
  first; there it takes that document's styles and is laid out
  differently. `CopyAsPicture`, the way described after this one, fits
  the columns of an auto-width table again, leaves out the table style's
  paragraph spacing - rows came out 8 pt taller per paragraph in a
  document whose defaults have space after -, draws a full-width table
  in a 189 mm frame - 87% text size once fitted into 165 mm, right border
  missing - and clips a table wider than that frame: a 257 mm table in a
  landscape section lost its first column.)
  The XPS pages are drawn at 300 dpi by WPF, the page's visual straight
  into the bitmap with `EdgeMode.Aliased` (through a `VisualBrush`, as
  the add-in does it, a 2 px border is spread over 3-5 gray pixels and
  comes out 2-5 px thick once 1-bit), cropped to the ink and to one
  common width. One export is enough for most tables: one page - one
  picture (drawn smaller when wider than the page box); two pages that
  together are at most 255 mm - exported again on one page and drawn
  small enough for the box (the 15% rule below); otherwise the pages are
  the pictures (a table scaled below 90% for its width is exported again
  on taller pages, so that a picture still fills the box). A row taller
  than the page runs off the sheet when kept whole (ink down to the
  sheet's foot): the table is exported again with rows free to break,
  and the border Word draws at such a break is whited out (the add-in's
  `RemoveContinuationBorders`). A row only a little taller (it runs into
  the bottom margin) stays whole and the table is drawn again that much
  smaller. `tblmap.tsv` then has two more columns, `page` and the scale:
  docx2hlt takes such parts as the pictures instead of joining and
  cutting them. A table in a section with text columns or with
  footnotes, or one whose export fails, goes the CopyAsPicture way.
  `EQRENDER_ROWBREAK=doc` leaves the rows as the document has them (the
  add-in's behaviour: pages are filled, a row may run on),
  `EQRENDER_EDGE=aa` draws antialiased, `EQRENDER_SKIP_EQ=1` skips the
  equations (table tests).
  **The CopyAsPicture way** (`EQRENDER_TABLES=image` for every table;
  otherwise only what the page export leaves).
  `CopyAsPicture` lays the copied range out on one page
  of the document's page size and drops what does not fit, so a table
  running over a page used to come out as its first page only - the rest
  was lost without a word. EqRender now gives every section of its temp
  copy the tallest page Word allows (22 in, small margins, no
  header/footer offset) before the tables are copied; one picture then
  holds about 530 mm of table. A picture taller than 3/4 of that page
  may still be cut (pagination hints are cleared first, so that a cut
  picture is always about one page tall; the tallest inline picture in
  the table is allowed for), so such a table is split in two between
  rows (`Table.Split`; a column break at the row for a table with
  vertically merged cells, where `Split` refuses with "cannot access
  individual rows") and each half is copied again, until every part is
  short enough to be whole. For tables with vertically merged cells
  docx2hlt lists the rows no merged cell runs across (`tblsplit.tsv`:
  ordinal, row count, rows), and the split takes the listed row nearest
  the middle. Parts are `tblNNNN.tif`, `tblNNNN_02.tif`, ...;
  `tblmap.tsv` is "ordinal, part, w_mm, h_mm". A single row taller than
  the page cannot be drawn whole: it is reported (`TBLCUT`, a warning in
  the review report). `EQRENDER_TRACE=1` prints the timing of each table
  step to stderr.
  A table is rendered at 300 dpi at its Word size and scaled down only
  when wider than 165 mm. (It used to be fitted into 165x222 mm by its
  picture frame, margins included, which gave every table of a
  Letter-size document 87% of the resolution.) docx2hlt
  (`join_table_parts`, `split_table_image`) stacks the parts and cuts a
  table taller than the 222 mm page box (E-218) into pictures of about
  equal height: at a row border (a thin horizontal line with clear rows
  right above and below it; a full-width border before one that stops
  at a merged cell; the border goes into both pictures), else through a
  band of rows holding no ink but the vertical borders (one row taller
  than the page box, a table without horizontal lines), else at the
  limit. Up to 15% over the box - a table that fills one Word page - it
  stays one picture and is scaled down, as before. In the XML the
  pictures are consecutive `<p>` elements with one `<img>` each (inside
  one `<p>` they are inline pictures that run on, side by side when
  narrow: the PCT import drops `<br/>`, the domestic one starts an
  unnumbered paragraph). They are never put in a 【표 N】 item (see
  "Tables and 【표 N】"). The review report lists every table that was cut
  up or scaled.
  Because rendered tables/equations are pixels, their text is NOT
  subject to KIPO charset sanitization; unsupported characters inside
  them are harmless. Rendering is **retried a few times** before any
  linear-text fallback (Word COM fails transiently when a running
  WINWORD sits on a modal prompt — close Word's dialogs and rerun if
  you see the WARNING in the charset report). Without Word/rendering,
  equations degrade to linear text and tables fall back to cell-flattened
  paragraphs.
  Word's `CopyAsPicture` of an equation is only one text line (18pt)
  tall and clips every glyph to that line box (`ETO_CLIPPED`), which
  cut off fraction denominators and numerator tops. EqRender clears
  that flag on the equation EMF's text records and grows the picture
  frame to cover all baselines before rasterizing (tables untouched).
  Order: the equations outside tables, then the tables, then the
  equations of any table that failed to render (its cells are flattened
  to text, so they are needed after all; drawn from a freshly opened
  copy, because the table step changes page size and tables). Equations
  inside a table that became a picture are not drawn on their own. A
  table with tracked deletions is never a picture, so its equations go
  with the first group. `EQRENDER_SKIP_TBL=1` (set for 표로 넣기 and
  의견서): no table pictures, every equation. `EQRENDER_FAIL_TBL=n` makes
  table n fail, for tests.
  Equation images are keyed by their index in Word's `doc.OMaths`
  (`eqNNNN.tif`), and `docx2hlt.py` numbers the `m:oMath` elements the
  same way (`main_story_omaths`: document order, main story, inside
  tables too, tracked deletions included, text boxes excluded). So an
  equation inside a rendered table, a tracked-deleted equation, or one
  that fails to render can't shift later equations onto the wrong
  image. If Word's equation count differs from the XML's, no equation
  image is used: every equation becomes linear text and a warning is
  written, because a wrong equation is worse than linear text.
  Equations take their EMF from `Range.EnhMetaFileBits` (no clipboard)
  when Word provides it: over a remote-desktop session each clipboard
  copy cost 5-10 s (148 equations: 21 min; 370 equations: would
  be ~50 min), EnhMetaFileBits ~0.2 s with the same drawing and mm size.
  Tables that go the CopyAsPicture way stay on the clipboard, because
  EnhMetaFileBits lays out a table
  wider than the text column narrower than Word shows it (one
  table: 161 mm instead of its 180 mm grid). The EqRender timeout scales with
  the object count (15 s each, at least 600 s), and a timeout is not
  retried: retries only timed out again and each left a hidden WINWORD.
  Rebuild with (the XPS pages need WPF, in the framework's `WPF` folder):
  `csc -target:exe -out:EqRender.exe
   -lib:%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\WPF
   -r:System.Drawing.dll -r:System.Windows.Forms.dll
   -r:Microsoft.CSharp.dll -r:PresentationCore.dll
   -r:PresentationFramework.dll -r:WindowsBase.dll -r:ReachFramework.dll
   -r:System.Xaml.dll EqRender.cs`
- `DocCmp.exe` — Word COM `CompareDocuments` driver for the
  `.compare.docx` review artifact. Rebuild with:
  `csc -target:exe -out:DocCmp.exe DocCmp.cs`
  It opens the source read-only and first turns its fields into their
  result text (Field.Unlink; EMBED, LINK, INCLUDEPICTURE, EQ and fields
  holding a picture stay): the .hlt keeps no fields, and Word marks a
  field against the same plain text as deleted + inserted even with
  CompareFields off (ClaimMaster wraps words such as "necessarily" in
  HYPERLINK fields). EqRender and DocCmp get a copy of the source under
  a fresh random name (`word_copy`): after a crash Word asks about the
  file's path again in a dialog DisplayAlerts does not suppress, which
  blocks the hidden Word.
- **Smart App Control** (Windows 11) blocks every unsigned program:
  `EqRender.exe`, `DocCmp.exe`, `TerConv.exe` and `docx2hlt_gui.exe` are
  built locally and carry no signature, so with it on they do not start
  ("애플리케이션 제어 정책에서 이 파일을 차단했습니다", error 4551;
  Code Integrity event 3077, policy `VerifiedAndReputableDesktop`).
  `python.exe` (PSF-signed) and NKEditor still run, so a conversion goes
  on without the Word step: equations become linear text, tables text
  lists, and no `.compare.docx` is made - each reported as a warning.
  State: `HKLM\SYSTEM\CurrentControlSet\Control\CI\Policy`
  `VerifiedAndReputablePolicyState` (1 on, 2 evaluation, 0 off).

## How it works — structured (patent) path

The `.hlt` patent structure is built by NKEditor's own import engine,
not synthesized by hand:

1. `docx2hlt.py` parses the docx and detects patent sections
   (`_is_patent_doc`). For a patent doc it calls `build_patent_xml`,
   which maps each section to the KIPO **PatentCAFDOC** schema and
   writes a `PatentCAFDOC` XML document plus `patNNNNN.tif` images:
   `description` → invention-title / technical-field / background-art /
   summary-of-invention{tech-problem, tech-solution, advantageous-effects}
   / description-of-drawings / description-of-embodiments, then `claims`,
   `abstract` (+abstract-figure figref), `drawings` (`<figure num>` +
   `<img he wi file img-format>`).
   - Paragraph `<p>` elements get sequential `num` attributes; claims
     and figures are numbered independently.
   - Sections that have no content are omitted — `tech-problem` /
     `advantageous-effects` etc. are `(heading*, p+)+` and an *empty*
     element makes NKEditor's submission export fail with
     "XML 변환시 오류가 발생했습니다".
   - `abstract-figure`'s `<figref num>` is resolved against the figure
     numbers actually emitted (docx "도 3" that split into 3a/3b
     resolves to a real figure; a dangling reference also breaks export).
   - Description items besides the sections above (domestic spec, per
     `Epasl\INCLUDE\Schema\PatentCAFDOC.xsd`): 【선행기술문헌】
     `<citation-list>` holding 【특허문헌】 `<patent-literature>` and
     【비특허문헌】 `<non-patent-literature>`; 【실시예】/【실시예 N】
     `<embodiments-example ex-num>` inside the embodiments section (a bare
     【실시예】 with no embodiments section open is that section);
     【부호의 설명】 `<reference-signs-list>`; 【산업상 이용가능성】
     `<industrial-applicability>`; 【수탁번호】
     `<reference-to-deposited-biological-material>`; 【서열목록 자유텍스트】
     `<sequence-list-text>`. The last four follow the docx order. All were
     checked to come back as items with their text in NKEditor's RTF export
     (2026-11-16). 【부호의 설명】 used to be folded into 도면의 간단한 설명
     and the others written as plain [ ] lines.
     NKEditor shows `<tech-problem>` as 【해결하려는 과제】, so a docx
     【해결하고자 하는 과제】 comes back under that name; the schema's
     `<tech-problem-for-soultion>` imports with no heading at all.
     In 국문/영문 PCT documents these items stay [ ] lines (with a
     warning): the PCT form has no such items - an import shows no heading,
     folds the text into the item before and drops non-patent-literature
     text entirely (`PCT_NO_ITEM`).
   - **【수학식 N】 / 【화학식 N】 (domestic specs)**: a line
     holding only the label, followed by a paragraph holding only one
     picture (a rendered OMML equation, an image), or the label and the
     picture in one paragraph, becomes
     `<p num><maths|chemistry num="N"><img/></...></p>` (CAFCommon.xsd).
     The label paragraph itself is not written - the element is the item.
     Checked in NKEditor's RTF export (2026-11-16): 【수학식 3】 and
     【화학식 1】 come back as items with their pictures. When the
     next paragraph is text (an equation typed as plain text), mixes text
     and pictures, has more than one picture, or is a heading, the label
     stays a plain `[수학식 N]` line with a warning: the item's content
     must be a picture or table (S-009). 【반응식 N】 is not an item and
     stays `[ ]` without a warning.
   - **Tables and 【표 N】** (`TABLE_MODE`, `--tables=image|table`, the
     window's 표 setting): a 【표 N】 item must hold a real table -
     제출파일 변환 fails when it holds a picture (user report 2026-12-12;
     the earlier `<tables num><img/></tables>` form only passed NKEditor's
     import and RTF export).
     `image` (default): every table is a picture paragraph (see "Tables,
     page by page") and every 【표 N】 / 【Table N】 label line becomes a
     plain `[표 N]` line; the review report counts them.
     `table` (spec, 국문/영문 PCT): no table is rendered (EqRender runs
     for equations only, or not at all) and every top-level body table
     becomes `<p num><tables num="N"><table><tgroup ...>` - the OASIS
     exchange table that the 의견서 path already writes (`oasis_table`;
     the KIPO schema puts `<tgroup>` in the OASIS namespace, the PCT DTD
     has no namespace). Column widths are the docx grid in 1/1800 inch,
     shrunk to 165 mm; horizontal merges are `namest`/`nameend`, vertical
     ones `morerows`; cell paragraphs are joined with `<br/>`; equations
     and pictures in a cell are `<img>`. The number is the 【표 N】 label
     right before the table - up to `TBL_CAPTION_MAX` (2) caption lines
     between them stay in front of the item - else the next number no
     label in the document uses (reported). A 【표 N】 with no table after
     it becomes `[표 N]`. A table in the claims, title or drawings, where
     no item can stand, is written as its cell paragraphs (warning).
     Checked in NKEditor's RTF export (2026-12-12): every table comes
     back as an RTF table under its 【표 N】 item, merged cells included.
     What the editor's table does not keep: cell shading, missing or
     partial borders (every cell gets a thin border), heading-row
     repetition and the docx font size (cells come out 10 pt).
     The compare doc shows the added 【표 N】 lines as insertions; DocCmp
     takes a table one or two short lines below its anchor as surviving.
   - In 국문/영문 PCT documents (and in claims) 【수학식 N】 labels stay
     plain `[수학식 N]` text and the equation is an inline `<img>` inside
     the body `<p>`: the earlier inference that ePCT's PDF breaks lines
     at such items is not verified, so PCT keeps the old form.
     Mid-paragraph `【…】` are rewritten to `[…]` everywhere
     (E-204/205/206 forbid the brackets outside real identification
     items).
   - Images keep their position inside paragraphs (`<img>` spliced at
     the original text offset) — only images under a `【도 N】` heading
     become `<drawings><figure>` elements. `he`/`wi` are clamped to the
     165×222mm KIPO page box (E-218).
   - **Images (이미지 자동 변환, on by default)**: every image of a
     spec / PCT / flat document is handed to NKEditor as a **1-bit
     300dpi Group-4 TIFF** (`normalize_g4`) - drawings, equations,
     tables and pictures alike. A TIFF that already is single-page
     1-bit G4 at 300dpi passes through byte for byte; anything else
     (PNG/JPEG/GIF/BMP/WMF/EMF, gray/color/uncompressed/LZW/G3 TIFFs,
     TIFFs without or with another dpi) is rebuilt: transparency on
     white; size = the docx display extent at 300dpi (clamped to the
     page box; source dpi or source pixels when there is no extent;
     within 3% only the dpi tag changes); line art is made 1-bit by
     `to_bilevel` on the darkest channel (light-colored lines stay
     black, a lower cutoff when downscaling keeps 1px lines); photos and
     gradients (mid-gray spread over many levels) are Floyd-Steinberg
     dithered. Each
     rebuilt image is listed in `.charset.docx` (source format,
     mode, compression, dpi, size -> new size). NKEditor itself stores
     the images uncompressed inside the .hlt body (the body as a whole
     is deflated), so a G4 tag is not visible in the .hlt.
   - `--no-image-convert` (GUI: uncheck 이미지 자동 변환) keeps images
     as they are, for domestic filings with color/gray figures: TIFF
     and JPEG pass through unchanged, other formats get the minimum
     re-encode (near-bilevel -> G4 TIFF, else JPEG q92). A PCT document
     converted this way gets a warning listing its non-bilevel images
     (PCT accepts black-and-white only).
   - **Shading (`to_bilevel`)**: flat mid-gray areas - table cell
     shading, gray box fills - become a clustered dot screen (6px cell =
     50 lpi at 300dpi) whose coverage follows the gray (up to 40%;
     lighter than 240, i.e. 5% shading, stays white; darker than 100
     stays solid black, as for white-on-dark cells). Text and lines are
     black when darker than the cutoff scaled to their local background,
     so text on a shaded cell keeps its weight with a thin clear rim. A
     plain threshold used to make light shading vanish and 25%+ shading a
     black block hiding the text. Tables get this too: EqRender saves
     them in gray and docx2hlt makes them 1-bit G4 (whatever the image
     option); the log says how many tables had shading.
   - 의견서 images are never normalized: they stay JPEG (`opnNNNNN.jpg`).
   - **Body compression**: header byte 0x17 says whether the .hlt body
     (from 0x108) is compressed (01) or stored (00); NKEditor writes either
     according to its own 압축 저장 option (`[SAVE] COMPRESS` in
     `C:\KipoNet\NKEditor\NKEditer.ini`), so one docx gave 0.5 MB on one
     PC and 7 MB on another with identical content. docx2hlt compresses a
     stored body itself (`compress_hlt`) right after the save, in NKEditor's
     layout: raw deflate with a **4 KB window** + CRC32 + uncompressed
     length (u32 LE each). Both details matter: with a 32 KB window or
     without the trailer NKEditor opens the file but silently loads only
     its first part. The stream is inflated back and checked before it
     replaces the file, and the review .rtf is exported from the
     compressed file (identical RTF to the stored original, verified).
   - An image Pillow cannot open (e.g. a bare SVG without Word's PNG
     fallback) is left out with a warning (it used to be written raw
     under a .jpg name).
   - **Centered paragraphs**: a paragraph that is centered in the docx -
     directly, through its style chain, as a paragraph holding only a
     display equation (`m:oMathPara`, which Word places by the
     equation's own justification), or as the picture of a table that is
     centered or too wide to stand beside the body paragraph's
     first-line indent - is centered in the .hlt. Neither XML carries
     this through the import: the domestic reader takes
     `<p align="center">` but not for the picture of a 【표 N】 item, and
     the application-body reader writes every body `<p>` with one fixed
     justified paragraph format whatever its attributes (they all came
     out indented and justified). So the saved .hlt is corrected
     (`center_hlt_paragraphs`): each line of such a paragraph gets the
     paragraph format of the centered title lines (【DESCRIPTION】,
     【발명의 설명】: centered, no first-line indent, same line spacing).
     The body layout this relies on - element records, text lines, the
     12-byte-per-line paragraph-format table, the 72-byte paragraph
     formats, the 8-byte-per-line paragraph-number table - is written
     down above that function. Only the 4-byte format id of the lines
     concerned is rewritten, in place; a body that is not laid out
     exactly like that is left untouched and reported, and so is a
     paragraph whose text is not the one the XML had under that number.
     Right alignment is not carried (the forms have no right-aligned
     paragraph format to borrow); cell paragraphs of a table that fell
     back to text are not centered. Checked by re-opening the corrected
     .hlt in NKEditor and exporting RTF - `\qc` on exactly those
     paragraphs - for English PCT and domestic documents (2026-12-11).
     Not yet run through 제출파일 변환.
2. `nkwin.py` launches `NKEditor.exe <that xml>`. NKEditor imports the
   PatentCAFDOC XML and builds the native structured document tree.
   The driver waits for the structure pane's `SysTreeView32` to
   populate (PID-scoped, dismisses recovery/file-not-found prompts).
3. It then triggers Save-As deterministically by posting
   `WM_COMMAND 0xE104` (ID_FILE_SAVE_AS) to the frame — no screen
   coordinates, so it survives remote-desktop occlusion and never needs
   input focus — and clicks the dialog's 저장 button (`BM_CLICK`).
   The default save type is already `*.HLT`, so NKEditor writes a real
   binary `.hlt` into the dialog's last-used folder (which can be
   another case's folder), and it is moved from there to the destination.
   On a busy machine the dialog can take well over 12 s to finish
   (the shell view first, the filename box seconds later); while a
   half-built one is up the driver waits (up to 60 s) instead of posting
   Save-As again. A second Save-As posted anyway stacks another dialog,
   which is cancelled - clicking 저장 on it too used to write a second
   copy (as `.HLT`, its default type) into its own last-used folder.
   After every NKEditor step, files carrying the run's random stem
   (`d2h` + 6 hex: `.hlt`, `.hbk`, `.rtf`) that landed anywhere but the
   result are deleted from the folders a Save-As dialog defaults to
   (Documents, Desktop, Downloads, `Data\Hlt`, the working and temp
   folders, any folder a dialog showed), and so is NKEditor's own
   `Temp\<time>_<stem>` import folder (the whole spec as `.hml`). The
   converter's own `%TEMP%\d2h_img*` / `d2h_xml*` work folders (staged
   TIFFs, the generated XML) are removed after each document.
   If the structured path fails, the conversion fails: it no longer
   falls back to the flat path below, which handed back a "일반 문서"
   `.hlt` for a spec. A flat `.hlt` of such a document needs an explicit
   `--kind=flat` (GUI: 문서 종류 → 일반 문서).

NKEditor 6.3 is not single-instance: every launch is a separate process
with its own window, even when the user already has NKEditor open. The
driver therefore starts its own editors on a hidden desktop
(`CreateDesktop("docx2hlt")` in the interactive window station; the
driving thread joins it with `SetThreadDesktop` while it works, because
`EnumWindows` only sees the calling thread's desktop). Nothing on that
desktop is ever shown and it has no taskbar, but the windows are real,
so the same message-driven automation works there. Whatever editor of
ours is still running afterwards is killed, since nobody could see or
close it. A hidden run that fails is retried once on the normal desktop
(minimized without activation, `SW_SHOWMINNOACTIVE`), where an
unexpected prompt can at least be seen; `NKEDITOR_VISIBLE=1` skips the
hidden desktop altogether. NKEditor starts KIPO's auto-updater itself
(`CheckUp.exe` -> `Update.exe` -> `Update2.exe` under `C:\KipoNet`), so
on the hidden desktop its "자동업데이트" prompt would wait for a click
nobody can give. Every wait loop therefore checks for a window of one of
those programs there; when one shows up, the updater (still at its
prompt, before copying anything) and our editor are killed, and the work
is redone on the normal desktop, where the editor starts the updater
again and the user can answer it. The rest of that run stays visible.
A windowless updater (`CheckUp.exe` still busy when our editor is done)
would outlive the run unseen, so the wait loops also record every process
our hidden editor starts, by parent PID and transitively (an orphan keeps
its dead parent's PID). When the run ends, whatever of that tree is still
alive and lives under `C:\KipoNet` is killed, and the tree is checked
again to confirm it is gone; a KIPO window an earlier, cut-short run left
on the hidden desktop is killed before the next hidden run starts. The
run summary says what was killed, and that an update is waiting when an
updater was among it (the right-click console then waits for Enter;
the GUI marks the row "KIPO 업데이트 있음"). The driver never sends anything to an editor
it did not start. If an editor
the user already had open shows the output `.hlt`, that window still
holds the pre-conversion document; the run says so at the end (and the
right-click wrapper waits for Enter), because saving there would
overwrite the new `.hlt`.

## How it works — flat (non-patent) path

The `.hlt` binary format is proprietary and interlinked, so instead of
synthesizing it, the converter drives the same engine NKEditor uses:

1. `docx2hlt.py` parses `word/document.xml` — paragraphs, runs,
   bold/italic/underline, and `<w:drawing>`/`<w:pict>` image anchors
   (resolved via `document.xml.rels` to `word/media/*`) — and emits a
   compact binary *job file*. Each embedded image is normalized to an
   uncompressed TIFF (Pillow) because the editor's save path embeds
   TIFF reliably but can't decode every PNG variant.
   Text is encoded as CP949; paragraphs longer than the editor's
   299-byte insert limit are split at character boundaries into
   soft-broken continuation lines.
2. `TerConv.exe` (x86, .NET Framework — no external deps) loads
   `hwplt32.dll`, creates a `Ter32Class` edit control on a pumping
   thread, then:
   - Pass 1 — `TerInsertLine` per text line (`\x15` = paragraph
     terminator). For each image paragraph it inserts an *empty*
     reserved line and records its index.
   - Pass 2 — `SetTerCursorPos` to each reserved line, then
     `TerInsertPictureFile` + `TerInsertObjectId` to drop the image's
     `0x5f` object marker there. Anchoring must happen after all text
     is in place: the marker binds to the moving append cursor, so if
     it were anchored mid-pass every later `TerInsertLine` would push
     it toward the end — the classic "all images pile up on the last
     page in reverse order" symptom.
   - post-pass: each image object gets a data index (`+0x4`), a staged
     `HLT%N.HIF` file under `%TEMP%` in `[u32 len][image bytes]` form
     (the save's `GetTempPath()+HLT%N.HIF` reader feeds it to
     `IG_load_mem`), and the pixel/display dimension fields that
     `IG_info_get` fails to fill — the save then embeds the image data
     into the `.hlt`. (`GetTempPath` is redirected to the per-job
     staging dir via the process `TMP`/`TEMP` env vars.)
   - Each line's paragraph spec (indent/alignment/spacing) is turned
     into a paragraph id via `TerCreateParaId` and passed to
     `TerInsertLine`. (`TerCreateParaId` writes `-1` into unused id
     slots; those are reset to 0 to match the default paragraph record —
     a `-1` in the style slot makes the line's text not paint.)
   - `SelectTerText` + `SetTerCharStyle` (bold/italic/underline/
     strike/sub/super), `SetTerPointSize`, `SetTerColor` per run
   - `SaveTerFile` → `.hlt`

## Job file format

```
u32 imgDirLen ; u8 imgDir[imgDirLen]   // dir for HLT%N.HIF staging
u32 lineCount
per line:
  u8 kind                            // 0=text, 1=image
  kind 0: u32 textLen ; u8 text[textLen]     // CP949
          u8  terminated                     // 1=paragraph end, 0=soft break
          u32 fmtCount ; per fmt: u32 colStart, u32 colEnd, u32 styleMask,
                                   i32 sizeHalfPt, u32 colorBGR
  kind 1: u32 pathLen ; u8 path[pathLen]     // utf8 source image path
          i32 dispW_pt ; i32 dispH_pt        // display size (points)
          i32 pxW ; i32 pxH                  // pixel size
  both:   u8 hasPara                        // 1 = para spec follows
          [ i32 leftIndent, i32 rightIndent, i32 firstIndent,   // twips
            u32 paraFlags,                  // alignment bits
            i32 spaceBefore, i32 spaceAfter, i32 spaceBetween ] // twips
```

styleMask: 1=bold, 2=italic, 4=underline, 8=strikethrough,
0x10=superscript, 0x20=subscript. Columns are CP949 byte offsets.
paraFlags alignment group (mutually exclusive): 1=center, 2=right,
0x400=justify, 0x800=left/default.

## Preserved

- Paragraphs, Korean/English text, tabs→spaces
- Bold, italic, underline, strikethrough (run-level + style level)
- **Subscript / superscript** (`w:vertAlign`) — TE char-style bits
- **Indentation** — left, first-line, and hanging (`w:ind`, twips)
- **Alignment** — center, right, justify (`w:jc`)
- **Paragraph spacing** — space before/after (`w:spacing`)
- Font size (`w:sz`, half-points → points) and text color (`w:color`);
  sizes resolve through `w:basedOn` style chains and `docDefaults`
- **Embedded images/drawings** (PNG, JPEG, TIFF, GIF, BMP — staged as
  1-bit 300dpi G4 TIFF, or as uncompressed TIFF in their own mode with
  `--no-image-convert`; anchored at their document position, embedded into the .hlt,
  rendered at the DOCX-specified display size via `TerSetPictSize`)
- Tables are flattened to plain paragraphs (cell images are kept)
- Long paragraphs (auto-split, render continuously)
- **Tracked changes** — the accepted (final) view is converted: insertions
  are kept; deleted text, images and equations (`w:del`, `w:moveFrom`)
  are dropped
- Hyperlink, field and content-control text is read once. Text-box text
  is read once, inline. `mc:AlternateContent` follows the OOXML rule:
  use a DrawingML Choice, otherwise the Fallback (e.g. the `w:t` behind a
  `w16se:symEx` emoji symbol such as →)

## Character set handling (미지원 문자)

KIPO's editor can only represent the glyph set published on
`patent.go.kr` (KS X 1001 Hangul + 특수문자 + ASCII — mirrored in
`kipo_chars.txt`, ~3,400 chars). Anything outside that set cannot
survive a CP949-encoded `.hlt`.

- Every text run is passed through `sanitize_text()` before encoding:
  unsupported chars are replaced by the closest supported substitute
  (`CHAR_SUBS` in `docx2hlt.py`: `‖`→`∥`, `≈`→`≒`, `—`→`―`, `•`→`·`,
  `°`→`˚`, `µ`→`μ`, circled numerals →`(N)`, zero-width chars dropped,
  …). Unmappable chars are dropped rather than silently becoming `?`.
- Tildes keep their height. NKEditor's 바탕체 draws `～` (U+FF5E) raised
  and `~` / `∼` at mid-height (checked on screen), so `˜`→`～` and
  `〜`→`∼`. `～` itself depends on the source font: when the run's East
  Asian font draws it at mid-height (`MID_TILDE_FONTS`: 맑은 고딕,
  함초롬, 한컴, Noto) it becomes `∼`; in 바탕, 굴림, 돋움, 궁서, HY and
  unlisted fonts it stays.
- Letters with a combining mark typed as text (`x` + U+0303, or a
  precomposed `ã` that stands alone) become one small inline G4 TIFF
  (`combining_clusters`, `combining_tiff`; option `--combining-tiff` /
  `--no-combining-tiff`, else `combining=` in gui.ini, default on).
  - Order: `render_objects` first has Word draw equations and tables
    (see `EqRender.exe`); the combining letters are drawn by Pillow
    afterwards, while `parse_docx` reads the paragraphs in document order.
    Letters inside equations and picture tables are already pixels.
  - Whole-mm canvas (the XML's he/wi are whole mm), 12 pt Times New Roman,
    baseline at the lower edge; bold, italic, sub- and superscript kept.
  - In a Latin word of 3+ letters an accent is spelling: Poincaré →
    Poincare. Off, or a glyph / mark kind that cannot be drawn: the bare
    letter stays.
  - No picture in 【발명의 명칭】 (letter kept, warning) or in a flat
    document (its images are not inline).
  - Report rows say `(그림)`. In the compare doc Word tracks only the
    deleted letter; `DocCmp.MarkCombiningPictures` marks the picture next
    to it as inserted. Cells of real tables are not compared.
- Whenever a substitution/drop happens, a review file
  `<name>.charset.docx` (a Word table: 코드포인트 | 원본 | 치환 | 문맥)
  is written next to the output. 문맥 is the original (pre-substitution)
  paragraph text around the char - about 18 chars each side, cut at
  spaces, with the char itself in red bold; it used to be the first 40
  chars of the char's run, which often did not contain it. A plain-text `<name>.charset.txt` is
  written only when the .docx cannot be; it used to be written every
  time as a second copy of the same report, and one left by an older
  version is removed.
  Conversion warnings (e.g. equation-render failure) appear at the top.
  Stale reports from earlier runs are removed when a conversion is
  clean.
- Equation images are unaffected (they're pixels, not text).

## Review artifacts (automatic)

Every conversion except a 의견서 (opinion, including one that fell back
to flat) additionally produces, next to the `.hlt`:

- `<name>.rtf` — the generated `.hlt` re-opened in NKEditor and saved
  as RTF. This is *what the editor actually ended up holding*.
- `<name>.compare.docx` — `Word.CompareDocuments(원본.docx, rtf)`:
  a tracked-changes document. Substituted/dropped characters and any
  formatting loss appear as revisions — replaces the manual
  "save as rtf → 문서 비교" step. Requires Word for the compare step
  only; the `.rtf` is always produced when the structured path ran.
  Tables the conversion turned into images (spec/PCT tables become TIFF)
  would otherwise vanish from the compare without a trace: Word's
  compare (table compare off) drops them, and with table compare on it
  puts the image inside the deleted table's first cell, untracked. So
  DocCmp copies each such source table back in after the nearest
  non-empty paragraph before it (e.g. 【표 1】) and deletes it with
  tracking on, and re-inserts the image paragraph(s) right after it as a
  tracked insertion (every picture-only paragraph in a row, up to the
  first paragraph with text: a long table is several pictures). The
  anchor is looked for as a whole paragraph first - a caption such as
  "Table 3" - and only then as part of one: the table used to land after
  an earlier sentence that mentions it ("... given by Table 3."). Word
  does not track the deletion of a table with merged cells: the copy was
  simply gone again, and every later table was then searched from a
  stale position ("anchor not found"). Such a table is now put back and
  its text struck out instead (the empty grid stays when the change is
  accepted); DocCmp prints a `NOTE` line for it. Tables that are still tables in the rtf (opinion
  tables) are left to Word's own compare. The anchor may differ only in
  its brackets (the PCT form's rtf writes 【표 1】 as [표 1], so the compare
  doc reads 【[표 1】]): DocCmp then takes the paragraph whose text without
  【】[] equals the anchor's. An anchor it still cannot find leaves the
  compare doc without that table; the run reports it separately ("검토
  파일은 만들어졌지만 비교 문서에 확인할 점이 있습니다"), not as a
  review-file failure.

The export opens a byte-identical copy of the `.hlt` under a short temp
path: NKEditor 6.3 (2026.10.22.01) crashes with heap corruption
(0xc0000374) while saving RTF when the opened `.hlt` path is long
(reproduced at 146+ CP949 bytes, e.g. a case folder's `Sent` path; never
at 44-136). If NKEditor still dies during the export, it is retried once. A
review-file failure never fails the conversion: the reasons are printed
at the end of the run, and with `--pause-on-review-error` (the
right-click wrapper passes it) the window waits for Enter instead of
closing on its own. (An exception in the review step - an `.rtf` still
locked by the editor - used to be caught by the structured path's
handler and sent the finished `.hlt` down the flat path, which
overwrote it; the review now runs outside that handler.) Both NKEditor
saves wait until the written file stops growing before closing the
editor, and the close loop answers the 'XML 변환' prompt for up to 30 s:
a large RTF export (an English PCT spec) was still being written when the editor
was closed, and the prompt came after the old 8 s loop had given up,
leaving the editor open with the file locked.

Imported text also carries:

- Word list labels (bullets and numbers from `numbering.xml`, e.g.
  "- ", "○ ", "2. ", "a) ") as text at the start of the paragraph, the
  way the filed .hlt files have them; Symbol/Wingdings bullets map to
  •/■/○ etc. (`BULLET_MAP`). Paragraph-number lists whose level text
  has brackets ("[%1]", "[00%1]" -> [0001]) are skipped - NKEditor
  numbers paragraphs itself.
- Embedded OLE objects (`w:object`, e.g. MathType equations) as their
  preview image, sized from the VML shape style; WMF/EMF previews are
  rasterized at 600 dpi (Pillow's default 72 dpi gives a 26x18 px blot).
  They used to be dropped without a trace.

A sub/superscript run that is also bold, italic or underlined loses the
bold/italic/underline (the script itself stays): 제출파일 변환 rejects
the combination with E-001/E-002 "문자 스타일 중 BOLD, Italic,
UnderLine과 아래첨자를 같이 사용 할 수 없습니다" (e.g. italic
N<sub>CSI-PORT</sub>). Each such run is listed in one warning.

While it runs, the console shows each step with a ticking elapsed time,
and the Word picture step counts the equations/tables done so far
("그림 변환 중: 수식 354/788, 표 0/3 (5분 12초 경과)"); a spec with
hundreds of equations takes minutes there and used to look hung.

Review workflow: open `.compare.docx` → accept what's fine, fix the
docx where a substitution is wrong → reconvert. The `.charset.docx`
table (when present) is the checklist of risky substitutions.

## Limitations

- Embedded images are re-rendered by the editor at a fixed internal
  resolution, so each takes ~2 MB of uncompressed data — output files
  are larger than hand-authored NKEditor files.
- Documents with very many distinct embedded images (roughly >120,
  e.g. specs that inline every equation as an image) may drop some —
  a render-resource ceiling inside `hwplt32.dll`. Ordinary specs with
  tens of drawing figures are unaffected.
- NKEditor may show a "possibly incorrectly-saved file" prompt on open;
  choosing 예/Yes opens the document normally.
- Table grid structure is not reproduced (cells become paragraphs).
- Typefaces/fonts, headers/footers, footnotes, page setup, margins,
  lists/numbering, and tab stops are not carried over.
- The structure pane is populated only for patent-sectioned docs via
  the structured path above; plain documents are still flat.
- The structured path drives the real NKEditor GUI (it must be
  installed and licensed); a headless/locked session may not let it
  open windows. Flat conversion needs no GUI.

## Rebuilding TerConv.exe

```
C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe /platform:x86 TerConv.cs
```

Must be 32-bit — `hwplt32.dll` is x86. The `Framework` (not
`Framework64`) compiler with `/platform:x86` produces the right PE.
