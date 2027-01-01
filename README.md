# NeOfficeViewer

[![Obsidian Community Plugin](https://img.shields.io/badge/Obsidian-Community%20Plugin-7C3AED?logo=obsidian&logoColor=white)](https://community.obsidian.md/plugins/ne-office-viewer)
[![GitHub Release](https://img.shields.io/github/v/release/jundev0001/NeOfficeViewer?color=2563EB)](https://github.com/jundev0001/NeOfficeViewer/releases)
[![Platforms](https://img.shields.io/badge/Platforms-Desktop%20%26%20Mobile-10B981)](#privacy--offline-architecture)
[![Offline](https://img.shields.io/badge/Privacy-100%25%20Offline-0EA5E9)](#privacy--offline-architecture)
[![License: MIT](https://img.shields.io/badge/License-MIT-F59E0B)](LICENSE)

[한국어 문서 (Korean README)](README.ko.md) · [Obsidian Community Directory](https://community.obsidian.md/plugins/ne-office-viewer) · [GitHub Releases](https://github.com/jundev0001/NeOfficeViewer/releases)

**NeOfficeViewer** opens 26 file types including Word, Excel, PowerPoint, OpenDocument (`.odt`, `.odp`, `.ods`), RTF, Hangul, and TIFF offline inside Obsidian on desktop and mobile. Search across documents in your vault with query operators, Shift+click the link icon to copy an embed, and jump straight back to any slide or cell range from your note.

[![Watch the NeOfficeViewer demo showing slide 2 and an embedded spreadsheet table inside an Obsidian note.](./docs/media/earthrise.webp)](https://github.com/jundev0001/NeOfficeViewer/raw/refs/heads/main/docs/media/earthrise.mp4)

[English demo · 20 seconds · 1080p 60fps MP4](https://github.com/jundev0001/NeOfficeViewer/raw/refs/heads/main/docs/media/earthrise.mp4) · [Earthrise files · ZIP](https://github.com/jundev0001/NeOfficeViewer/raw/refs/heads/main/docs/media/earthrise.zip)

Unzip the sample into one vault folder and run **Search across Office and Hangul documents** for `Earthrise`.

---

## Why NeOfficeViewer?

| Capability | NeOfficeViewer | Typical Office Viewer Plugins |
| --- | --- | --- |
| **Offline Privacy** | 100% local — zero network requests, zero cloud preview frames; pure-JS Brotli q11 + Base91 WASM compression (~4 MB / ~24% smaller `main.js`) | Often rely on Microsoft/Google online viewer iframes |
| **Desktop & Mobile** | Full support (`isDesktopOnly: false` — Windows, macOS, Linux, iOS, Android) in English, Korean, Japanese, and Simplified Chinese | Frequently desktop-only (Node.js / Electron APIs) |
| **Math Equations** | Native OMML & Hangul equation → LaTeX conversion with **one-click copy** | Broken, missing, or rasterized equations |
| **Legacy Media & Fonts** | Decodes **TIFF, EMF / EMF+ / EMZ, WMF / WMZ, DIB** + embedded `.odttf`/`.ttf`/`.otf` fonts & Symbol/Wingdings Unicode | Blank boxes, broken arrows/bullets, or missing images |
| **Large Spreadsheets** | 60fps virtualized grid (50,000+ rows), OOXML & `.ods` styles, per-column value filters, formulas, drag-resize, live Sum/Avg/Count | Browser freezes on large `.xlsx` / `.csv` files |
| **Korean Hangul** | Built-in offline `@rhwp/core` WebAssembly engine (`.hwp` & `.hwpx`) with zero-WASM IndexedDB cold-start page cache | Not supported |
| **Obsidian Integration** | Inline Reading View & Live Preview embeds, Ctrl/Cmd hover previews, warm IndexedDB search with query operators, per-document state memory, split-pane companion notes, clean Print/PDF | Standalone viewer only or auto-creates unwanted vault files |

---

## Supported Formats (26 Extensions across 5 Families)

| Family | Extensions | Highlights |
| --- | --- | --- |
| **Word** | `.docx`, `.docm`, `.dotx`, `.dotm`, `.doc`, **`.rtf`**, **`.odt`** | Paginated & continuous reading layouts, tracked changes toggle, collapsible `word/comments.xml` review comments panel with clickable anchor jump, inline TOC & outline sidebar, embedded `.odttf`/`.ttf`/`.otf` fonts, OMML math to LaTeX, OOXML charts & SmartArt SVG, IndexedDB `parsed_cache` fast reopen, zero-dependency offline `.odt` & `.rtf` support, legacy binary `.doc` parser |
| **PowerPoint** | `.pptx`, `.pptm`, `.ppsx`, `.potx`, `.potm`, `.ppt`, **`.odp`** | Instant open with lazy media transcoding, Slide Overview Grid (`Shift+G`), virtualized thumbnail rail (`t`), direct slide jump (`g`), `Ctrl+Wheel` & touch pinch-to-zoom, swipe navigation, Focus mode (`f`/`Esc`), Fullscreen presentation (`Shift+F`), offline `Copy PNG` slide export, speaker notes, embedded & cross-platform fonts, OMML math & charts, composite EMF/EMF+ vector rendering, zero-dependency offline `.odp` & legacy `.ppt` support |
| **Excel & Tables** | `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xls`, **`.ods`**, `.csv`, `.tsv` | 60fps virtualized grid (50,000+ rows), per-column unique-value filter popover, view-only column sort & live row filter, RFC 4180 filtered CSV & GFM Markdown copy, OOXML & `.ods` cell styles (fonts, fills, borders, theme colors), clickable external & `#Sheet!Cell` hyperlinks, drag-resizable/auto-fit columns, frozen panes, merged cells, formula bar, live Sum/Avg/Count selection stats, zero-dependency offline `.ods` & UTF-8 / EUC-KR (CP949) CSV decoding |
| **Hangul (한글)** | `.hwp`, `.hwpx` | Offline [`@rhwp/core`](https://github.com/edwardkim/rhwp) WebAssembly engine (pure-JS Brotli q11 + Base91 compressed WASM), IndexedDB `parsed_cache` zero-WASM cold-start Page View (SVG), Continuous Reading View (HTML) with image PNG copy & one-click table GFM Markdown copy, Hangul equation script to LaTeX, distribution & password-protected docs |
| **TIFF Images** | `.tif`, `.tiff` | Pure-JS `utif2` decoder, single-page and multi-page thumbnail rail, direct page jump, fit/zoom/rotate (`±90°`), horizontal & vertical flip, touch swipe & pinch-to-zoom, DPI/dimension metadata, PNG clipboard copy |

---

## Key Features

### Search your vault and embed results in notes

Embed specific slides, spreadsheet ranges, document sections, or pages directly inside your Markdown notes (Reading View & CodeMirror 6 Live Preview):

```markdown
![[presentation.pptx#slide=3]]
![[presentation.pptx#slide=2-5]]
![[data.xlsx#Sheet1!A1:F20]]
![[data.xlsx#Sheet1]]
![[report.docx#Overview]]
![[document.hwp#page=2]]
![[document.hwpx#page=1]]
![[scan.tiff#page=2]]
```

- **Cursor-aware Live Preview & Hover Page Preview**: Moving your cursor onto an embed line reveals raw `![[...]]` Markdown for editing; holding `Ctrl` / `Cmd` while hovering any internal Office or Hangul link pops up a live inline preview popover.
- **One-click location links & cited quote callouts**: Copy a deep link (`[[deck.pptx#slide=3]]`, or `Shift`-click for an `![[...]]` embed) or a formatted `> [!quote]` callout with source citation from any open Word, PowerPoint, Excel, Hangul, or TIFF document.
- **Warm IndexedDB power search & direct link insertion**: Launch **Search across Office and Hangul documents** from the Command Palette or ribbon icon. Incremental, main-thread-yielding indexing (`path + mtime + size`) runs in browser **IndexedDB** with a warm search index cache and **zero cache files written to your vault**. Filter with format chips or query operators (`"phrase"`, `-exclude`, `type:`, `ext:`, `path:`), jump straight to the matching slide, sheet, heading, or page, or insert `[[path#subpath]]` directly into your active note via the **Insert link** button or `Shift+Enter`.

In the viewer, hold **Shift** and click the link icon to copy an embed. Paste it into a note and move the cursor to the next line. Choose **Open at location** to return to the source.

### Persistent Cold-Start Cache, Document Memory & Clean Print/PDF
- **IndexedDB `parsed_cache` cold-start cache**: Persists parsed Word documents for fast reopen and pre-rendered Hangul page views for **zero-WASM cold-start** rendering without creating any files in your vault.
- **Per-document position, zoom & theme memory (`rememberDocumentState`)**: Automatically restores your last slide, sheet, page, zoom level, and per-document Smart Dark Mode preference when reopening a document.
- **Clean Print & Save as PDF**: Dedicated `@media print` rules hide viewer chrome and materialize virtualized Excel sheets and Hangul pages cleanly for print or Save-as-PDF output.
- **Accessible toolbar & keyboard shortcuts**: Keyboard-accessible toolbar overflow menu adapts to narrow panes, and pressing `?` opens the viewer keyboard shortcuts modal.

### Per-Format Power Tools & LaTeX Math Click-to-Copy
- **LaTeX math**: Converts OOXML OMML equations (`.docx`, `.pptx`) and Hangul equation scripts (`.hwp`, `.hwpx`) into clean `$...$` / `$$...$$` LaTeX. Click any rendered equation or equation chip to copy its LaTeX straight to your clipboard.
- **PowerPoint & ODP**: Browse all slides in the **Slide Overview Grid** (`Shift+G`), jump directly to any slide number (`g`), toggle the thumbnail rail (`t`), inspect speaker notes, copy the active slide as PNG offline (**Copy PNG**), enter distraction-free **Focus Mode** (`f`/`Esc`) or **Fullscreen** (`Shift+F`), swipe or pinch-to-zoom on touch screens, or enable **Smart Dark Mode** without inverting diagrams and photos.
- **Word, ODT & RTF**: Switch between paginated and continuous reading layouts, toggle **Tracked changes** markup, click review comments to jump straight to the commented text anchor, and navigate via the inline TOC and outline sidebar.
- **TIFF & Hangul**: Jump directly to any TIFF page, flip horizontally or vertically, rotate (`±90°`), and navigate via touch swipe & pinch-to-zoom; copy embedded images as PNG directly from Hangul continuous reading view.

### 60fps Virtualized Excel, ODS & CSV/TSV Grid
- Smoothly scrolls spreadsheets with 50,000+ rows while rendering only visible viewport cells, including zero-dependency offline `.ods` support.
- Preserves OOXML and `.ods` styles (fonts, colors, theme tints, fills, 4-side borders, alignment, text wrap), frozen panes, merged cells, and clickable `#Sheet!Cell` / external hyperlinks.
- Filter by column using the **per-column unique-value filter popover**, sort columns in-place (ascending / descending / original order), filter rows live without modifying the source file, inspect formulas in the formula bar, drag column edges to resize (or double-click to auto-fit), and view live **Count / Sum / Avg / Min / Max** stats.
- Copy selections as **GFM Markdown tables** or TSV, or copy the currently filtered rows as **RFC 4180 CSV** (**Copy filtered CSV**).
- Automatically detects **UTF-8** and **EUC-KR (CP949)** CSV/TSV encodings without garbled Korean characters.

### Legacy Media, Embedded Fonts & Active Content Sanitization
- Decodes embedded **TIFF**, **EMF / EMF+ / EMZ** (including composite EMF+ vector paths, transforms, gradients, and multi-image layouts), **WMF / WMZ**, **DIB / BMP**, and **SVG** assets completely offline.
- Loads embedded Word/PowerPoint fonts (`.odttf`, `.ttf`, `.otf`), ships offline cross-platform font aliases, and normalizes legacy **Symbol / Wingdings / Webdings / MT Extra** glyphs to standard Unicode.
- Strips **VBA macros** (`.docm`, `.dotm`, `.pptm`, `.potm`, `.xlsm`, `.xltm`), **ActiveX** controls, and **remote tracking pixels**; sanitizes all HTML/SVG with **DOMPurify** and shows a toolbar badge when active content is neutralized.
- Opens ECMA-376 Agile/Standard password-encrypted OOXML files and password-protected Hangul documents via a masked password modal.

### Strictly Opt-In Companion Summary Notes & Cited Quote Appending
- NeOfficeViewer **never** auto-creates `.md` files when you open or browse Office documents.
- Trigger explicitly from the viewer toolbar (`Shift`-click or run **Open companion note beside document** to open in a split pane), File Explorer context menu (**Create companion Markdown note** / **Export to Markdown**), or Command Palette.
- Append formatted `> [!quote]` callouts with source citations non-destructively to your companion note (**Append quote to companion note**) without overwriting existing notes.
- Companion notes include structured YAML frontmatter (`source`, `format`, `family`, `sections`, `equations`, `extracted`), navigable outline wikilinks (`[[deck.pptx#slide=1|Slide 1]]`), extracted content/tables, and `$...$` LaTeX equations. Re-running opens the existing note without overwriting your edits.

### Resilient Extension Registration
- Toggle individual format families (`Word`, `PowerPoint`, `Excel`, `CSV/TSV`, `Hangul`, `TIFF`) in Settings.
- Each extension registers independently so if another plugin already owns `.csv` or `.tif`, NeOfficeViewer still activates cleanly for all remaining extensions.

---

## Installation

### From Obsidian Community Plugins (Recommended)
1. Open **Settings → Community plugins** in Obsidian.
2. Select **Browse** and search for **NeOfficeViewer** (or open directly via the [Obsidian Community Directory](https://community.obsidian.md/plugins/ne-office-viewer)).
3. Click **Install**, then **Enable**.

### Manual Installation
1. Download `main.js`, `manifest.json`, and `styles.css` from the latest [GitHub Release](https://github.com/jundev0001/NeOfficeViewer/releases).
2. Create the folder `<your-vault>/.obsidian/plugins/ne-office-viewer/`.
3. Copy `main.js`, `manifest.json`, and `styles.css` into that folder.
4. Reload Obsidian and enable **NeOfficeViewer** under **Settings → Community plugins**.

---

## Privacy & Offline Architecture
- **Zero network requests**: All parsing, decryption, media transcoding, WebAssembly execution, and search indexing run 100% locally on your device.
- **Smaller offline bundle**: Pure-JS **Brotli q11 + Base91** compression packs the embedded Hangul WebAssembly binary ~4 MB (~24%) smaller in `main.js` while keeping the plugin 100% offline with zero network calls.
- **Verified builds**: Release assets (`main.js`, `manifest.json`, `styles.css`) are reproducibly built via GitHub Actions with GitHub build provenance attestations.
- **Cross-platform (`isDesktopOnly: false`)**: Built strictly on Web standards and the official Obsidian API with zero Node.js or Electron runtime imports — works on Windows, macOS, Linux, iOS, and Android.
- **4-language localized UI**: Automatically adapts to **English**, **Korean (한국어)**, **Japanese (日本語)**, and **Simplified Chinese (简体中文)** via Obsidian's language setting.

## Development

```bash
npm ci
npm run check   # typecheck + eslint (--max-warnings 0) + vitest + production build
```

See [CONTRIBUTING.md](CONTRIBUTING.md) for architecture notes, offline & Obsidian Scorecard guidelines, and PR checklists.

## License & Third-Party Credits

Licensed under the [MIT License](LICENSE).

### Acknowledgements
Special thanks to [Edward Kim](https://github.com/edwardkim) and the contributors of [**rhwp**](https://github.com/edwardkim/rhwp) (`@rhwp/core`, MIT License) for building the fast, open-source Rust/WebAssembly Hangul (`.hwp` / `.hwpx`) engine that makes offline Hangul viewing possible in NeOfficeViewer.

NeOfficeViewer also bundles several other open-source libraries (including `docx-preview`, `@aiden0z/pptx-renderer`, `@file-viewer/ppt`, `@e965/xlsx`, `utif2`, `rtf.js`, `fflate`, `brotli`, `cfb`, `jszip`, and `dompurify`). See [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) for complete license notices and attribution.

[Earthrise](https://science.nasa.gov/resource/apollo-8s-iconic-earthrise/) was photographed by Bill Anders for NASA.

Demo toolbar icons · [Lucide](https://github.com/lucide-icons/lucide) ([license](./docs/media/lucide-license.txt))
