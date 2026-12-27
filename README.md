# NeOfficeViewer

[![Obsidian Community Plugin](https://img.shields.io/badge/Obsidian-Community%20Plugin-7C3AED?logo=obsidian&logoColor=white)](https://community.obsidian.md/plugins/ne-office-viewer)
[![GitHub Release](https://img.shields.io/github/v/release/jundev0001/NeOfficeViewer?color=2563EB)](https://github.com/jundev0001/NeOfficeViewer/releases)
[![Platforms](https://img.shields.io/badge/Platforms-Desktop%20%26%20Mobile-10B981)](#privacy--offline-architecture)
[![Offline](https://img.shields.io/badge/Privacy-100%25%20Offline-0EA5E9)](#privacy--offline-architecture)
[![License: MIT](https://img.shields.io/badge/License-MIT-F59E0B)](LICENSE)

[한국어 문서 (Korean README)](README.ko.md) · [Obsidian Community Directory](https://community.obsidian.md/plugins/ne-office-viewer) · [GitHub Releases](https://github.com/jundev0001/NeOfficeViewer/releases)

**Bring the exact slide, spreadsheet range or page into your Obsidian note.** Search the files in your vault, embed what you need and jump back to the source. NeOfficeViewer works offline on desktop and mobile.

[![Search for Solar Tide, embed slide 2 alongside a ticket table and reopen the original slide](./docs/media/overview.webp)](https://github.com/jundev0001/NeOfficeViewer/raw/refs/heads/main/docs/media/NeOfficeViewer.mp4)

[English demo · 26 seconds · 1080p MP4](https://github.com/jundev0001/NeOfficeViewer/raw/refs/heads/main/docs/media/NeOfficeViewer.mp4) · [Sample vault files · ZIP](https://github.com/jundev0001/NeOfficeViewer/raw/refs/heads/main/docs/media/Festival.zip)

To follow along, extract the sample files into the same folder in your vault. Open `Festival brief.md` and search for `Solar Tide` using **Search across Office and Hangul documents**.

---

## Why NeOfficeViewer?

| Capability | NeOfficeViewer | Typical Office Viewer Plugins |
| --- | --- | --- |
| **Offline Privacy** | 100% local — zero network requests, zero cloud preview frames | Often rely on Microsoft/Google online viewer iframes |
| **Desktop & Mobile** | Full support (`isDesktopOnly: false` — Windows, macOS, Linux, iOS, Android) | Frequently desktop-only (Node.js / Electron APIs) |
| **Math Equations** | Native OMML & Hangul equation → LaTeX conversion with **one-click copy** | Broken, missing, or rasterized equations |
| **Legacy Media & Fonts** | Decodes **TIFF, EMF / EMF+ / EMZ, WMF / WMZ, DIB** + embedded `.odttf`/`.ttf`/`.otf` fonts & Symbol/Wingdings Unicode | Blank boxes, broken arrows/bullets, or missing images |
| **Large Spreadsheets** | 60fps virtualized grid (50,000+ rows), OOXML styles, formulas, drag-resize, live Sum/Avg/Count | Browser freezes on large `.xlsx` / `.csv` files |
| **Korean Hangul** | Built-in offline `@rhwp/core` WebAssembly engine (`.hwp` & `.hwpx`) | Not supported |
| **Obsidian Integration** | Inline Reading View & Live Preview embeds, Ctrl/Cmd hover page previews, one-click location links & cited quote callouts, IndexedDB vault-wide search, strictly opt-in companion notes | Standalone viewer only or auto-creates unwanted vault files |

---

## Supported Formats (22 Extensions across 5 Families)

| Family | Extensions | Highlights |
| --- | --- | --- |
| **Word** | `.docx`, `.docm`, `.dotx`, `.dotm`, `.doc` | Paginated & continuous reading layouts, collapsible `word/comments.xml` review comments panel, embedded `.odttf`/`.ttf`/`.otf` fonts, outline sidebar, OMML math to LaTeX, OOXML charts & SmartArt SVG, legacy binary `.doc` parser with RTF fallback |
| **PowerPoint** | `.pptx`, `.pptm`, `.ppsx`, `.potx`, `.potm`, `.ppt` | Instant open with lazy media transcoding, virtualized thumbnail rail (`t`), direct slide jump (`g`), `Ctrl+Wheel` & touch pinch-to-zoom, swipe navigation, Focus mode (`f`/`Esc`), Fullscreen presentation (`Shift+F`), offline `Copy PNG` slide export, embedded & cross-platform fonts, OMML math & charts, composite EMF/EMF+ vector rendering, legacy `.ppt` support |
| **Excel & Tables** | `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xls`, `.csv`, `.tsv` | 60fps virtualized grid (50,000+ rows), view-only column sort & live row filter, OOXML cell styles (fonts, fills, borders, theme colors), clickable external & `#Sheet!Cell` hyperlinks, drag-resizable/auto-fit columns, frozen panes, merged cells, formula bar, live Sum/Avg/Count selection stats, UTF-8 / EUC-KR (CP949) CSV decoding |
| **Hangul (한글)** | `.hwp`, `.hwpx` | Offline [`@rhwp/core`](https://github.com/edwardkim/rhwp) WebAssembly engine (inlined gzip WASM), Page View (SVG) & Continuous Reading View (HTML), one-click table GFM Markdown copy, Hangul equation script to LaTeX, distribution & password-protected docs |
| **TIFF Images** | `.tif`, `.tiff` | Pure-JS `utif2` decoder, single-page and multi-page thumbnail rail, fit/zoom/rotate (`±90°`), DPI/dimension metadata, PNG clipboard copy |

---

## Key Features

### Search your vault and embed results in notes
![Find the film in both the deck and the spreadsheet, then open the matching slide](./docs/media/search.webp)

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
- **Vault-wide IndexedDB search**: Launch **Search across Office and Hangul documents** from the Command Palette or ribbon icon. Incremental, main-thread-yielding indexing (`path + mtime + size`) runs in browser **IndexedDB** with **zero cache files written to your vault**, jumping straight to the matching slide, sheet, heading, or page.

In the viewer, hold **Shift** and click the link icon to copy an embed. Paste it into a note and move the cursor to the next line. Choose **Open at location** to return to the source.

![Paste a slide embed below the ticket table and jump back to slide 2](./docs/media/notes.webp)

### PowerPoint, LaTeX Math Click-to-Copy & Focus Mode
- Converts OOXML OMML equations (`.docx`, `.pptx`) and Hangul equation scripts (`.hwp`, `.hwpx`) into clean `$...$` / `$$...$$` LaTeX.
- Click any rendered equation or equation chip to copy its LaTeX straight to your clipboard.
- Jump directly to any slide number (`g`), toggle the thumbnail rail (`t`), open speaker notes, copy the active slide as PNG offline (**Copy PNG**), enter distraction-free **Focus Mode** (`f`/`Esc`) or **Fullscreen** (`Shift+F`), swipe or pinch-to-zoom on touch screens, or enable **Smart Dark Mode** without inverting diagrams and photos.

![Select slide 2 and view the screening schedule in Focus mode](./docs/media/slides.webp)

### 60fps Virtualized Excel & CSV/TSV Grid
- Smoothly scrolls spreadsheets with 50,000+ rows while rendering only visible viewport cells.
- Preserves OOXML styles (fonts, colors, theme tints, fills, 4-side borders, alignment, text wrap), frozen panes, merged cells, and clickable `#Sheet!Cell` / external hyperlinks.
- Sort columns in-place (ascending / descending / original order) and filter rows live without modifying the source file, inspect formulas in the formula bar, drag column edges to resize (or double-click to auto-fit), view live **Count / Sum / Avg / Min / Max** stats, and copy selections as **GFM Markdown tables** or TSV.
- Automatically detects **UTF-8** and **EUC-KR (CP949)** CSV/TSV encodings without garbled Korean characters.

![Select three cells to see the sum and average in the Excel status bar](./docs/media/seats.webp)

### Legacy Media, Embedded Fonts & Active Content Sanitization
- Decodes embedded **TIFF**, **EMF / EMF+ / EMZ** (including composite EMF+ vector paths, transforms, gradients, and multi-image layouts), **WMF / WMZ**, **DIB / BMP**, and **SVG** assets completely offline.
- Loads embedded Word/PowerPoint fonts (`.odttf`, `.ttf`, `.otf`), ships offline cross-platform font aliases, and normalizes legacy **Symbol / Wingdings / Webdings / MT Extra** glyphs to standard Unicode.
- Strips **VBA macros** (`.docm`, `.dotm`, `.pptm`, `.potm`, `.xlsm`, `.xltm`), **ActiveX** controls, and **remote tracking pixels**; sanitizes all HTML/SVG with **DOMPurify** and shows a toolbar badge when active content is neutralized.
- Opens ECMA-376 Agile/Standard password-encrypted OOXML files and password-protected Hangul documents via a masked password modal.

### Strictly Opt-In Companion Summary Notes & Markdown Export
- NeOfficeViewer **never** auto-creates `.md` files when you open or browse Office documents.
- Trigger explicitly from the viewer toolbar, File Explorer context menu (**Create companion Markdown note** / **Export to Markdown**), or Command Palette.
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
- **Verified builds**: Release assets (`main.js`, `manifest.json`, `styles.css`) are reproducibly built via GitHub Actions with GitHub build provenance attestations.
- **Cross-platform (`isDesktopOnly: false`)**: Built strictly on Web standards and the official Obsidian API with zero Node.js or Electron runtime imports — works on Windows, macOS, Linux, iOS, and Android.
- **Localized UI**: Automatically adapts to English and Korean via Obsidian's language setting.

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

NeOfficeViewer also bundles several other open-source libraries (including `docx-preview`, `@aiden0z/pptx-renderer`, `@file-viewer/ppt`, `@e965/xlsx`, `utif2`, `rtf.js`, `fflate`, `cfb`, `jszip`, and `dompurify`). See [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) for complete license notices and attribution.
