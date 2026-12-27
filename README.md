# NeOfficeViewer

[한국어 문서 (Korean README)](README.ko.md)

**NeOfficeViewer** is a cross-platform (`isDesktopOnly: false`), 100% offline Obsidian plugin for viewing **Microsoft Word**, **PowerPoint**, **Excel / CSV / TSV**, **Korean Hangul (HWP / HWPX)**, and **multi-page TIFF** files directly inside your vault — complete with LaTeX math click-to-copy, inline Markdown embeds (Reading View & Live Preview), opt-in companion Markdown notes, and IndexedDB-backed vault-wide full-text search.

## Supported Formats (22 Extensions across 5 Families)

| Family | Extensions | Highlights |
| --- | --- | --- |
| **Word** | `.docx`, `.docm`, `.dotx`, `.dotm`, `.doc` | Paginated & continuous reading layouts, embedded `.odttf`/`.ttf`/`.otf` fonts, outline sidebar, OMML math to LaTeX, OOXML charts & SmartArt SVG, legacy binary `.doc` parser with RTF fallback |
| **PowerPoint** | `.pptx`, `.pptm`, `.ppsx`, `.potx`, `.potm`, `.ppt` | Instant open with lazy media transcoding, virtualized thumbnail rail (`t`), direct slide jump (`g`), `Ctrl+Wheel` zoom, Focus mode (`f`/`Esc`), embedded & cross-platform fonts, OMML math & charts, composite EMF/EMF+ vector rendering, legacy `.ppt` support |
| **Excel & Tables** | `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xls`, `.csv`, `.tsv` | 60fps virtualized grid (50,000+ rows), OOXML cell styles (fonts, fills, borders, theme colors), clickable external & `#Sheet!Cell` hyperlinks, drag-resizable/auto-fit columns, frozen panes, merged cells, formula bar, live Sum/Avg/Count selection stats, UTF-8 / EUC-KR (CP949) CSV decoding |
| **Hangul (한글)** | `.hwp`, `.hwpx` | Offline [`@rhwp/core`](https://github.com/edwardkim/rhwp) WebAssembly engine (inlined gzip WASM), Page View (SVG) & Continuous Reading View (HTML), Hangul equation script to LaTeX, distribution & password-protected docs |
| **TIFF Images** | `.tif`, `.tiff` | Pure-JS `utif2` decoder, single-page and multi-page thumbnail rail, fit/zoom/rotate (`±90°`), DPI/dimension metadata, PNG clipboard copy |

## Key Features

### LaTeX Math Extraction & Click-to-Copy
- Converts OOXML OMML equations (`.docx`, `.pptx`) and Hangul equation scripts (`.hwp`, `.hwpx`) into clean `$...$` / `$$...$$` LaTeX.
- Click any rendered equation or equation chip to copy its LaTeX source straight to the clipboard for pasting into Obsidian notes.

### Legacy Media, Fonts & Active Content Sanitization
- Decodes embedded **TIFF**, **EMF / EMF+ / EMZ** (including composite EMF+ vector graphics, transforms, gradients, and multi-image layouts), **WMF / WMZ**, **DIB / BMP**, and **SVG** assets completely offline.
- Extracts embedded Word/PowerPoint fonts (`.odttf`, `.ttf`, `.otf`), ships offline cross-platform font aliases, and normalizes legacy **Symbol / Wingdings / Webdings / MT Extra** glyphs to standard Unicode.
- Strips **VBA macros** (`.docm`, `.dotm`, `.pptm`, `.potm`, `.xlsm`, `.xltm`), **ActiveX** controls, and **remote tracking pixels**; sanitizes rendered HTML and SVG with **DOMPurify** and displays a toolbar sanitization badge whenever active content was neutralized.
- Supports ECMA-376 Agile/Standard password-encrypted OOXML files and password-protected Hangul documents via a masked password prompt.

### Original Paper Colors + Opt-In Smart Dark Mode
- Renders documents with authentic white paper and original colors by default so charts, highlights, and typography stay true to the source file.
- Toggle **Smart dark mode** per view (or set as default in settings) to comfortably invert document paper while preserving photos, canvases, and SVG charts.

### Inline Markdown Embeds (Reading View & Live Preview)
Embed specific slides, spreadsheet ranges, document sections, or pages directly inside your Markdown notes:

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

- **Sensible defaults**: Omitting `#subpath` displays slide 1, page 1, or the first worksheet automatically.
- **Lazy hydration**: Reading View and Live Preview embeds hydrate via `IntersectionObserver`, keeping notes with many embeds responsive.
- **Cursor-aware Live Preview (CodeMirror 6)**: Moving the cursor onto an embed line reveals the raw `![[...]]` Markdown for effortless editing; moving away restores the inline preview.
- **Deep-linking**: Every embed card includes a compact header bar with filename, subpath badge, and an **Open at location** button that opens the document directly at that slide, sheet, heading, or page.

### Strictly Opt-In Companion Summary Notes & Markdown Export
- NeOfficeViewer **never** auto-creates `.md` files when you open or browse Office documents.
- Trigger explicitly from the viewer toolbar, File Explorer context menu (**Create companion Markdown note** / **Export to Markdown**), or Command Palette.
- Companion notes include clean YAML frontmatter (`source`, `format`, `extracted`), navigable outline wikilinks (`[[deck.pptx#slide=1|Slide 1]]`), extracted content/tables, and `$...$` LaTeX equations.
- Re-running **Create companion Markdown note** opens the existing note instead of silently overwriting your edits.

### Vault-Wide IndexedDB Full-Text Search
- Launch **Search across Office and Hangul documents** from the Command Palette or the left ribbon icon.
- Incremental background indexing keys each document by `path + mtime + size` inside browser **IndexedDB** — **zero cache or index files are written to your vault**.
- Automatically skips unchanged files and encrypted files cleanly, supports English and Korean search terms, and jumps straight to the matching slide, worksheet, heading, or page.

### Resilient Extension Registration
- Toggle individual format families (`Word`, `PowerPoint`, `Excel`, `CSV/TSV`, `Hangul`, `TIFF`) in Settings.
- Each extension registers independently so if another Obsidian plugin already owns `.csv` or `.tif`, NeOfficeViewer still activates cleanly for all remaining extensions.

## Installation

### From Obsidian Community Plugins (Recommended)
1. Open **Settings → Community plugins** in Obsidian.
2. Select **Browse** and search for **NeOfficeViewer**.
3. Click **Install**, then **Enable**.

### Manual Installation
1. Download `main.js`, `manifest.json`, and `styles.css` from the latest [GitHub Release](https://github.com/jundev0001/NeOfficeViewer/releases).
2. Create the folder `<your-vault>/.obsidian/plugins/ne-office-viewer/`.
3. Copy `main.js`, `manifest.json`, and `styles.css` into that folder.
4. Reload Obsidian and enable **NeOfficeViewer** under **Settings → Community plugins**.

## Privacy & Offline Architecture
- **Zero network requests**: All parsing, decryption, media transcoding, WebAssembly execution, and search indexing run locally on your device.
- **Cross-platform (`isDesktopOnly: false`)**: Built strictly on Web standards and the official Obsidian API with zero Node.js or Electron runtime imports — works on Windows, macOS, Linux, iOS, and Android.
- **Localized UI**: Automatically adapts to English and Korean via Obsidian's language setting.

## Development

```bash
npm ci
npm run check   # typecheck + eslint (--max-warnings 0) + vitest + production build
```

## License & Third-Party Credits

Licensed under the [MIT License](LICENSE).

### Acknowledgements
Special thanks to [Edward Kim](https://github.com/edwardkim) and the contributors of [**rhwp**](https://github.com/edwardkim/rhwp) (`@rhwp/core`, MIT License) for building the fast, open-source Rust/WebAssembly Hangul (`.hwp` / `.hwpx`) engine that makes offline Hangul viewing possible in NeOfficeViewer.

NeOfficeViewer also bundles several other open-source libraries (including `docx-preview`, `@aiden0z/pptx-renderer`, `@file-viewer/ppt`, `@e965/xlsx`, `utif2`, `rtf.js`, `fflate`, `cfb`, `jszip`, and `dompurify`). See [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) for complete license notices and attribution.
