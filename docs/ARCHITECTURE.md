# NeOfficeViewer Architecture

NeOfficeViewer is a cross-platform (`isDesktopOnly: false`) offline Obsidian plugin for viewing Word, PowerPoint, Excel, Hangul (HWP/HWPX), and TIFF files with LaTeX math extraction, subpath embeds, and full-text search.

## Core Design Principles

1. **Zero Node.js / Electron Runtime Imports**: All code under `src/` targets Web standards (`Uint8Array`, `DataView`, `TextDecoder`, `DecompressionStream`, `IndexedDB`) plus the official Obsidian API (`Vault.readBinary`, `normalizePath`, `app.openWithDefaultApp`, `FileView`). This guarantees identical behavior across desktop (macOS, Windows, Linux) and mobile (iOS, Android).
2. **Original Paper Colors by Default + Opt-In Smart Dark Mode**: Document surfaces render inside `.ne-office-paper` with white paper (`#ffffff`) and dark ink (`#111111`) regardless of Obsidian's theme. Toggling Smart Dark Mode adds `.ne-office-smart-dark` on the viewport container, applying `filter: invert(0.92) hue-rotate(180deg)` to `.ne-office-paper` while counter-inverting `img`, `canvas`, `.ne-preserve-color`, and `svg.ne-chart`.
3. **Vault Hygiene**: Parsed document caches and full-text search indices live strictly in browser IndexedDB (`NeOfficeCacheStore`), scoped by vault ID (`app.appId`). No cache directories or hidden files are written inside the user's vault. Companion Markdown notes are created only on explicit user action.
4. **Defense-in-Depth Sanitization**: All HTML and SVG produced by format parsers must pass through DOMPurify before DOM attachment. ActiveX controls, VBA macros, and remote tracking URLs are stripped and reported via `SanitizationReport`.
5. **Reproducible Inline WASM Delivery**: `esbuild.config.mjs` reads `node_modules/@rhwp/core/rhwp_bg.wasm`, gzip-compresses it at level 9 with Unix OS header pinning (`gzip[9] = 3`), and injects `__RHWP_WASM_GZIP__` (base64) and `__RHWP_WASM_SHA256__` (SHA-256 hex) at build time. Runtime code decompresses the WASM payload via `DecompressionStream("gzip")` (or `fflate.gunzipSync` fallback).

## Module Boundaries & Ownership

| Layer | Path | Responsibility |
| --- | --- | --- |
| Contracts | `src/contracts/types.ts` | Format registry types (22 extensions across 5 families), `FormatRendererAdapter`, `FormatRenderSession`, `SanitizationReport`, `EmbedSubpathTarget`, `parseEmbedSubpath`, `formatLocationLink`, custom error hierarchy |
| Localization | `src/i18n/index.ts` | Korean (`ko`) and English (`en`) UI copy resolved via `getLanguage()` with safe fallback |
| Storage | `src/storage/indexeddb-cache.ts` | Vault-scoped IndexedDB (`parsed_cache` with LRU + byte-budget eviction, `search_index` with tokenized BM25-lite ranking) plus in-memory fallback for JSDOM/restricted environments |
| UI Chrome | `src/ui/toolbar.ts`, `src/ui/password-modal.ts` | Reusable viewer toolbar (format/sanitization badges, layout toggle, zoom, search bar, smart dark mode, export/default-app actions) and masked password prompt modal |
| Settings | `src/settings.ts` | Persisted preferences (`defaultThemeMode`, `defaultWordLayout`, per-family extension toggles, math click-copy, background indexing, companion note folder) and `PluginSettingTab` |
| Adapter Registry | `src/registry/adapter-registry.ts` | Pluggable registry decoupling `NeOfficeFileView` from concrete format renderers |
| Plugin Entry | `src/main.ts` | `NeOfficeViewerPlugin` lifecycle, `NeOfficeFileView` (`FileView`), extension registration, subpath navigation (`setEphemeralState`), and command wiring |
| Stylesheets | `styles/base.css` (+ optional `styles/word.css`, `styles/ppt.css`, `styles/excel.css`, `styles/hwp-tiff.css`) | Concatenated into root `styles.css` during build |

## Format Adapter Integration Contract (Waves 2–4)

Parallel format workers implement `FormatRendererAdapter` from `src/contracts/types.ts` and register their adapter in `AdapterRegistry` without modifying `NeOfficeFileView` internals:

- **Shared Security / Math / OOXML Utilities (Wave 2)**:
  - `src/security/` (OOXML/OLE2 macro stripping, DOMPurify HTML/SVG sanitization, tracking pixel blocker)
  - `src/math/` (OMML / HWP equation to LaTeX conversion and click-to-copy overlay)
- **Word Adapter (`word`)**: `docx`, `docm`, `dotx`, `dotm`, `doc` (`styles/word.css`)
- **PowerPoint Adapter (`ppt`)**: `pptx`, `pptm`, `ppsx`, `potx`, `potm`, `ppt` (`styles/ppt.css`)
- **Excel Adapter (`excel`)**: `xlsx`, `xlsm`, `xltx`, `xltm`, `xls`, `csv`, `tsv` (`styles/excel.css`)
- **Hangul Adapter (`hwp`)**: `hwp`, `hwpx` using `__RHWP_WASM_GZIP__` (`styles/hwp-tiff.css`)
- **TIFF Adapter (`tiff`)**: `tif`, `tiff` using `utif2` (`styles/hwp-tiff.css`)
- **Embeds, Companion Notes & Vault Search (Wave 4)**:
  - Consumes `parseEmbedSubpath`, `formatLocationLink`, `NeOfficeCacheStore.querySearchIndex`, and `FormatRendererAdapter.extractIndexData` / `renderEmbed`.

## Subpath Addressing Standard

All internal links, embeds (`![[file.pptx#slide=3]]`), and search jump targets share `EmbedSubpathTarget`:

- Slides: `#slide=3` (`kind: "slide"`), `#slide=2-5` (`kind: "slide-range"`)
- Spreadsheets: `#Sheet1` (`kind: "sheet"`), `#Sheet1!A1:F20` (`kind: "sheet-range"`)
- Pages: `#page=2` (`kind: "page"`)
- Headings / sections: `#heading-slug` (`kind: "heading"`)
