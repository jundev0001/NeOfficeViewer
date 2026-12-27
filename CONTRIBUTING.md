# Contributing to NeOfficeViewer

Thank you for your interest in contributing to **NeOfficeViewer**! This guide outlines how to set up your local environment, follow the plugin's offline and Obsidian Scorecard invariants, and submit clean pull requests.

## Local Development

### Prerequisites
- **Node.js 22+** and **npm**

### Setup & Verification
```bash
npm ci
npm run dev     # Watch build (writes main.js & styles.css)
npm run check   # typecheck + eslint (--max-warnings 0) + vitest + production build
```

All pull requests must pass `npm run check` with zero TypeScript errors, zero ESLint warnings, and 100% passing Vitest suites.

## Architecture Overview

| Directory | Responsibility |
| --- | --- |
| `src/contracts/` | Core types, format families, subpath parsing, error classes |
| `src/core/` | Offline OOXML preprocessing, encryption, math (OMML/Hangul → LaTeX), media (TIFF/EMF/EMF+/WMF/DIB), legacy `.doc`, OOXML charts |
| `src/formats/` | Format adapters (`word`, `ppt`, `excel`, `hwp`, `tiff`) implementing `FormatRendererAdapter` & `FormatRenderSession` |
| `src/embeds/` | Reading View (`MarkdownPostProcessor`), CodeMirror 6 Live Preview widgets, Ctrl/Cmd Hover Page Preview |
| `src/search/` | Incremental IndexedDB vault-wide search indexer and modal |
| `src/companion/` | Strictly opt-in companion Markdown note generator & cited quote callouts |
| `src/ui/` | Shared toolbar (with responsive mobile overflow menu) and password modal |
| `styles/` | Modular CSS files bundled into `styles.css` by `esbuild.config.mjs` |

## Non-Negotiable Plugin & Scorecard Rules

NeOfficeViewer targets **100% offline execution**, **cross-platform support (`isDesktopOnly: false`)**, and a clean **Obsidian Community Plugin Scorecard**:

1. **Zero network requests**: Never add `fetch()`, `XMLHttpRequest`, remote `<script>`, or external iframe viewers. All parsing, rendering, transcoding, and indexing must stay 100% local.
2. **Zero Node.js / Electron imports**: Do not import `fs`, `path`, `os`, `crypto`, `child_process`, or `electron` in runtime code (`src/`). Stick strictly to Web standards and the official `obsidian` API.
3. **Obsidian DOM & style hygiene**:
   - Use Obsidian DOM helpers (`createEl`, `createDiv`, `createSpan`, `createFragment`, or `src/utils/dom.ts` wrappers) rather than raw `document.createElement` / `createDocumentFragment`.
   - Avoid direct `el.style.<prop> = ...` static assignments (`obsidianmd/no-static-styles-assignment`); use CSS classes or `setCssProps` / `style.setProperty`.
   - Avoid regex lookbehinds (`(?<=...)` / `(?<!...)`) for iOS < 16.4 WebKit compatibility.
   - Avoid `eval()`, `new Function()`, and `createElement("script")`.
4. **CSS compatibility**:
   - Never use `!important`, `:has()`, `text-decoration-line`, multi-value `text-decoration`, or unknown element selectors such as `mjx-container` (use `.MathJax`).
5. **Strictly opt-in vault writes**: Never write `.md` or cache files into the user's vault automatically while viewing or indexing documents. Use IndexedDB for caching and search indexing.
6. **Automated enforcement**: `tests/integration-and-bundle.test.ts` audits the production `main.js` and `styles.css` build on every CI run to prevent regressions in any of the rules above.

## Pull Request Checklist

- [ ] Branch from `main` with a descriptive name (e.g. `feat/...` or `fix/...`).
- [ ] Add focused unit or regression tests under `tests/`.
- [ ] Run `npm run check` locally and verify zero warnings or errors.
- [ ] Keep PRs focused and well-scoped; update `README.md` / `README.ko.md` when adding user-facing features.

## License

By contributing to NeOfficeViewer, you agree that your contributions will be licensed under the [MIT License](LICENSE).
