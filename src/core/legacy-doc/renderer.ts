import type { DocumentOutlineItem } from "../../contracts/types";
import type {
	LegacyDocAlignment,
	LegacyDocBlock,
	LegacyDocDocument,
	LegacyDocFootnote,
	LegacyDocHeaderFooter,
	LegacyDocImage,
	LegacyDocRenderOptions,
	LegacyDocRun,
} from "./types";

function el<K extends keyof HTMLElementTagNameMap>(doc: Document, tag: K, className?: string, text?: string): HTMLElementTagNameMap[K] {
	const node = doc.createElement(tag);
	if (className) node.className = className;
	if (text !== undefined) node.textContent = text;
	return node;
}

export function slugifyHeading(text: string, usedSlugs: Set<string>): string {
	const base = text.trim().toLowerCase().replace(/[^\p{L}\p{N}\s-]/gu, "").replace(/\s+/g, "-").replace(/-+/g, "-").replace(/^-|-$/g, "") || "section";
	let slug = base, n = 2;
	while (usedSlugs.has(slug)) { slug = `${base}-${n}`; n += 1; }
	usedSlugs.add(slug);
	return slug;
}

export const runsToPlainText = (runs: readonly LegacyDocRun[]): string => runs.map((r) => r.text).join("");

export function assignHeadingIdsAndBuildOutline(blocks: LegacyDocBlock[]): DocumentOutlineItem[] {
	const used = new Set<string>(), outline: DocumentOutlineItem[] = [];
	for (const b of blocks) {
		if (b.kind !== "heading") continue;
		const title = runsToPlainText(b.runs).replace(/\s+/g, " ").trim();
		const id = slugifyHeading(title, used);
		b.id = id;
		if (title) outline.push({ id, title, level: b.level, subpath: `#${id}`, target: { kind: "heading", heading: id } });
	}
	return outline;
}

function formatRunMd(run: LegacyDocRun, imgMap: ReadonlyMap<string, LegacyDocImage>): string {
	if (run.imageId) {
		const img = imgMap.get(run.imageId);
		return `![${run.imageId}](${img ? `${img.id}.${img.ext}` : run.imageId})`;
	}
	if (!run.text) return "";
	const lead = /^(\s*)/.exec(run.text)?.[1] ?? "";
	const trail = /(\s*)$/.exec(run.text)?.[1] ?? "";
	let core = run.text.slice(lead.length, run.text.length - trail.length);
	if (!core) return run.text;
	if (run.style.bold && run.style.italic) core = `***${core}***`;
	else if (run.style.bold) core = `**${core}**`;
	else if (run.style.italic) core = `*${core}*`;
	if (run.style.strike) core = `~~${core}~~`;
	if (run.style.underline) core = `<u>${core}</u>`;
	if (run.style.script === "sup") core = `<sup>${core}</sup>`;
	else if (run.style.script === "sub") core = `<sub>${core}</sub>`;
	return `${lead}${core}${trail}`;
}

const runsToMd = (runs: readonly LegacyDocRun[], imgMap: ReadonlyMap<string, LegacyDocImage>): string =>
	runs.map((r) => formatRunMd(r, imgMap)).join("").replace(/\n/g, "  \n");

export function renderLegacyDocToMarkdown(
	blocks: readonly LegacyDocBlock[], footnotes: readonly LegacyDocFootnote[], images: readonly LegacyDocImage[]
): string {
	const imgMap = new Map(images.map((img) => [img.id, img]));
	const parts: string[] = [];
	for (const b of blocks) {
		if (b.kind === "heading") {
			const text = runsToPlainText(b.runs).replace(/\s+/g, " ").trim();
			if (text) parts.push(`${"#".repeat(Math.min(6, Math.max(1, b.level)))} ${text}`);
		} else if (b.kind === "paragraph") {
			const md = runsToMd(b.runs, imgMap).trim();
			if (md) parts.push(md);
		} else if (b.kind === "list") {
			let num = 1;
			const lines = b.items.map((it) => {
				const pre = it.ordered ? `${num++}. ` : "- ";
				const c = runsToMd(it.runs, imgMap).trim();
				return c ? `${"  ".repeat(Math.max(0, it.level))}${pre}${c}` : "";
			}).filter(Boolean);
			if (lines.length > 0) parts.push(lines.join("\n"));
		} else if (b.kind === "table" && b.rows.length > 0) {
			const cols = Math.max(1, ...b.rows.map((r) => r.cells.length));
			const mdRows: string[] = [];
			b.rows.forEach((row, rIdx) => {
				const cells = Array.from({ length: cols }, (_, c) => {
					const txt = row.cells[c]?.paragraphs.map((p) => runsToMd(p.runs, imgMap).trim()).filter(Boolean).join(" ") ?? "";
					return txt.replace(/\|/g, "\\|").replace(/\r?\n/g, "<br>").trim();
				});
				mdRows.push(`| ${cells.join(" | ")} |`);
				if (rIdx === 0) mdRows.push(`| ${Array<string>(cols).fill("---").join(" | ")} |`);
			});
			parts.push(mdRows.join("\n"));
		} else if (b.kind === "page-break") {
			parts.push("---");
		} else if (b.kind === "image") {
			parts.push(`![${b.alt ?? b.image.id}](${b.image.id}.${b.image.ext})`);
		}
	}
	const notes = footnotes.filter((f) => f.text.trim()).map((f) => `[^${f.index}]: ${f.text.trim()}`);
	if (notes.length > 0) parts.push(notes.join("\n"));
	return parts.join("\n\n");
}

export function renderLegacyDocToPlainText(
	blocks: readonly LegacyDocBlock[], footnotes: readonly LegacyDocFootnote[], headers: readonly LegacyDocHeaderFooter[]
): string {
	const lines: string[] = headers.map((h) => h.text.trim()).filter(Boolean);
	for (const b of blocks) {
		if (b.kind === "heading" || b.kind === "paragraph") {
			const t = runsToPlainText(b.runs).trim();
			if (t) lines.push(t);
		} else if (b.kind === "list") {
			for (const it of b.items) { const t = runsToPlainText(it.runs).trim(); if (t) lines.push(t); }
		} else if (b.kind === "table") {
			for (const row of b.rows) {
				const rt = row.cells.map((c) => c.paragraphs.map((p) => runsToPlainText(p.runs).trim()).filter(Boolean).join(" ")).join("\t");
				if (rt.trim()) lines.push(rt);
			}
		}
	}
	for (const fn of footnotes) { const t = fn.text.trim(); if (t) lines.push(`[${fn.index}] ${t}`); }
	return lines.join("\n");
}

function uint8ToBase64(bytes: Uint8Array): string {
	const parts: string[] = [];
	for (let i = 0; i < bytes.byteLength; i += 0x8000) {
		parts.push(String.fromCharCode(...bytes.subarray(i, Math.min(i + 0x8000, bytes.byteLength))));
	}
	return btoa(parts.join(""));
}

const imgSrc = (img: LegacyDocImage, opts?: LegacyDocRenderOptions): string =>
	opts?.createObjectUrl ? opts.createObjectUrl(img) : `data:${img.mimeType};base64,${uint8ToBase64(img.data)}`;
const alignCls = (a?: LegacyDocAlignment): string => (!a || a === "left" ? "" : ` ne-legacy-align-${a}`);

function createImgEl(doc: Document, img: LegacyDocImage, alt: string, opts?: LegacyDocRenderOptions): HTMLImageElement {
	const imgEl = el(doc, "img", "ne-legacy-image ne-preserve-color");
	imgEl.setAttribute("src", imgSrc(img, opts));
	imgEl.setAttribute("alt", alt);
	imgEl.setAttribute("data-image-id", img.id);
	opts?.onImageRendered?.(imgEl, img);
	return imgEl;
}

function appendRuns(
	doc: Document, parent: HTMLElement, runs: readonly LegacyDocRun[],
	imgMap: ReadonlyMap<string, LegacyDocImage>, opts?: LegacyDocRenderOptions
): void {
	for (const run of runs) {
		if (run.imageId) {
			const img = imgMap.get(run.imageId);
			if (img) parent.appendChild(createImgEl(doc, img, img.id, opts));
			continue;
		}
		if (!run.text) continue;
		const s = run.style;
		if (!s.bold && !s.italic && !s.underline && !s.strike && !s.script && !s.color && !s.fontSizePt) {
			parent.appendChild(doc.createTextNode(run.text));
			continue;
		}
		const span = el(doc, "span", "ne-legacy-run");
		if (s.color) { span.style.setProperty("--ne-run-color", s.color); span.classList.add("ne-legacy-run--colored"); }
		if (s.fontSizePt) { span.style.setProperty("--ne-run-size", `${s.fontSizePt}pt`); span.classList.add("ne-legacy-run--sized"); }
		let cur: HTMLElement = span;
		const wrap = (tag: "strong" | "em" | "u" | "s" | "sup" | "sub"): void => { const w = el(doc, tag); cur.appendChild(w); cur = w; };
		if (s.bold) wrap("strong");
		if (s.italic) wrap("em");
		if (s.underline) wrap("u");
		if (s.strike) wrap("s");
		if (s.script === "sup" || s.script === "sub") wrap(s.script);

		const lines = run.text.split("\n");
		lines.forEach((line, idx) => {
			if (line) cur.appendChild(doc.createTextNode(line));
			if (idx < lines.length - 1) cur.appendChild(el(doc, "br"));
		});
		parent.appendChild(span);
	}
}

export function renderLegacyDocToDom(model: LegacyDocDocument, container: HTMLElement, options?: LegacyDocRenderOptions): void {
	const doc = options?.doc ?? container.ownerDocument;
	while (container.firstChild) container.removeChild(container.firstChild);
	const imgMap = new Map(model.images.map((img) => [img.id, img]));
	const article = el(doc, "article", "ne-legacy-doc ne-office-paper");
	article.setAttribute("data-source-kind", model.sourceKind);

	if (options?.showHeaders !== false && model.headers.length > 0) {
		const hdrEl = el(doc, "header", "ne-legacy-doc-header");
		for (const h of model.headers) {
			const p = el(doc, "p", "ne-legacy-header-line");
			appendRuns(doc, p, h.runs, imgMap, options);
			hdrEl.appendChild(p);
		}
		article.appendChild(hdrEl);
	}

	for (const b of model.blocks) {
		if (b.kind === "heading") {
			const h = el(doc, `h${b.level}` as const, `ne-legacy-heading ne-legacy-heading-${b.level}${alignCls(b.alignment)}`);
			if (b.id) { h.id = b.id; h.setAttribute("data-heading-id", b.id); }
			appendRuns(doc, h, b.runs, imgMap, options);
			article.appendChild(h);
		} else if (b.kind === "paragraph") {
			const p = el(doc, "p", `ne-legacy-paragraph${alignCls(b.alignment)}`);
			if (b.indentLeftPt && b.indentLeftPt > 0) { p.style.setProperty("--ne-para-indent", `${b.indentLeftPt}pt`); p.classList.add("ne-legacy-paragraph--indented"); }
			appendRuns(doc, p, b.runs, imgMap, options);
			article.appendChild(p);
		} else if (b.kind === "list") {
			const listEl = el(doc, b.ordered ? "ol" : "ul", "ne-legacy-list");
			for (const item of b.items) {
				const li = el(doc, "li", "ne-legacy-list-item");
				if (item.level > 0) li.setAttribute("data-list-level", String(item.level));
				appendRuns(doc, li, item.runs, imgMap, options);
				listEl.appendChild(li);
			}
			article.appendChild(listEl);
		} else if (b.kind === "table") {
			const table = el(doc, "table", "ne-legacy-table"), tbody = el(doc, "tbody");
			for (const row of b.rows) {
				const tr = el(doc, "tr", "ne-legacy-table-row");
				for (const cell of row.cells) {
					const cellEl = el(doc, row.isHeader || cell.isHeader ? "th" : "td", "ne-legacy-table-cell");
					for (const p of cell.paragraphs) {
						if (cell.paragraphs.length === 1) appendRuns(doc, cellEl, p.runs, imgMap, options);
						else { const cp = el(doc, "p", "ne-legacy-table-para"); appendRuns(doc, cp, p.runs, imgMap, options); cellEl.appendChild(cp); }
					}
					tr.appendChild(cellEl);
				}
				tbody.appendChild(tr);
			}
			table.appendChild(tbody);
			article.appendChild(table);
		} else if (b.kind === "page-break") {
			article.appendChild(el(doc, "hr", "ne-legacy-page-break"));
		} else if (b.kind === "image") {
			const fig = el(doc, "figure", "ne-legacy-figure");
			fig.appendChild(createImgEl(doc, b.image, b.alt ?? b.image.id, options));
			article.appendChild(fig);
		}
	}

	if (options?.showFootnotes !== false && model.footnotes.length > 0) {
		const sec = el(doc, "section", "ne-legacy-footnotes"), ol = el(doc, "ol", "ne-legacy-footnote-list");
		for (const fn of model.footnotes) {
			const li = el(doc, "li", "ne-legacy-footnote-item");
			li.setAttribute("data-footnote-index", String(fn.index));
			appendRuns(doc, li, fn.runs, imgMap, options);
			ol.appendChild(li);
		}
		sec.appendChild(ol);
		article.appendChild(sec);
	}
	container.appendChild(article);
}
