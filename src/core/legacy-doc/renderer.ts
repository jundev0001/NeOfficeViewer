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

function createEl<K extends keyof HTMLElementTagNameMap>(
	doc: Document,
	tag: K,
	className?: string,
	textContent?: string
): HTMLElementTagNameMap[K] {
	const el = doc.createElement(tag);
	if (className) {
		el.className = className;
	}
	if (textContent !== undefined) {
		el.textContent = textContent;
	}
	return el;
}

export function slugifyHeading(text: string, usedSlugs: Set<string>): string {
	const base = text
		.trim()
		.toLowerCase()
		.replace(/[^\p{L}\p{N}\s-]/gu, "")
		.replace(/\s+/g, "-")
		.replace(/-+/g, "-")
		.replace(/^-|-$/g, "");
	const candidateBase = base || "section";
	let slug = candidateBase;
	let suffix = 2;
	while (usedSlugs.has(slug)) {
		slug = `${candidateBase}-${suffix}`;
		suffix += 1;
	}
	usedSlugs.add(slug);
	return slug;
}

export function runsToPlainText(runs: readonly LegacyDocRun[]): string {
	return runs.map((run) => run.text).join("");
}

/**
 * Assigns deterministic unique slugs to every heading block and returns the outline list.
 */
export function assignHeadingIdsAndBuildOutline(
	blocks: LegacyDocBlock[]
): DocumentOutlineItem[] {
	const usedSlugs = new Set<string>();
	const outline: DocumentOutlineItem[] = [];

	for (const block of blocks) {
		if (block.kind !== "heading") {
			continue;
		}
		const title = runsToPlainText(block.runs).replace(/\s+/g, " ").trim();
		const id = slugifyHeading(title, usedSlugs);
		block.id = id;
		if (title.length > 0) {
			outline.push({
				id,
				title,
				level: block.level,
				subpath: `#${id}`,
				target: { kind: "heading", heading: id },
			});
		}
	}

	return outline;
}

function formatRunMarkdown(
	run: LegacyDocRun,
	imageById: ReadonlyMap<string, LegacyDocImage>
): string {
	if (run.imageId) {
		const img = imageById.get(run.imageId);
		const fileName = img ? `${img.id}.${img.ext}` : run.imageId;
		return `![${run.imageId}](${fileName})`;
	}

	let text = run.text;
	if (!text) {
		return "";
	}

	// Preserve leading/trailing whitespace outside emphasis markers.
	const leadingMatch = /^(\s*)/.exec(text);
	const trailingMatch = /(\s*)$/.exec(text);
	const leading = leadingMatch?.[1] ?? "";
	const trailing = trailingMatch?.[1] ?? "";
	const core = text.slice(leading.length, text.length - trailing.length);
	if (!core) {
		return text;
	}

	let formatted = core;
	if (run.style.bold && run.style.italic) {
		formatted = `***${formatted}***`;
	} else if (run.style.bold) {
		formatted = `**${formatted}**`;
	} else if (run.style.italic) {
		formatted = `*${formatted}*`;
	}
	if (run.style.strike) {
		formatted = `~~${formatted}~~`;
	}
	if (run.style.underline) {
		formatted = `<u>${formatted}</u>`;
	}
	if (run.style.script === "sup") {
		formatted = `<sup>${formatted}</sup>`;
	} else if (run.style.script === "sub") {
		formatted = `<sub>${formatted}</sub>`;
	}

	return `${leading}${formatted}${trailing}`;
}

function runsToMarkdown(
	runs: readonly LegacyDocRun[],
	imageById: ReadonlyMap<string, LegacyDocImage>
): string {
	return runs
		.map((run) => formatRunMarkdown(run, imageById))
		.join("")
		.replace(/\n/g, "  \n");
}

function escapeMarkdownTableCell(text: string): string {
	return text.replace(/\|/g, "\\|").replace(/\r?\n/g, "<br>").trim();
}

export function renderLegacyDocToMarkdown(
	blocks: readonly LegacyDocBlock[],
	footnotes: readonly LegacyDocFootnote[],
	images: readonly LegacyDocImage[]
): string {
	const imageById = new Map<string, LegacyDocImage>();
	for (const img of images) {
		imageById.set(img.id, img);
	}

	const parts: string[] = [];

	for (const block of blocks) {
		switch (block.kind) {
			case "heading": {
				const hashes = "#".repeat(Math.min(6, Math.max(1, block.level)));
				const text = runsToPlainText(block.runs).replace(/\s+/g, " ").trim();
				if (text) {
					parts.push(`${hashes} ${text}`);
				}
				break;
			}
			case "paragraph": {
				const md = runsToMarkdown(block.runs, imageById).trim();
				if (md) {
					parts.push(md);
				}
				break;
			}
			case "list": {
				const lines: string[] = [];
				let orderedCounter = 1;
				for (const item of block.items) {
					const indent = "  ".repeat(Math.max(0, item.level));
					const prefix = item.ordered ? `${orderedCounter}. ` : "- ";
					if (item.ordered) {
						orderedCounter += 1;
					}
					const content = runsToMarkdown(item.runs, imageById).trim();
					if (content) {
						lines.push(`${indent}${prefix}${content}`);
					}
				}
				if (lines.length > 0) {
					parts.push(lines.join("\n"));
				}
				break;
			}
			case "table": {
				if (block.rows.length === 0) {
					break;
				}
				const colCount = Math.max(
					1,
					...block.rows.map((row) => row.cells.length)
				);
				const mdRows: string[] = [];
				for (let r = 0; r < block.rows.length; r += 1) {
					const row = block.rows[r];
					if (!row) {
						continue;
					}
					const cells: string[] = [];
					for (let c = 0; c < colCount; c += 1) {
						const cell = row.cells[c];
						const cellText = cell
							? cell.paragraphs
									.map((p) => runsToMarkdown(p.runs, imageById).trim())
									.filter((t) => t.length > 0)
									.join(" ")
							: "";
						cells.push(escapeMarkdownTableCell(cellText));
					}
					mdRows.push(`| ${cells.join(" | ")} |`);
					if (r === 0) {
						mdRows.push(`| ${Array<string>(colCount).fill("---").join(" | ")} |`);
					}
				}
				parts.push(mdRows.join("\n"));
				break;
			}
			case "page-break":
				parts.push("---");
				break;
			case "image": {
				const alt = block.alt ?? block.image.id;
				parts.push(`![${alt}](${block.image.id}.${block.image.ext})`);
				break;
			}
		}
	}

	if (footnotes.length > 0) {
		const noteLines = footnotes
			.filter((fn) => fn.text.trim().length > 0)
			.map((fn) => `[^${fn.index}]: ${fn.text.trim()}`);
		if (noteLines.length > 0) {
			parts.push(noteLines.join("\n"));
		}
	}

	return parts.join("\n\n");
}

export function renderLegacyDocToPlainText(
	blocks: readonly LegacyDocBlock[],
	footnotes: readonly LegacyDocFootnote[],
	headers: readonly LegacyDocHeaderFooter[]
): string {
	const lines: string[] = [];

	for (const header of headers) {
		const trimmed = header.text.trim();
		if (trimmed) {
			lines.push(trimmed);
		}
	}

	for (const block of blocks) {
		switch (block.kind) {
			case "heading":
			case "paragraph": {
				const text = runsToPlainText(block.runs).trim();
				if (text) {
					lines.push(text);
				}
				break;
			}
			case "list": {
				for (const item of block.items) {
					const text = runsToPlainText(item.runs).trim();
					if (text) {
						lines.push(text);
					}
				}
				break;
			}
			case "table": {
				for (const row of block.rows) {
					const rowText = row.cells
						.map((cell) =>
							cell.paragraphs
								.map((p) => runsToPlainText(p.runs).trim())
								.filter((s) => s.length > 0)
								.join(" ")
						)
						.join("\t");
					if (rowText.trim()) {
						lines.push(rowText);
					}
				}
				break;
			}
			case "page-break":
			case "image":
				break;
		}
	}

	for (const fn of footnotes) {
		const trimmed = fn.text.trim();
		if (trimmed) {
			lines.push(`[${fn.index}] ${trimmed}`);
		}
	}

	return lines.join("\n");
}

function uint8ToBase64(bytes: Uint8Array): string {
	const chunkSize = 0x8000;
	const parts: string[] = [];
	for (let i = 0; i < bytes.byteLength; i += chunkSize) {
		const slice = bytes.subarray(i, Math.min(i + chunkSize, bytes.byteLength));
		parts.push(String.fromCharCode(...slice));
	}
	return btoa(parts.join(""));
}

function resolveImageSource(
	image: LegacyDocImage,
	options?: LegacyDocRenderOptions
): string {
	if (options?.createObjectUrl) {
		return options.createObjectUrl(image);
	}
	return `data:${image.mimeType};base64,${uint8ToBase64(image.data)}`;
}

function alignmentClass(alignment?: LegacyDocAlignment): string {
	if (!alignment || alignment === "left") {
		return "";
	}
	return ` ne-legacy-align-${alignment}`;
}

function appendRunsToElement(
	doc: Document,
	parent: HTMLElement,
	runs: readonly LegacyDocRun[],
	imageById: ReadonlyMap<string, LegacyDocImage>,
	options?: LegacyDocRenderOptions
): void {
	for (const run of runs) {
		if (run.imageId) {
			const img = imageById.get(run.imageId);
			if (img) {
				const imgEl = createEl(doc, "img", "ne-legacy-image ne-preserve-color");
				imgEl.setAttribute("src", resolveImageSource(img, options));
				imgEl.setAttribute("alt", img.id);
				imgEl.setAttribute("data-image-id", img.id);
				options?.onImageRendered?.(imgEl, img);
				parent.appendChild(imgEl);
			}
			continue;
		}

		if (!run.text) {
			continue;
		}

		const { style } = run;
		const hasFormatting =
			style.bold ||
			style.italic ||
			style.underline ||
			style.strike ||
			style.script ||
			style.color ||
			style.fontSizePt;

		if (!hasFormatting) {
			parent.appendChild(doc.createTextNode(run.text));
			continue;
		}

		const span = createEl(doc, "span", "ne-legacy-run");
		if (style.color) {
			span.style.setProperty("--ne-run-color", style.color);
			span.classList.add("ne-legacy-run--colored");
		}
		if (style.fontSizePt) {
			span.style.setProperty("--ne-run-size", `${style.fontSizePt}pt`);
			span.classList.add("ne-legacy-run--sized");
		}

		let currentContainer: HTMLElement = span;
		if (style.bold) {
			const strong = createEl(doc, "strong");
			currentContainer.appendChild(strong);
			currentContainer = strong;
		}
		if (style.italic) {
			const em = createEl(doc, "em");
			currentContainer.appendChild(em);
			currentContainer = em;
		}
		if (style.underline) {
			const u = createEl(doc, "u");
			currentContainer.appendChild(u);
			currentContainer = u;
		}
		if (style.strike) {
			const s = createEl(doc, "s");
			currentContainer.appendChild(s);
			currentContainer = s;
		}
		if (style.script === "sup") {
			const sup = createEl(doc, "sup");
			currentContainer.appendChild(sup);
			currentContainer = sup;
		} else if (style.script === "sub") {
			const sub = createEl(doc, "sub");
			currentContainer.appendChild(sub);
			currentContainer = sub;
		}

		// Preserve explicit soft line breaks inside runs.
		const lines = run.text.split("\n");
		for (let idx = 0; idx < lines.length; idx += 1) {
			const line = lines[idx] ?? "";
			if (line.length > 0) {
				currentContainer.appendChild(doc.createTextNode(line));
			}
			if (idx < lines.length - 1) {
				currentContainer.appendChild(createEl(doc, "br"));
			}
		}

		parent.appendChild(span);
	}
}

/**
 * Safely renders a parsed `LegacyDocDocument` into a container element using pure DOM APIs
 * (zero `innerHTML`, zero static inline style assignments).
 */
export function renderLegacyDocToDom(
	documentModel: LegacyDocDocument,
	container: HTMLElement,
	options?: LegacyDocRenderOptions
): void {
	const doc = options?.doc ?? container.ownerDocument;
	while (container.firstChild) {
		container.removeChild(container.firstChild);
	}

	const imageById = new Map<string, LegacyDocImage>();
	for (const img of documentModel.images) {
		imageById.set(img.id, img);
	}

	const article = createEl(doc, "article", "ne-legacy-doc ne-office-paper");
	article.setAttribute("data-source-kind", documentModel.sourceKind);

	if (options?.showHeaders !== false && documentModel.headers.length > 0) {
		const headerEl = createEl(doc, "header", "ne-legacy-doc-header");
		for (const hdr of documentModel.headers) {
			const p = createEl(doc, "p", "ne-legacy-header-line");
			appendRunsToElement(doc, p, hdr.runs, imageById, options);
			headerEl.appendChild(p);
		}
		article.appendChild(headerEl);
	}

	for (const block of documentModel.blocks) {
		switch (block.kind) {
			case "heading": {
				const tag = `h${block.level}` as const;
				const headingEl = createEl(
					doc,
					tag,
					`ne-legacy-heading ne-legacy-heading-${block.level}${alignmentClass(block.alignment)}`
				);
				if (block.id) {
					headingEl.id = block.id;
					headingEl.setAttribute("data-heading-id", block.id);
				}
				appendRunsToElement(doc, headingEl, block.runs, imageById, options);
				article.appendChild(headingEl);
				break;
			}
			case "paragraph": {
				const p = createEl(
					doc,
					"p",
					`ne-legacy-paragraph${alignmentClass(block.alignment)}`
				);
				if (block.indentLeftPt && block.indentLeftPt > 0) {
					p.style.setProperty("--ne-para-indent", `${block.indentLeftPt}pt`);
					p.classList.add("ne-legacy-paragraph--indented");
				}
				appendRunsToElement(doc, p, block.runs, imageById, options);
				article.appendChild(p);
				break;
			}
			case "list": {
				const listEl = createEl(
					doc,
					block.ordered ? "ol" : "ul",
					"ne-legacy-list"
				);
				for (const item of block.items) {
					const li = createEl(doc, "li", "ne-legacy-list-item");
					if (item.level > 0) {
						li.setAttribute("data-list-level", String(item.level));
					}
					appendRunsToElement(doc, li, item.runs, imageById, options);
					listEl.appendChild(li);
				}
				article.appendChild(listEl);
				break;
			}
			case "table": {
				const table = createEl(doc, "table", "ne-legacy-table");
				const tbody = createEl(doc, "tbody");
				for (let r = 0; r < block.rows.length; r += 1) {
					const row = block.rows[r];
					if (!row) {
						continue;
					}
					const tr = createEl(doc, "tr", "ne-legacy-table-row");
					for (const cell of row.cells) {
						const cellTag = row.isHeader || cell.isHeader ? "th" : "td";
						const cellEl = createEl(doc, cellTag, "ne-legacy-table-cell");
						for (let pIdx = 0; pIdx < cell.paragraphs.length; pIdx += 1) {
							const para = cell.paragraphs[pIdx];
							if (!para) {
								continue;
							}
							if (cell.paragraphs.length === 1) {
								appendRunsToElement(doc, cellEl, para.runs, imageById, options);
							} else {
								const cellP = createEl(doc, "p", "ne-legacy-table-para");
								appendRunsToElement(doc, cellP, para.runs, imageById, options);
								cellEl.appendChild(cellP);
							}
						}
						tr.appendChild(cellEl);
					}
					tbody.appendChild(tr);
				}
				table.appendChild(tbody);
				article.appendChild(table);
				break;
			}
			case "page-break": {
				const hr = createEl(doc, "hr", "ne-legacy-page-break");
				article.appendChild(hr);
				break;
			}
			case "image": {
				const figure = createEl(doc, "figure", "ne-legacy-figure");
				const imgEl = createEl(doc, "img", "ne-legacy-image ne-preserve-color");
				imgEl.setAttribute("src", resolveImageSource(block.image, options));
				imgEl.setAttribute("alt", block.alt ?? block.image.id);
				imgEl.setAttribute("data-image-id", block.image.id);
				options?.onImageRendered?.(imgEl, block.image);
				figure.appendChild(imgEl);
				article.appendChild(figure);
				break;
			}
		}
	}

	if (options?.showFootnotes !== false && documentModel.footnotes.length > 0) {
		const section = createEl(doc, "section", "ne-legacy-footnotes");
		const ol = createEl(doc, "ol", "ne-legacy-footnote-list");
		for (const fn of documentModel.footnotes) {
			const li = createEl(doc, "li", "ne-legacy-footnote-item");
			li.setAttribute("data-footnote-index", String(fn.index));
			appendRunsToElement(doc, li, fn.runs, imageById, options);
			ol.appendChild(li);
		}
		section.appendChild(ol);
		article.appendChild(section);
	}

	container.appendChild(article);
}
