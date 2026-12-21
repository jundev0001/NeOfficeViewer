import { renderAsync } from "docx-preview";
import {
	CorruptedDocumentError,
	createEmptySanitizationReport,
	type EmbedSubpathTarget,
	type FormatRenderContext,
	type FormatRendererAdapter,
	type FormatRendererCapabilities,
	type FormatRenderSession,
	type IndexedDocumentRecord,
	type IndexedDocumentSection,
	type OfficeExtension,
	type WordExtension,
} from "../../contracts/types";
import {
	parseLegacyDoc,
	renderLegacyDocToDom,
	type LegacyDocImage,
} from "../../core/legacy-doc";
import {
	decodeMetafileToSvg,
	ensureBmpHeader,
	isDibBuffer,
	isEmfBuffer,
	isTiffBuffer,
	isWmfBuffer,
	tiffFirstPageToPng,
} from "../../core/media";
import { prepareDocxPackage } from "./docx-preprocessor";
import { hydrateWordMarkers } from "./marker-hydrator";
import { WordRenderSession } from "./word-session";

const WORD_EXTENSIONS: readonly WordExtension[] = ["docx", "docm", "dotx", "dotm", "doc"];

function clearElement(el: HTMLElement): void {
	while (el.firstChild) {
		el.removeChild(el.firstChild);
	}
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

function toExactArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	const copy = new ArrayBuffer(bytes.byteLength);
	new Uint8Array(copy).set(bytes);
	return copy;
}

function transcodeLegacyImage(image: LegacyDocImage): { bytes: Uint8Array; mimeType: string } {
	const ext = image.ext.toLowerCase();
	const raw = image.data;

	if (ext === "tif" || ext === "tiff" || isTiffBuffer(raw)) {
		try {
			return { bytes: tiffFirstPageToPng(raw), mimeType: "image/png" };
		} catch {
			return { bytes: raw, mimeType: image.mimeType };
		}
	}

	if (ext === "emf" || ext === "emz" || isEmfBuffer(raw)) {
		const decoded = decodeMetafileToSvg(raw, ext === "emz" ? "emz" : "emf");
		return { bytes: decoded.svgBytes, mimeType: "image/svg+xml" };
	}

	if (ext === "wmf" || ext === "wmz" || isWmfBuffer(raw)) {
		const decoded = decodeMetafileToSvg(raw, ext === "wmz" ? "wmz" : "wmf");
		return { bytes: decoded.svgBytes, mimeType: "image/svg+xml" };
	}

	if (ext === "dib" || isDibBuffer(raw)) {
		return { bytes: ensureBmpHeader(raw), mimeType: "image/bmp" };
	}

	return { bytes: raw, mimeType: image.mimeType };
}

function createSafeImageUrl(
	image: LegacyDocImage,
	blobUrls: string[]
): string {
	const { bytes, mimeType } = transcodeLegacyImage(image);
	if (
		typeof Blob !== "undefined" &&
		typeof URL !== "undefined" &&
		typeof URL.createObjectURL === "function"
	) {
		try {
			const url = URL.createObjectURL(new Blob([toExactArrayBuffer(bytes)], { type: mimeType }));
			blobUrls.push(url);
			return url;
		} catch {
			// Fall back to data URL in restricted JSDOM hosts.
		}
	}
	return `data:${mimeType};base64,${uint8ToBase64(bytes)}`;
}

function isStoppingHeadingNode(node: ChildNode, startLevel: number): boolean {
	if (node.nodeType !== 1) {
		return false;
	}
	const el = node as HTMLElement;
	const isHeading = el.hasAttribute("data-heading-id") || /^H[1-6]$/i.test(el.tagName);
	if (!isHeading) {
		return false;
	}
	const level =
		Number.parseInt(el.getAttribute("data-heading-level") ?? "", 10) ||
		Number.parseInt(el.tagName.replace(/^H/i, ""), 10) ||
		6;
	return level <= startLevel;
}

function sliceHeadingSectionInPlace(
	contentEl: HTMLElement,
	headingTarget: string
): boolean {
	const needle = headingTarget.trim().toLowerCase();
	const headingAnchors = Array.from(
		contentEl.querySelectorAll<HTMLElement>("[data-heading-id]")
	);

	let matchedAnchor: HTMLElement | null = null;
	for (const anchor of headingAnchors) {
		const id = (anchor.getAttribute("data-heading-id") ?? "").toLowerCase();
		const text = (anchor.textContent ?? "").replace(/\s+/g, " ").trim().toLowerCase();
		if (id === needle || text === needle || text.includes(needle)) {
			matchedAnchor = anchor;
			break;
		}
	}

	if (!matchedAnchor) {
		return false;
	}

	const startLevel =
		Number.parseInt(matchedAnchor.getAttribute("data-heading-level") ?? "", 10) ||
		Number.parseInt(matchedAnchor.tagName.replace(/^H/i, ""), 10) ||
		1;

	const parent = matchedAnchor.parentElement;
	if (!parent) {
		return false;
	}

	const pageArticles = Array.from(
		contentEl.querySelectorAll<HTMLElement>("section.ne-docx > article, section.docx > article")
	);
	const startArticleIdx = pageArticles.findIndex((article) => article.contains(matchedAnchor));

	const collected: Node[] = [];
	let stopped = false;
	let cursor: ChildNode | null = matchedAnchor;
	let first = true;

	while (cursor) {
		if (!first && isStoppingHeadingNode(cursor, startLevel)) {
			stopped = true;
			break;
		}
		collected.push(cursor);
		first = false;
		cursor = cursor.nextSibling;
	}

	// When docx-preview splits content across multiple <section><article> pages (breakPages: true),
	// continue traversing subsequent page <article> containers in document order until the next
	// heading of equal or higher level.
	if (!stopped && startArticleIdx >= 0) {
		const startArticle = pageArticles[startArticleIdx];
		let container: HTMLElement | null = parent;
		while (!stopped && container && startArticle && container !== startArticle) {
			let ancestorSibling: ChildNode | null = container.nextSibling;
			while (ancestorSibling) {
				if (isStoppingHeadingNode(ancestorSibling, startLevel)) {
					stopped = true;
					break;
				}
				collected.push(ancestorSibling);
				ancestorSibling = ancestorSibling.nextSibling;
			}
			container = container.parentElement;
		}

		for (
			let articleIdx = startArticleIdx + 1;
			articleIdx < pageArticles.length && !stopped;
			articleIdx += 1
		) {
			const nextArticle = pageArticles[articleIdx];
			if (!nextArticle) {
				continue;
			}
			let nextChild: ChildNode | null = nextArticle.firstChild;
			while (nextChild) {
				if (isStoppingHeadingNode(nextChild, startLevel)) {
					stopped = true;
					break;
				}
				collected.push(nextChild);
				nextChild = nextChild.nextSibling;
			}
		}
	}

	const doc = contentEl.ownerDocument;
	const embedPaper = doc.createElement("article");
	embedPaper.classList.add("ne-word-embed-section", "ne-office-paper");
	for (const node of collected) {
		embedPaper.appendChild(node);
	}

	clearElement(contentEl);
	contentEl.appendChild(embedPaper);
	return true;
}

function slicePageSectionInPlace(contentEl: HTMLElement, pageNumber: number): boolean {
	const pages = Array.from(
		contentEl.querySelectorAll<HTMLElement>("section.ne-docx, section.docx")
	);
	if (pages.length === 0) {
		return pageNumber === 1;
	}
	const targetPage = pages[pageNumber - 1];
	if (!targetPage) {
		return false;
	}
	clearElement(contentEl);
	contentEl.appendChild(targetPage);
	return true;
}

function buildLegacyDocSections(
	docModel: ReturnType<typeof parseLegacyDoc>
): IndexedDocumentSection[] {
	const sections: IndexedDocumentSection[] = [];
	let currentLabel = "Document";
	let currentSubpath = "#page=1";
	let buffer: string[] = [];

	const flush = (): void => {
		const text = buffer.join("\n").trim();
		if (text) {
			sections.push({
				locationLabel: currentLabel,
				subpath: currentSubpath,
				text,
			});
		}
		buffer = [];
	};

	for (const block of docModel.blocks) {
		if (block.kind === "heading") {
			flush();
			const title = block.runs.map((r) => r.text).join("").replace(/\s+/g, " ").trim();
			currentLabel = title || "Section";
			currentSubpath = block.id ? `#${block.id}` : "#page=1";
			if (title) {
				buffer.push(title);
			}
		} else if (block.kind === "paragraph") {
			const text = block.runs.map((r) => r.text).join("").trim();
			if (text) {
				buffer.push(text);
			}
		} else if (block.kind === "list") {
			for (const item of block.items) {
				const text = item.runs.map((r) => r.text).join("").trim();
				if (text) {
					buffer.push(text);
				}
			}
		} else if (block.kind === "table") {
			for (const row of block.rows) {
				const rowText = row.cells
					.map((c) =>
						c.paragraphs
							.map((p) => p.runs.map((r) => r.text).join("").trim())
							.filter(Boolean)
							.join(" ")
					)
					.join("\t");
				if (rowText.trim()) {
					buffer.push(rowText);
				}
			}
		}
	}

	flush();
	return sections;
}

export class WordFormatAdapter implements FormatRendererAdapter {
	readonly id = "word";
	readonly family = "word" as const;
	readonly extensions: readonly OfficeExtension[] = WORD_EXTENSIONS;
	readonly capabilities: FormatRendererCapabilities = {
		supportsLayoutToggle: true,
		supportsSpeakerNotes: false,
		supportsOutline: true,
		supportsSearch: true,
		supportsMarkdownExport: true,
		supportsZoom: true,
	};

	async render(context: FormatRenderContext): Promise<FormatRenderSession> {
		if (context.extension === "doc") {
			return this.renderLegacyDoc(context);
		}
		return this.renderModernDocx(context);
	}

	async renderEmbed(
		context: FormatRenderContext & { target: EmbedSubpathTarget }
	): Promise<FormatRenderSession> {
		const session = await this.render(context);
		const rootEl = context.containerEl.querySelector<HTMLElement>(".ne-word-root");
		const contentEl = context.containerEl.querySelector<HTMLElement>(".ne-word-content");

		if (rootEl) {
			rootEl.classList.add("ne-word-embed");
			const tocBar = rootEl.querySelector(".ne-word-inline-toc-bar");
			tocBar?.remove();
		}

		if (contentEl) {
			if (context.target.kind === "heading") {
				sliceHeadingSectionInPlace(contentEl, context.target.heading);
			} else if (context.target.kind === "page") {
				slicePageSectionInPlace(contentEl, context.target.page);
			}
		}

		return session;
	}

	async extractIndexData(
		data: ArrayBuffer,
		filePath: string,
		extension: OfficeExtension,
		mtime: number,
		size: number
	): Promise<IndexedDocumentRecord | null> {
		const fileName = filePath.split("/").pop() ?? filePath;
		const fallbackTitle = fileName.replace(/\.[^.]+$/, "");

		if (extension === "doc") {
			try {
				const docModel = parseLegacyDoc(new Uint8Array(data));
				const sections = buildLegacyDocSections(docModel);
				return {
					path: filePath,
					mtime,
					size,
					family: "word",
					title: docModel.outline[0]?.title ?? fallbackTitle,
					sections,
				};
			} catch {
				return null;
			}
		}

		try {
			const prepared = await prepareDocxPackage(data, {
				extension,
				fileName,
			});
			return {
				path: filePath,
				mtime,
				size,
				family: "word",
				title: prepared.title || fallbackTitle,
				sections: prepared.sections,
			};
		} catch {
			return null;
		}
	}

	private renderLegacyDoc(context: FormatRenderContext): FormatRenderSession {
		const bytes = new Uint8Array(context.data);
		const docModel = parseLegacyDoc(bytes);
		const report = createEmptySanitizationReport();
		context.onSanitizationReport?.(report);

		const doc = context.containerEl.ownerDocument;
		clearElement(context.containerEl);

		const rootEl = doc.createElement("div");
		rootEl.classList.add("ne-word-root", "ne-word-legacy-root");

		const stageEl = doc.createElement("div");
		stageEl.classList.add("ne-word-stage");

		const contentEl = doc.createElement("div");
		contentEl.classList.add("ne-word-content");

		const blobUrls: string[] = [];
		renderLegacyDocToDom(docModel, contentEl, {
			doc,
			createObjectUrl: (image) => createSafeImageUrl(image, blobUrls),
		});

		stageEl.appendChild(contentEl);
		rootEl.appendChild(stageEl);
		context.containerEl.appendChild(rootEl);

		const session = new WordRenderSession({
			rootEl,
			stageEl,
			contentEl,
			outline: docModel.outline,
			markdown: docModel.toMarkdown(),
			sanitizationReport: report,
			layoutMode: context.wordLayout,
			themeMode: context.themeMode,
			blobUrls,
			onOutlineChange: context.onOutlineChange,
		});

		if (context.initialTarget && context.initialTarget.kind !== "none") {
			session.navigateTo(context.initialTarget);
		}

		return session;
	}

	private async renderModernDocx(context: FormatRenderContext): Promise<FormatRenderSession> {
		const prepared = await prepareDocxPackage(context.data, {
			extension: context.extension,
			password: context.password,
			requestPassword: context.requestPassword,
			fileName: context.fileName,
		});

		context.onSanitizationReport?.(prepared.sanitizationReport);

		const doc = context.containerEl.ownerDocument;
		clearElement(context.containerEl);

		const rootEl = doc.createElement("div");
		rootEl.classList.add("ne-word-root", "ne-word-ooxml-root");

		const styleHostEl = doc.createElement("div");
		styleHostEl.classList.add("ne-word-style-host");

		const stageEl = doc.createElement("div");
		stageEl.classList.add("ne-word-stage");

		const contentEl = doc.createElement("div");
		contentEl.classList.add("ne-word-content");

		stageEl.appendChild(styleHostEl);
		stageEl.appendChild(contentEl);
		rootEl.appendChild(stageEl);
		context.containerEl.appendChild(rootEl);

		const useBase64 =
			typeof URL === "undefined" || typeof URL.createObjectURL !== "function";

		try {
			await renderAsync(prepared.arrayBuffer, contentEl, styleHostEl, {
				className: "ne-docx",
				inWrapper: true,
				ignoreWidth: false,
				ignoreHeight: false,
				ignoreFonts: false,
				breakPages: true,
				renderHeaders: true,
				renderFooters: true,
				renderFootnotes: true,
				renderEndnotes: true,
				useBase64URL: useBase64,
			});
		} catch (error) {
			throw new CorruptedDocumentError(
				"Failed to render Word document via docx-preview.",
				context.extension,
				error
			);
		}

		// Attach .ne-office-paper to rendered pages so base.css paper & smart-dark rules apply.
		const sections = contentEl.querySelectorAll<HTMLElement>("section.ne-docx, section.docx");
		for (let i = 0; i < sections.length; i += 1) {
			const section = sections[i];
			if (section) {
				section.classList.add("ne-office-paper", "ne-word-page");
				section.setAttribute("data-page-number", String(i + 1));
			}
		}

		hydrateWordMarkers(contentEl, {
			mathPlaceholders: prepared.mathPlaceholders,
			chartPlaceholders: prepared.chartPlaceholders,
			smartArtPlaceholders: prepared.smartArtPlaceholders,
			enableMathClickCopy: context.enableMathClickCopy,
		});

		const blobUrls: string[] = [];
		const seenBlobUrls = new Set<string>();
		const trackBlobUrl = (url: string): void => {
			if (url.startsWith("blob:") && !seenBlobUrls.has(url)) {
				seenBlobUrls.add(url);
				blobUrls.push(url);
			}
		};
		const imgs = contentEl.querySelectorAll("img");
		for (let i = 0; i < imgs.length; i += 1) {
			trackBlobUrl(imgs[i]?.getAttribute("src") ?? "");
		}
		const svgImages = contentEl.querySelectorAll("svg image");
		for (let i = 0; i < svgImages.length; i += 1) {
			const svgImg = svgImages[i];
			trackBlobUrl(svgImg?.getAttribute("href") ?? "");
			trackBlobUrl(svgImg?.getAttribute("xlink:href") ?? "");
		}
		const styleEls = styleHostEl.querySelectorAll("style");
		const blobCssPattern = /blob:[^)"'\s]+/g;
		for (let i = 0; i < styleEls.length; i += 1) {
			const cssText = styleEls[i]?.textContent ?? "";
			let m = blobCssPattern.exec(cssText);
			while (m) {
				trackBlobUrl(m[0]);
				m = blobCssPattern.exec(cssText);
			}
		}

		const session = new WordRenderSession({
			rootEl,
			stageEl,
			contentEl,
			outline: prepared.outline,
			headings: prepared.headings,
			markdown: prepared.markdown,
			sanitizationReport: prepared.sanitizationReport,
			layoutMode: context.wordLayout,
			themeMode: context.themeMode,
			blobUrls,
			onOutlineChange: context.onOutlineChange,
		});

		if (context.initialTarget && context.initialTarget.kind !== "none") {
			session.navigateTo(context.initialTarget);
		}

		return session;
	}
}

export const wordFormatAdapter = new WordFormatAdapter();

export {
	decryptWordBytesIfNeeded,
	prepareDocxPackage,
	WORD_CHART_MARKER_PREFIX,
	WORD_MARKER_SUFFIX,
	WORD_MATH_MARKER_PREFIX,
	WORD_SMARTART_MARKER_PREFIX,
	type PreparedDocxPackage,
	type WordChartPlaceholder,
	type WordHeadingMeta,
	type WordMathPlaceholder,
	type WordSmartArtPlaceholder,
} from "./docx-preprocessor";
export {
	hydrateWordMarkers,
	type WordHydrationOptions,
	type WordHydrationStats,
} from "./marker-hydrator";
export { WordRenderSession, type WordSessionInit } from "./word-session";
