import { renderAsync } from "docx-preview";
import {
	CorruptedDocumentError,
	createEmptySanitizationReport,
	type DocumentOutlineItem,
	type EmbedSubpathTarget,
	type FormatRenderContext,
	type FormatRendererAdapter,
	type FormatRendererCapabilities,
	type FormatRenderSession,
	type IndexedDocumentRecord,
	type IndexedDocumentSection,
	type OfficeExtension,
	type SanitizationReport,
	type WordExtension,
} from "../../contracts/types";
import {
	isRtfDocument,
	parseLegacyDoc,
	renderLegacyDocToDom,
	type LegacyDocDocument,
} from "../../core/legacy-doc";
import {
	detectOfficeEncryption,
	type EmbeddedOoxmlFontFace,
	type TranscodedMediaEntry,
} from "../../core/ooxml";
import type { OfficeThemeColors } from "../../core/ooxml-charts";
import { buildDocumentCacheKey, SharedDocumentCache } from "../../utils/document-cache";
import { clearElement, createSafeMediaUrl, getFileTitle, makeEl, toExactArrayBuffer } from "../../utils/dom";
import { transcodeOfficeImage } from "../../utils/ooxml-helpers";
import {
	prepareDocxPackage,
	type PreparedDocxPackage,
	type WordChartPlaceholder,
	type WordCommentItem,
	type WordHeadingMeta,
	type WordMathPlaceholder,
	type WordSmartArtPlaceholder,
} from "./docx-preprocessor";
import { hydrateWordMarkers } from "./marker-hydrator";
import { parseOdtDocument } from "./odt-parser";
import { WordRenderSession } from "./word-session";

const WORD_EXTENSIONS: readonly WordExtension[] = ["docx", "docm", "dotx", "dotm", "doc", "rtf", "odt"];
const WORD_PARSED_CACHE_KIND = "word-prepared-v1" as const;
const WORD_PARSED_CACHE_VERSION = 1 as const;
const WORD_PARSED_CACHE_MAX_BYTES = 15 * 1024 * 1024;

export interface SerializedPreparedDocxPackage {
	kind: typeof WORD_PARSED_CACHE_KIND;
	version: typeof WORD_PARSED_CACHE_VERSION;
	zipBytes: Uint8Array;
	sanitizationReport: SanitizationReport;
	transcodedMedia: TranscodedMediaEntry[];
	embeddedFontFaces: EmbeddedOoxmlFontFace[];
	theme: OfficeThemeColors;
	mathPlaceholders: Array<[number, WordMathPlaceholder]>;
	chartPlaceholders: Array<[number, WordChartPlaceholder]>;
	smartArtPlaceholders: Array<[number, WordSmartArtPlaceholder]>;
	headings: WordHeadingMeta[];
	outline: DocumentOutlineItem[];
	comments: WordCommentItem[];
	markdown: string;
	sections: IndexedDocumentSection[];
	title: string;
}

function isTupleEntryList<T>(value: unknown): value is Array<[number, T]> {
	return (
		Array.isArray(value) &&
		value.every(
			(item) =>
				Array.isArray(item) &&
				item.length === 2 &&
				typeof item[0] === "number" &&
				Boolean(item[1]) &&
				typeof item[1] === "object"
		)
	);
}

function serializePreparedDocx(pkg: PreparedDocxPackage): SerializedPreparedDocxPackage {
	return {
		kind: WORD_PARSED_CACHE_KIND,
		version: WORD_PARSED_CACHE_VERSION,
		zipBytes: pkg.zipBytes,
		sanitizationReport: { ...pkg.sanitizationReport },
		transcodedMedia: pkg.transcodedMedia,
		embeddedFontFaces: pkg.embeddedFontFaces,
		theme: pkg.theme,
		mathPlaceholders: Array.from(pkg.mathPlaceholders.entries()),
		chartPlaceholders: Array.from(pkg.chartPlaceholders.entries()),
		smartArtPlaceholders: Array.from(pkg.smartArtPlaceholders.entries()),
		headings: pkg.headings,
		outline: pkg.outline,
		comments: pkg.comments,
		markdown: pkg.markdown,
		sections: pkg.sections,
		title: pkg.title,
	};
}

function deserializePreparedDocx(raw: unknown): PreparedDocxPackage | null {
	if (!raw || typeof raw !== "object") return null;
	const rec = raw as Partial<SerializedPreparedDocxPackage>;
	if (rec.kind !== WORD_PARSED_CACHE_KIND || rec.version !== WORD_PARSED_CACHE_VERSION) return null;
	if (!(rec.zipBytes instanceof Uint8Array) || rec.zipBytes.byteLength === 0) return null;

	const report = rec.sanitizationReport;
	if (
		!report ||
		typeof report !== "object" ||
		typeof report.macrosStripped !== "boolean" ||
		typeof report.activeXStripped !== "boolean" ||
		typeof report.externalTrackingBlocked !== "number" ||
		typeof report.svgsSanitized !== "number"
	) {
		return null;
	}
	if (
		!Array.isArray(rec.transcodedMedia) ||
		!Array.isArray(rec.embeddedFontFaces) ||
		!rec.theme ||
		typeof rec.theme !== "object" ||
		!isTupleEntryList<WordMathPlaceholder>(rec.mathPlaceholders) ||
		!isTupleEntryList<WordChartPlaceholder>(rec.chartPlaceholders) ||
		!isTupleEntryList<WordSmartArtPlaceholder>(rec.smartArtPlaceholders) ||
		!Array.isArray(rec.headings) ||
		!Array.isArray(rec.outline) ||
		!Array.isArray(rec.comments) ||
		typeof rec.markdown !== "string" ||
		!Array.isArray(rec.sections) ||
		typeof rec.title !== "string"
	) {
		return null;
	}

	const embeddedFontFaces: EmbeddedOoxmlFontFace[] = [];
	for (const face of rec.embeddedFontFaces) {
		if (
			!face ||
			typeof face !== "object" ||
			typeof face.family !== "string" ||
			!(face.data instanceof Uint8Array) ||
			(face.weight !== "400" && face.weight !== "700") ||
			(face.style !== "normal" && face.style !== "italic")
		) {
			return null;
		}
		embeddedFontFaces.push({
			family: face.family,
			data: new Uint8Array(toExactArrayBuffer(face.data)),
			weight: face.weight,
			style: face.style,
		});
	}

	return {
		zipBytes: rec.zipBytes,
		arrayBuffer: toExactArrayBuffer(rec.zipBytes),
		sanitizationReport: { ...report },
		transcodedMedia: rec.transcodedMedia,
		embeddedFontFaces,
		theme: rec.theme,
		mathPlaceholders: new Map(rec.mathPlaceholders),
		chartPlaceholders: new Map(rec.chartPlaceholders),
		smartArtPlaceholders: new Map(rec.smartArtPlaceholders),
		headings: rec.headings,
		outline: rec.outline,
		comments: rec.comments,
		markdown: rec.markdown,
		sections: rec.sections,
		title: rec.title,
	};
}
const wordPackageCache = new SharedDocumentCache<PreparedDocxPackage>({
	maxIdleEntries: 3,
	maxIdleBytes: 64 * 1024 * 1024,
	estimateBytes: (pkg) => pkg.arrayBuffer.byteLength + pkg.zipBytes.byteLength + pkg.markdown.length * 2,
});

const getHeadingLevel = (el: HTMLElement, fallback: number): number =>
	Number.parseInt(el.getAttribute("data-heading-level") ?? "", 10) || Number.parseInt(el.tagName.replace(/^H/i, ""), 10) || fallback;

function isStoppingHeadingNode(node: ChildNode, startLevel: number): boolean {
	if (node.nodeType !== 1) return false;
	const el = node as HTMLElement;
	return (el.hasAttribute("data-heading-id") || /^H[1-6]$/i.test(el.tagName)) && getHeadingLevel(el, 6) <= startLevel;
}

function sliceHeadingSectionInPlace(contentEl: HTMLElement, headingTarget: string): boolean {
	const needle = headingTarget.trim().toLowerCase();
	const matchedAnchor = Array.from(contentEl.querySelectorAll<HTMLElement>("[data-heading-id]")).find((a) => {
		const id = (a.getAttribute("data-heading-id") ?? "").toLowerCase();
		const txt = (a.textContent ?? "").replace(/\s+/g, " ").trim().toLowerCase();
		return id === needle || txt === needle || txt.includes(needle);
	});
	const parent = matchedAnchor?.parentElement;
	if (!matchedAnchor || !parent) return false;

	const startLevel = getHeadingLevel(matchedAnchor, 1);
	const pageArticles = Array.from(contentEl.querySelectorAll<HTMLElement>("section.ne-docx > article, section.docx > article"));
	const startArticleIdx = pageArticles.findIndex((art) => art.contains(matchedAnchor));
	const collected: Node[] = [];
	let stopped = false;

	const collectSiblings = (start: ChildNode | null, skipFirst = false): void => {
		for (let cur = start, first = skipFirst; cur; cur = cur.nextSibling, first = false) {
			if (!first && isStoppingHeadingNode(cur, startLevel)) { stopped = true; return; }
			collected.push(cur);
		}
	};

	collectSiblings(matchedAnchor, true);
	// Traverse across docx-preview page breaks (<section><article>) until next equal-or-higher heading.
	if (!stopped && startArticleIdx >= 0) {
		const startArticle = pageArticles[startArticleIdx];
		for (let c: HTMLElement | null = parent; !stopped && c && startArticle && c !== startArticle; c = c.parentElement) {
			collectSiblings(c.nextSibling);
		}
		for (let i = startArticleIdx + 1; i < pageArticles.length && !stopped; i += 1) {
			collectSiblings(pageArticles[i]?.firstChild ?? null);
		}
	}

	const embedPaper = makeEl(contentEl.ownerDocument, "article", "ne-word-embed-section ne-office-paper");
	for (const node of collected) embedPaper.appendChild(node);
	clearElement(contentEl);
	contentEl.appendChild(embedPaper);
	return true;
}

function slicePageSectionInPlace(contentEl: HTMLElement, pageNumber: number): boolean {
	const pages = Array.from(contentEl.querySelectorAll<HTMLElement>("section.ne-docx, section.docx"));
	if (pages.length === 0) return pageNumber === 1;
	const targetPage = pages[pageNumber - 1];
	if (!targetPage) return false;
	clearElement(contentEl);
	contentEl.appendChild(targetPage);
	return true;
}

function stripRtfLeadingPreamble(bytes: Uint8Array): Uint8Array {
	let i = bytes.byteLength >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf ? 3 : 0;
	while (
		i < bytes.byteLength &&
		(bytes[i] === 0x20 || bytes[i] === 0x09 || bytes[i] === 0x0d || bytes[i] === 0x0a)
	) {
		i += 1;
	}
	return i > 0 ? bytes.subarray(i) : bytes;
}

function parseWordLegacyOrRtf(data: ArrayBuffer, extension: OfficeExtension): LegacyDocDocument {
	const rawBytes = new Uint8Array(data);
	if (extension === "rtf") {
		if (rawBytes.byteLength === 0) {
			throw new CorruptedDocumentError("Empty RTF document.", "rtf");
		}
		if (!isRtfDocument(rawBytes)) {
			throw new CorruptedDocumentError("Input is not a valid RTF document.", "rtf");
		}
		return parseLegacyDoc(stripRtfLeadingPreamble(rawBytes));
	}
	if (isRtfDocument(rawBytes)) {
		return parseLegacyDoc(stripRtfLeadingPreamble(rawBytes));
	}
	return parseLegacyDoc(rawBytes);
}

function buildLegacyDocSections(docModel: LegacyDocDocument): IndexedDocumentSection[] {
	const sections: IndexedDocumentSection[] = [];
	let curLabel = "Document";
	let curSubpath = "#page=1";
	let buf: string[] = [];
	const flush = (): void => {
		const text = buf.join("\n").trim();
		if (text) sections.push({ locationLabel: curLabel, subpath: curSubpath, text });
		buf = [];
	};
	for (const block of docModel.blocks) {
		if (block.kind === "heading") {
			flush();
			const title = block.runs.map((r) => r.text).join("").replace(/\s+/g, " ").trim();
			curLabel = title || "Section";
			curSubpath = block.id ? `#${block.id}` : "#page=1";
			if (title) buf.push(title);
		} else if (block.kind === "paragraph") {
			const t = block.runs.map((r) => r.text).join("").trim();
			if (t) buf.push(t);
		} else if (block.kind === "list") {
			for (const item of block.items) { const t = item.runs.map((r) => r.text).join("").trim(); if (t) buf.push(t); }
		} else if (block.kind === "table") {
			for (const row of block.rows) {
				const rowText = row.cells.map((c) => c.paragraphs.map((p) => p.runs.map((r) => r.text).join("").trim()).filter(Boolean).join(" ")).join("\t");
				if (rowText.trim()) buf.push(rowText);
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
		supportsLayoutToggle: true, supportsSpeakerNotes: false, supportsOutline: true, supportsSearch: true, supportsMarkdownExport: true, supportsZoom: true,
	};

	async render(context: FormatRenderContext): Promise<FormatRenderSession> {
		if (context.extension === "doc" || context.extension === "rtf") {
			const docModel = parseWordLegacyOrRtf(context.data, context.extension);
			return this.renderParsedWordDocument(context, docModel, createEmptySanitizationReport());
		}
		if (context.extension === "odt") {
			const { document: docModel, sanitizationReport } = parseOdtDocument(context.data);
			return this.renderParsedWordDocument(context, docModel, sanitizationReport);
		}
		return this.renderModernDocx(context);
	}

	async renderEmbed(context: FormatRenderContext & { target: EmbedSubpathTarget }): Promise<FormatRenderSession> {
		const session = await this.render(context);
		const rootEl = context.containerEl.querySelector<HTMLElement>(".ne-word-root");
		const contentEl = context.containerEl.querySelector<HTMLElement>(".ne-word-content");
		if (rootEl) {
			rootEl.classList.add("ne-word-embed");
			rootEl.querySelector(".ne-word-meta-bar")?.remove();
			rootEl.querySelector(".ne-word-inline-toc-bar")?.remove();
		}
		if (contentEl) {
			if (context.target.kind === "heading") sliceHeadingSectionInPlace(contentEl, context.target.heading);
			else if (context.target.kind === "page") slicePageSectionInPlace(contentEl, context.target.page);
		}
		return session;
	}

	async extractIndexData(data: ArrayBuffer, filePath: string, extension: OfficeExtension, mtime: number, size: number): Promise<IndexedDocumentRecord | null> {
		const fallbackTitle = getFileTitle(filePath);
		try {
			if (extension === "doc" || extension === "rtf") {
				const docModel = parseWordLegacyOrRtf(data, extension);
				return { path: filePath, mtime, size, family: "word", title: docModel.outline[0]?.title ?? fallbackTitle, sections: buildLegacyDocSections(docModel) };
			}
			if (extension === "odt") {
				const { document: docModel } = parseOdtDocument(data);
				return { path: filePath, mtime, size, family: "word", title: docModel.outline[0]?.title ?? fallbackTitle, sections: buildLegacyDocSections(docModel) };
			}
			const prepared = await prepareDocxPackage(data, { extension, fileName: filePath.split("/").pop() ?? filePath });
			return { path: filePath, mtime, size, family: "word", title: prepared.title || fallbackTitle, sections: prepared.sections };
		} catch {
			return null;
		}
	}

	private renderParsedWordDocument(
		context: FormatRenderContext,
		docModel: LegacyDocDocument,
		report: SanitizationReport
	): FormatRenderSession {
		context.onSanitizationReport?.(report);
		const doc = context.containerEl.ownerDocument;
		clearElement(context.containerEl);
		const rootEl = makeEl(doc, "div", "ne-word-root ne-word-legacy-root");
		const stageEl = makeEl(doc, "div", "ne-word-stage");
		const contentEl = makeEl(doc, "div", "ne-word-content");
		const blobUrls: string[] = [];
		renderLegacyDocToDom(docModel, contentEl, {
			doc,
			createObjectUrl: (image) => {
				if (docModel.sourceKind === "odt") {
					return createSafeMediaUrl(image.data, image.mimeType, blobUrls);
				}
				const { bytes, mimeType } = transcodeOfficeImage(image.data, image.ext, image.mimeType);
				return createSafeMediaUrl(bytes, mimeType, blobUrls);
			},
		});
		stageEl.appendChild(contentEl);
		rootEl.appendChild(stageEl);
		context.containerEl.appendChild(rootEl);

		const session = new WordRenderSession({
			rootEl, stageEl, contentEl, fileName: context.fileName, outline: docModel.outline, markdown: docModel.toMarkdown(),
			sanitizationReport: report, layoutMode: context.wordLayout, themeMode: context.themeMode, blobUrls, onOutlineChange: context.onOutlineChange,
		});
		if (context.initialTarget && context.initialTarget.kind !== "none") session.navigateTo(context.initialTarget);
		return session;
	}

	private async renderModernDocx(context: FormatRenderContext): Promise<FormatRenderSession> {
		const cacheable =
			context.password === undefined &&
			!detectOfficeEncryption(new Uint8Array(context.data)).isEncrypted;
		const persistentCache = context.persistentCache;
		const fileMtime = context.fileMtime;
		const fileSize = context.fileSize;
		const canPersist =
			cacheable &&
			persistentCache !== undefined &&
			context.filePath.length > 0 &&
			typeof fileMtime === "number" &&
			Number.isFinite(fileMtime) &&
			typeof fileSize === "number" &&
			Number.isFinite(fileSize);

		const lease = await wordPackageCache.acquire(
			buildDocumentCacheKey(context.extension, context.filePath, context.data),
			context.filePath,
			async () => {
				if (canPersist) {
					try {
						const cached = await persistentCache.getParsed<SerializedPreparedDocxPackage>(
							context.filePath,
							fileMtime,
							fileSize
						);
						const deserialized = deserializePreparedDocx(cached);
						if (deserialized) return deserialized;
					} catch {
						// Ignore persistent cache read failures.
					}
				}
				const prepared = await prepareDocxPackage(context.data, context);
				if (canPersist && prepared.zipBytes.byteLength <= WORD_PARSED_CACHE_MAX_BYTES) {
					try {
						await persistentCache.setParsed(
							context.filePath,
							fileMtime,
							fileSize,
							serializePreparedDocx(prepared),
							prepared.zipBytes.byteLength
						);
					} catch {
						// Ignore persistent cache write failures.
					}
				}
				return prepared;
			},
			cacheable,
			context.data.byteLength
		);
		try {
			const prepared = lease.value;
			context.onSanitizationReport?.(prepared.sanitizationReport);
			const doc = context.containerEl.ownerDocument;
			clearElement(context.containerEl);
			const rootEl = makeEl(doc, "div", "ne-word-root ne-word-ooxml-root");
			const styleHostEl = makeEl(doc, "div", "ne-word-style-host");
			const stageEl = makeEl(doc, "div", "ne-word-stage");
			const contentEl = makeEl(doc, "div", "ne-word-content");
			stageEl.append(styleHostEl, contentEl);
			rootEl.appendChild(stageEl);
			context.containerEl.appendChild(rootEl);

			const useNativeFontFaceApi =
				prepared.embeddedFontFaces.length > 0 &&
				typeof FontFace !== "undefined" &&
				Boolean(doc.fonts);
			try {
				await renderAsync(prepared.arrayBuffer, contentEl, styleHostEl, {
					className: "ne-docx", inWrapper: true, ignoreWidth: false, ignoreHeight: false, ignoreFonts: useNativeFontFaceApi, breakPages: true,
					renderHeaders: true, renderFooters: true, renderFootnotes: true, renderEndnotes: true, renderChanges: true,
					useBase64URL: typeof URL === "undefined" || typeof URL.createObjectURL !== "function",
				});
			} catch (error) {
				throw new CorruptedDocumentError("Failed to render Word document via docx-preview.", context.extension, error);
			}

			contentEl.querySelectorAll<HTMLElement>("section.ne-docx, section.docx").forEach((section, i) => {
				section.classList.add("ne-office-paper", "ne-word-page");
				section.setAttribute("data-page-number", String(i + 1));
			});
			hydrateWordMarkers(contentEl, {
				mathPlaceholders: prepared.mathPlaceholders, chartPlaceholders: prepared.chartPlaceholders,
				smartArtPlaceholders: prepared.smartArtPlaceholders, enableMathClickCopy: context.enableMathClickCopy,
			});

			const blobUrlSet = new Set<string>();
			const track = (u: string): void => { if (u.startsWith("blob:")) blobUrlSet.add(u); };
			contentEl.querySelectorAll("img").forEach((img) => track(img.getAttribute("src") ?? ""));
			contentEl.querySelectorAll("svg image").forEach((el) => { track(el.getAttribute("href") ?? ""); track(el.getAttribute("xlink:href") ?? ""); });
			styleHostEl.querySelectorAll("style").forEach((el) => { for (const m of (el.textContent ?? "").matchAll(/blob:[^)"'\s]+/g)) track(m[0]); });

			const session = new WordRenderSession({
				rootEl, stageEl, contentEl, fileName: context.fileName, outline: prepared.outline, headings: prepared.headings, comments: prepared.comments, markdown: prepared.markdown,
				sanitizationReport: prepared.sanitizationReport, layoutMode: context.wordLayout, themeMode: context.themeMode,
				blobUrls: Array.from(blobUrlSet), embeddedFontFaces: prepared.embeddedFontFaces,
				onRelease: () => lease.release(), onOutlineChange: context.onOutlineChange,
			});
			if (context.initialTarget && context.initialTarget.kind !== "none") session.navigateTo(context.initialTarget);
			return session;
		} catch (error) {
			lease.release();
			throw error;
		}
	}
}

export const wordFormatAdapter = new WordFormatAdapter();

export {
	decryptWordBytesIfNeeded,
	extractDocxCommentAnchorsFromXml,
	extractDocxCommentsFromXml,
	prepareDocxPackage,
	WORD_CHART_MARKER_PREFIX,
	WORD_MARKER_SUFFIX,
	WORD_MATH_MARKER_PREFIX,
	WORD_SMARTART_MARKER_PREFIX,
	type PreparedDocxPackage,
	type WordChartPlaceholder,
	type WordCommentItem,
	type WordHeadingMeta,
	type WordMathPlaceholder,
	type WordSmartArtPlaceholder,
} from "./docx-preprocessor";
export { hydrateWordMarkers, type WordHydrationOptions, type WordHydrationStats } from "./marker-hydrator";
export { parseOdtDocument, type ParsedOdtResult } from "./odt-parser";
export { WordRenderSession, type WordSessionInit } from "./word-session";
