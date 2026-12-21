import { unzipSync, zipSync, type Zippable } from "fflate";
import {
	CorruptedDocumentError,
	PasswordRequiredError,
	type DocumentOutlineItem,
	type IndexedDocumentSection,
	type OfficeExtension,
	type SanitizationReport,
} from "../../contracts/types";
import { ommlElementToLatex } from "../../core/math";
import {
	decryptOoxmlPackage,
	detectOfficeEncryption,
	normalizeZipPath,
	preprocessOoxmlPackage,
	resolveOoxmlTargetPath,
	type TranscodedMediaEntry,
} from "../../core/ooxml";
import {
	DEFAULT_OFFICE_THEME_COLORS,
	parseOoxmlChart,
	parseThemeColors,
	type OfficeThemeColors,
} from "../../core/ooxml-charts";
import { slugifyHeading } from "../../core/legacy-doc";

export const WORD_MATH_MARKER_PREFIX = "\u27E6NEOFFICE_MATH_";
export const WORD_CHART_MARKER_PREFIX = "\u27E6NEOFFICE_CHART_";
export const WORD_SMARTART_MARKER_PREFIX = "\u27E6NEOFFICE_SMARTART_";
export const WORD_MARKER_SUFFIX = "\u27E7";

const WORD_MAIN_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_NS = "http://www.w3.org/XML/1998/namespace";

const TARGET_WORD_XML_PATTERN =
	/^word\/(?:document|footnotes|endnotes|header\d*|footer\d*)\.xml$/i;

export interface WordMathPlaceholder {
	id: number;
	marker: string;
	latex: string;
	display: boolean;
}

export interface WordChartPlaceholder {
	id: number;
	marker: string;
	chartXml: string;
	title: string;
	theme: OfficeThemeColors;
}

export interface WordSmartArtPlaceholder {
	id: number;
	marker: string;
	drawingXml: string | null;
	dataXml: string | null;
	theme: OfficeThemeColors;
}

export interface WordHeadingMeta {
	id: string;
	title: string;
	level: number;
	paragraphIndex: number;
}

export interface PreparedDocxPackage {
	zipBytes: Uint8Array;
	arrayBuffer: ArrayBuffer;
	sanitizationReport: SanitizationReport;
	transcodedMedia: TranscodedMediaEntry[];
	theme: OfficeThemeColors;
	mathPlaceholders: Map<number, WordMathPlaceholder>;
	chartPlaceholders: Map<number, WordChartPlaceholder>;
	smartArtPlaceholders: Map<number, WordSmartArtPlaceholder>;
	headings: WordHeadingMeta[];
	outline: DocumentOutlineItem[];
	markdown: string;
	sections: IndexedDocumentSection[];
	title: string;
}

export interface WordDecryptionOptions {
	extension: OfficeExtension;
	password?: string;
	requestPassword?: (reason?: string) => Promise<string | null>;
}

interface ParsedRelationshipEntry {
	id: string;
	type: string;
	target: string;
	resolvedPath: string;
}

function toExactArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	const copy = new ArrayBuffer(bytes.byteLength);
	new Uint8Array(copy).set(bytes);
	return copy;
}

function getLocalName(el: Element): string {
	const raw = el.localName || el.tagName;
	const idx = raw.indexOf(":");
	return idx >= 0 ? raw.slice(idx + 1) : raw;
}

function getAttrByLocalName(el: Element, localName: string): string | null {
	const suffix = `:${localName}`;
	for (let i = 0; i < el.attributes.length; i += 1) {
		const attr = el.attributes[i];
		if (!attr) {
			continue;
		}
		if (
			attr.localName === localName ||
			attr.name === localName ||
			attr.name.endsWith(suffix)
		) {
			return attr.value;
		}
	}
	return null;
}

function getDirectChildren(parent: Element): Element[] {
	const children: Element[] = [];
	for (let i = 0; i < parent.childNodes.length; i += 1) {
		const node = parent.childNodes[i];
		if (node && node.nodeType === 1) {
			children.push(node as Element);
		}
	}
	return children;
}

function findDirectChild(parent: Element, localName: string): Element | null {
	for (let i = 0; i < parent.childNodes.length; i += 1) {
		const node = parent.childNodes[i];
		if (node && node.nodeType === 1 && getLocalName(node as Element) === localName) {
			return node as Element;
		}
	}
	return null;
}

function findFirstDescendant(root: Element, localName: string): Element | null {
	const all = root.getElementsByTagName("*");
	for (let i = 0; i < all.length; i += 1) {
		const el = all[i];
		if (el && getLocalName(el) === localName) {
			return el;
		}
	}
	return null;
}

function parseXmlDoc(xml: string): Document | null {
	const parser = new DOMParser();
	const doc = parser.parseFromString(xml, "application/xml");
	if (!doc.documentElement || doc.getElementsByTagName("parsererror").length > 0) {
		return null;
	}
	return doc;
}

function parseRelsMap(
	relsXml: string | undefined,
	relsPath: string
): Map<string, ParsedRelationshipEntry> {
	const map = new Map<string, ParsedRelationshipEntry>();
	if (!relsXml) {
		return map;
	}
	const doc = parseXmlDoc(relsXml);
	if (!doc) {
		return map;
	}
	const all = doc.getElementsByTagName("*");
	for (let i = 0; i < all.length; i += 1) {
		const el = all[i];
		if (!el || getLocalName(el) !== "Relationship") {
			continue;
		}
		const id = el.getAttribute("Id") ?? "";
		const type = el.getAttribute("Type") ?? "";
		const target = el.getAttribute("Target") ?? "";
		if (!id || !target) {
			continue;
		}
		const resolvedPath = resolveOoxmlTargetPath(relsPath, target);
		map.set(id, { id, type, target, resolvedPath });
	}
	return map;
}

function getCompanionRelsPath(partPath: string): string {
	const normalized = normalizeZipPath(partPath);
	const lastSlash = normalized.lastIndexOf("/");
	if (lastSlash >= 0) {
		const dir = normalized.slice(0, lastSlash);
		const name = normalized.slice(lastSlash + 1);
		return `${dir}/_rels/${name}.rels`;
	}
	return `_rels/${normalized}.rels`;
}

function getFileText(
	files: Map<string, Uint8Array>,
	lowerToPath: Map<string, string>,
	targetPath: string,
	decoder: TextDecoder
): string | null {
	const actual = lowerToPath.get(normalizeZipPath(targetPath).toLowerCase());
	if (!actual) {
		return null;
	}
	const bytes = files.get(actual);
	return bytes ? decoder.decode(bytes) : null;
}

function createWordMarkerRun(doc: Document, marker: string): Element {
	const run = doc.createElementNS(WORD_MAIN_NS, "w:r");
	const textEl = doc.createElementNS(WORD_MAIN_NS, "w:t");
	textEl.setAttributeNS(XML_NS, "xml:space", "preserve");
	textEl.textContent = marker;
	run.appendChild(textEl);
	return run;
}

function createWordMarkerParagraph(doc: Document, marker: string): Element {
	const p = doc.createElementNS(WORD_MAIN_NS, "w:p");
	p.appendChild(createWordMarkerRun(doc, marker));
	return p;
}

function replaceElementWithMarker(doc: Document, target: Element, marker: string): void {
	const parent = target.parentNode;
	if (!parent || parent.nodeType !== 1) {
		return;
	}
	const parentEl = parent as Element;
	const parentLocal = getLocalName(parentEl);

	if (parentLocal === "r") {
		const textEl = doc.createElementNS(WORD_MAIN_NS, "w:t");
		textEl.setAttributeNS(XML_NS, "xml:space", "preserve");
		textEl.textContent = marker;
		parentEl.replaceChild(textEl, target);
		return;
	}

	if (
		parentLocal === "p" ||
		parentLocal === "hyperlink" ||
		parentLocal === "ins" ||
		parentLocal === "fldSimple" ||
		parentLocal === "sdtContent"
	) {
		const grandParentLocal =
			parentEl.parentNode && parentEl.parentNode.nodeType === 1
				? getLocalName(parentEl.parentNode as Element)
				: "";
		if (parentLocal === "sdtContent" && grandParentLocal !== "p") {
			parentEl.replaceChild(createWordMarkerParagraph(doc, marker), target);
			return;
		}
		parentEl.replaceChild(createWordMarkerRun(doc, marker), target);
		return;
	}

	parentEl.replaceChild(createWordMarkerParagraph(doc, marker), target);
}

function findSmartArtDrawingXml(
	partRels: ReadonlyMap<string, ParsedRelationshipEntry>,
	dataPartPath: string | null,
	files: Map<string, Uint8Array>,
	lowerToPath: Map<string, string>,
	decoder: TextDecoder
): string | null {
	const dataNumMatch = dataPartPath ? /data(\d+)\.xml$/i.exec(dataPartPath) : null;
	const preferredNum = dataNumMatch?.[1];

	if (dataPartPath) {
		const dataRelsPath = getCompanionRelsPath(dataPartPath);
		const dataRelsXml = getFileText(files, lowerToPath, dataRelsPath, decoder);
		const dataRels = parseRelsMap(dataRelsXml ?? undefined, dataRelsPath);
		for (const rel of dataRels.values()) {
			if (
				rel.type.toLowerCase().includes("diagramdrawing") ||
				/diagrams\/drawing\d*\.xml$/i.test(rel.resolvedPath)
			) {
				const xml = getFileText(files, lowerToPath, rel.resolvedPath, decoder);
				if (xml) {
					return xml;
				}
			}
		}
	}

	const drawingCandidates: Array<{ path: string; num: string | undefined }> = [];
	for (const rel of partRels.values()) {
		if (
			rel.type.toLowerCase().includes("diagramdrawing") ||
			/diagrams\/drawing\d*\.xml$/i.test(rel.resolvedPath)
		) {
			const match = /drawing(\d+)\.xml$/i.exec(rel.resolvedPath);
			drawingCandidates.push({ path: rel.resolvedPath, num: match?.[1] });
		}
	}

	if (preferredNum) {
		const exact = drawingCandidates.find((c) => c.num === preferredNum);
		if (exact) {
			const xml = getFileText(files, lowerToPath, exact.path, decoder);
			if (xml) {
				return xml;
			}
		}
		const directPath = `word/diagrams/drawing${preferredNum}.xml`;
		const directXml = getFileText(files, lowerToPath, directPath, decoder);
		if (directXml) {
			return directXml;
		}
	}

	for (const candidate of drawingCandidates) {
		const xml = getFileText(files, lowerToPath, candidate.path, decoder);
		if (xml) {
			return xml;
		}
	}

	return null;
}

function parseStyleHeadingLevels(stylesXml: string | null): Map<string, number> {
	const map = new Map<string, number>();
	if (!stylesXml) {
		return map;
	}
	const doc = parseXmlDoc(stylesXml);
	if (!doc) {
		return map;
	}
	const all = doc.getElementsByTagName("*");
	for (let i = 0; i < all.length; i += 1) {
		const el = all[i];
		if (!el || getLocalName(el) !== "style") {
			continue;
		}
		const styleId = getAttrByLocalName(el, "styleId");
		if (!styleId) {
			continue;
		}
		const nameEl = findDirectChild(el, "name");
		const styleName = (nameEl ? getAttrByLocalName(nameEl, "val") : null) ?? styleId;
		const pPr = findDirectChild(el, "pPr");
		const outlineLvlEl = pPr ? findDirectChild(pPr, "outlineLvl") : null;
		const outlineLvlRaw = outlineLvlEl ? getAttrByLocalName(outlineLvlEl, "val") : null;
		if (outlineLvlRaw !== null) {
			const parsed = Number.parseInt(outlineLvlRaw, 10);
			if (Number.isFinite(parsed) && parsed >= 0 && parsed <= 5) {
				map.set(styleId.toLowerCase(), parsed + 1);
				continue;
			}
		}

		const headingMatch = /^(?:heading|제목)\s*([1-6])$/i.exec(styleName.trim());
		if (headingMatch) {
			map.set(styleId.toLowerCase(), Number.parseInt(headingMatch[1] ?? "1", 10));
		} else if (/^title$/i.test(styleName.trim())) {
			map.set(styleId.toLowerCase(), 1);
		}
	}
	return map;
}

function detectParagraphHeadingLevel(
	pEl: Element,
	styleHeadingLevels: ReadonlyMap<string, number>
): number {
	const pPr = findDirectChild(pEl, "pPr");
	if (!pPr) {
		return 0;
	}
	const outlineLvlEl = findDirectChild(pPr, "outlineLvl");
	const outlineLvlRaw = outlineLvlEl ? getAttrByLocalName(outlineLvlEl, "val") : null;
	if (outlineLvlRaw !== null) {
		const parsed = Number.parseInt(outlineLvlRaw, 10);
		if (Number.isFinite(parsed) && parsed >= 0 && parsed <= 5) {
			return parsed + 1;
		}
	}

	const pStyleEl = findDirectChild(pPr, "pStyle");
	const styleId = pStyleEl ? getAttrByLocalName(pStyleEl, "val") : null;
	if (!styleId) {
		return 0;
	}
	const normalized = styleId.trim().toLowerCase();
	const fromStyles = styleHeadingLevels.get(normalized);
	if (fromStyles) {
		return fromStyles;
	}
	const directMatch = /^(?:heading|h|제목)\s*([1-6])$/i.exec(normalized);
	if (directMatch) {
		return Number.parseInt(directMatch[1] ?? "1", 10);
	}
	if (normalized === "title") {
		return 1;
	}
	return 0;
}

function extractInlineTextAndMarkdown(
	container: Element,
	mathByMarker: ReadonlyMap<string, WordMathPlaceholder>,
	chartByMarker: ReadonlyMap<string, WordChartPlaceholder>
): { plain: string; markdown: string } {
	let plain = "";
	let markdown = "";

	const walk = (el: Element): void => {
		const local = getLocalName(el);
		if (local === "pPr" || local === "rPr" || local === "tblPr" || local === "tcPr") {
			return;
		}
		if (local === "oMathPara") {
			const res = ommlElementToLatex(el);
			if (res.latex) {
				plain += ` ${res.latex} `;
				markdown += `\n$$\n${res.latex}\n$$\n`;
			}
			return;
		}
		if (local === "oMath") {
			const res = ommlElementToLatex(el);
			if (res.latex) {
				plain += ` ${res.latex} `;
				markdown += `$${res.latex}$`;
			}
			return;
		}
		if (local === "r") {
			const rPr = findDirectChild(el, "rPr");
			const isBold = Boolean(rPr && findDirectChild(rPr, "b"));
			const isItalic = Boolean(rPr && findDirectChild(rPr, "i"));
			const isStrike = Boolean(rPr && findDirectChild(rPr, "strike"));
			let runText = "";

			for (const child of getDirectChildren(el)) {
				const childLocal = getLocalName(child);
				if (childLocal === "t" || childLocal === "delText") {
					runText += child.textContent ?? "";
				} else if (childLocal === "tab") {
					runText += "\t";
				} else if (childLocal === "br" || childLocal === "cr") {
					runText += "\n";
				}
			}

			if (!runText) {
				return;
			}

			if (runText.includes("\u27E6NEOFFICE_")) {
				const tokenPattern = /\u27E6NEOFFICE_(MATH|CHART|SMARTART)_(\d+)\u27E7/g;
				const plainReplaced = runText.replace(tokenPattern, (fullToken, kind: string) => {
					if (kind === "MATH") {
						const hit = mathByMarker.get(fullToken);
						return hit ? ` ${hit.latex} ` : fullToken;
					}
					if (kind === "CHART") {
						const hit = chartByMarker.get(fullToken);
						return hit ? ` ${hit.title || "Chart"} ` : " Chart ";
					}
					return " [Diagram] ";
				});
				const mdReplaced = runText.replace(tokenPattern, (fullToken, kind: string) => {
					if (kind === "MATH") {
						const hit = mathByMarker.get(fullToken);
						if (!hit) {
							return fullToken;
						}
						return hit.display ? `\n$$\n${hit.latex}\n$$\n` : `$${hit.latex}$`;
					}
					if (kind === "CHART") {
						const hit = chartByMarker.get(fullToken);
						return `[Chart: ${hit?.title || "Chart"}]`;
					}
					return "[SmartArt diagram]";
				});
				plain += plainReplaced;
				markdown += mdReplaced;
				return;
			}

			plain += runText;
			if (!isBold && !isItalic && !isStrike) {
				markdown += runText;
				return;
			}

			const leadMatch = /^(\s*)/.exec(runText);
			const trailMatch = /(\s*)$/.exec(runText);
			const lead = leadMatch?.[1] ?? "";
			const trail = trailMatch?.[1] ?? "";
			const core = runText.slice(lead.length, runText.length - trail.length);
			if (!core) {
				markdown += runText;
				return;
			}
			let formatted = core;
			if (isBold && isItalic) {
				formatted = `***${formatted}***`;
			} else if (isBold) {
				formatted = `**${formatted}**`;
			} else if (isItalic) {
				formatted = `*${formatted}*`;
			}
			if (isStrike) {
				formatted = `~~${formatted}~~`;
			}
			markdown += `${lead}${formatted}${trail}`;
			return;
		}

		for (const child of getDirectChildren(el)) {
			walk(child);
		}
	};

	walk(container);
	return { plain, markdown };
}

function escapeMarkdownCell(text: string): string {
	return text.replace(/\|/g, "\\|").replace(/\r?\n/g, "<br>").trim();
}

function extractDocumentStructure(
	documentDoc: Document,
	styleHeadingLevels: ReadonlyMap<string, number>,
	mathByMarker: ReadonlyMap<string, WordMathPlaceholder>,
	chartByMarker: ReadonlyMap<string, WordChartPlaceholder>,
	fallbackTitle: string
): {
	headings: WordHeadingMeta[];
	outline: DocumentOutlineItem[];
	markdown: string;
	sections: IndexedDocumentSection[];
	title: string;
} {
	const body = findFirstDescendant(documentDoc.documentElement, "body");
	if (!body) {
		return {
			headings: [],
			outline: [],
			markdown: "",
			sections: [],
			title: fallbackTitle,
		};
	}

	const usedSlugs = new Set<string>();
	const headings: WordHeadingMeta[] = [];
	const outline: DocumentOutlineItem[] = [];
	const markdownBlocks: string[] = [];
	const sections: IndexedDocumentSection[] = [];

	let currentSectionLabel = "Document";
	let currentSectionSubpath = "#page=1";
	let currentSectionText: string[] = [];
	let paragraphIndex = 0;

	const flushSection = (): void => {
		const joined = currentSectionText.join("\n").trim();
		if (joined) {
			sections.push({
				locationLabel: currentSectionLabel,
				subpath: currentSectionSubpath,
				text: joined,
			});
		}
		currentSectionText = [];
	};

	const processBlock = (el: Element): void => {
		const local = getLocalName(el);
		if (local === "p") {
			const pIdx = paragraphIndex;
			paragraphIndex += 1;
			const level = detectParagraphHeadingLevel(el, styleHeadingLevels);
			const pPr = findDirectChild(el, "pPr");
			const numPr = pPr ? findDirectChild(pPr, "numPr") : null;
			const { plain, markdown } = extractInlineTextAndMarkdown(
				el,
				mathByMarker,
				chartByMarker
			);
			const plainTrimmed = plain.replace(/\s+/g, " ").trim();
			const mdTrimmed = markdown.trim();

			if (level > 0 && plainTrimmed) {
				flushSection();
				const slug = slugifyHeading(plainTrimmed, usedSlugs);
				headings.push({
					id: slug,
					title: plainTrimmed,
					level,
					paragraphIndex: pIdx,
				});
				outline.push({
					id: slug,
					title: plainTrimmed,
					level,
					subpath: `#${slug}`,
					target: { kind: "heading", heading: slug },
				});
				currentSectionLabel = plainTrimmed;
				currentSectionSubpath = `#${slug}`;
				currentSectionText.push(plainTrimmed);
				const hashes = "#".repeat(Math.min(6, Math.max(1, level)));
				markdownBlocks.push(`${hashes} ${plainTrimmed}`);
				return;
			}

			if (plainTrimmed) {
				currentSectionText.push(plainTrimmed);
			}

			if (mdTrimmed) {
				if (numPr) {
					const ilvlEl = findDirectChild(numPr, "ilvl");
					const ilvlRaw = ilvlEl ? getAttrByLocalName(ilvlEl, "val") : "0";
					const indentLevel = Math.max(0, Number.parseInt(ilvlRaw ?? "0", 10) || 0);
					const indent = "  ".repeat(indentLevel);
					markdownBlocks.push(`${indent}- ${mdTrimmed}`);
				} else {
					markdownBlocks.push(mdTrimmed);
				}
			}
			return;
		}

		if (local === "tbl") {
			const rows = getDirectChildren(el).filter((c) => getLocalName(c) === "tr");
			if (rows.length === 0) {
				return;
			}
			const matrix: string[][] = [];
			for (const row of rows) {
				const cells = getDirectChildren(row).filter((c) => getLocalName(c) === "tc");
				const rowMd: string[] = [];
				const rowPlain: string[] = [];
				for (const cell of cells) {
					const cellParagraphs = getDirectChildren(cell).filter(
						(c) => getLocalName(c) === "p"
					);
					const cellMdParts: string[] = [];
					const cellPlainParts: string[] = [];
					for (const cellP of cellParagraphs) {
						paragraphIndex += 1;
						const extracted = extractInlineTextAndMarkdown(
							cellP,
							mathByMarker,
							chartByMarker
						);
						if (extracted.markdown.trim()) {
							cellMdParts.push(extracted.markdown.trim());
						}
						if (extracted.plain.trim()) {
							cellPlainParts.push(extracted.plain.trim());
						}
					}
					rowMd.push(escapeMarkdownCell(cellMdParts.join(" ")));
					rowPlain.push(cellPlainParts.join(" "));
				}
				if (rowPlain.some((c) => c.trim().length > 0)) {
					currentSectionText.push(rowPlain.join("\t"));
				}
				matrix.push(rowMd);
			}

			const colCount = Math.max(1, ...matrix.map((r) => r.length));
			const tableLines: string[] = [];
			for (let r = 0; r < matrix.length; r += 1) {
				const row = matrix[r] ?? [];
				const padded: string[] = [];
				for (let c = 0; c < colCount; c += 1) {
					padded.push(row[c] ?? "");
				}
				tableLines.push(`| ${padded.join(" | ")} |`);
				if (r === 0) {
					tableLines.push(`| ${Array<string>(colCount).fill("---").join(" | ")} |`);
				}
			}
			markdownBlocks.push(tableLines.join("\n"));
			return;
		}

		if (local === "sdt") {
			const sdtContent = findDirectChild(el, "sdtContent");
			if (sdtContent) {
				for (const child of getDirectChildren(sdtContent)) {
					processBlock(child);
				}
			}
		}
	};

	for (const child of getDirectChildren(body)) {
		processBlock(child);
	}

	flushSection();

	const title = headings[0]?.title || fallbackTitle;
	return {
		headings,
		outline,
		markdown: markdownBlocks.join("\n\n").replace(/\n{3,}/g, "\n\n").trim(),
		sections,
		title,
	};
}

/**
 * Checks OOXML encryption and resolves password via `context.password` or `requestPassword`,
 * throwing `PasswordRequiredError` when missing, unsupported, or incorrect.
 */
export async function decryptWordBytesIfNeeded(
	rawBytes: Uint8Array,
	options: WordDecryptionOptions
): Promise<Uint8Array> {
	const encryption = detectOfficeEncryption(rawBytes);
	if (!encryption.isEncrypted) {
		return rawBytes;
	}
	if (!encryption.decryptable) {
		throw new PasswordRequiredError(
			options.extension,
			"unsupported-encryption",
			encryption.detail
		);
	}

	let password = options.password;
	if (password === undefined && options.requestPassword) {
		const prompted = await options.requestPassword("missing");
		if (prompted !== null) {
			password = prompted;
		}
	}

	if (password === undefined) {
		throw new PasswordRequiredError(
			options.extension,
			options.password ? "incorrect" : "missing",
			encryption.detail
		);
	}

	return decryptOoxmlPackage(rawBytes, password, options.extension);
}

/**
 * Full modern Word OOXML preprocessing pipeline:
 * 1. Decrypts encrypted OOXML containers if needed.
 * 2. Runs `preprocessOoxmlPackage` (VBA/ActiveX stripping, tracking pixel blocking,
 *    MCE resolution, SVG sanitization, TIFF/EMF/WMF/DIB transcoding).
 * 3. Injects deterministic markers for `<m:oMathPara>` / `<m:oMath>`, `<c:chart>` / `<cx:chart>`,
 *    and `<dgm:relIds>` SmartArt across `document.xml`, headers, footers, footnotes, and endnotes.
 * 4. Extracts headings/outline, Markdown export, and search index sections in the same pass.
 */
export async function prepareDocxPackage(
	input: ArrayBuffer | Uint8Array,
	options: WordDecryptionOptions & { fileName?: string }
): Promise<PreparedDocxPackage> {
	const rawBytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	const decryptedBytes = await decryptWordBytesIfNeeded(rawBytes, options);

	const preprocessed = await preprocessOoxmlPackage(decryptedBytes, {
		format: options.extension,
		resolveMce: true,
		upgradeSvgBlips: true,
		transcodeUnsupportedMedia: true,
	});

	let unzipped: Record<string, Uint8Array>;
	try {
		unzipped = unzipSync(preprocessed.data);
	} catch (error) {
		throw new CorruptedDocumentError(
			"Failed to unpack preprocessed Word OOXML package.",
			options.extension,
			error
		);
	}

	const decoder = new TextDecoder("utf-8");
	const encoder = new TextEncoder();

	const files = new Map<string, Uint8Array>();
	const lowerToPath = new Map<string, string>();
	for (const [rawPath, bytes] of Object.entries(unzipped)) {
		const normalized = normalizeZipPath(rawPath);
		if (!normalized || rawPath.endsWith("/")) {
			continue;
		}
		files.set(normalized, bytes);
		lowerToPath.set(normalized.toLowerCase(), normalized);
	}

	const themeXml = getFileText(files, lowerToPath, "word/theme/theme1.xml", decoder);
	const theme = themeXml ? parseThemeColors(themeXml) : DEFAULT_OFFICE_THEME_COLORS;
	const stylesXml = getFileText(files, lowerToPath, "word/styles.xml", decoder);
	const styleHeadingLevels = parseStyleHeadingLevels(stylesXml);

	const mathPlaceholders = new Map<number, WordMathPlaceholder>();
	const chartPlaceholders = new Map<number, WordChartPlaceholder>();
	const smartArtPlaceholders = new Map<number, WordSmartArtPlaceholder>();

	const mathByMarker = new Map<string, WordMathPlaceholder>();
	const chartByMarker = new Map<string, WordChartPlaceholder>();

	let mathCounter = 0;
	let chartCounter = 0;
	let smartArtCounter = 0;

	const serializer = new XMLSerializer();
	let parsedDocumentDoc: Document | null = null;

	const targetPaths = Array.from(files.keys()).filter((path) =>
		TARGET_WORD_XML_PATTERN.test(path)
	);
	// Process document.xml first so marker IDs start deterministically in main body order.
	targetPaths.sort((a, b) => {
		const aIsDoc = a.toLowerCase() === "word/document.xml" ? 0 : 1;
		const bIsDoc = b.toLowerCase() === "word/document.xml" ? 0 : 1;
		if (aIsDoc !== bIsDoc) {
			return aIsDoc - bIsDoc;
		}
		return a.localeCompare(b);
	});

	for (const partPath of targetPaths) {
		const rawPartBytes = files.get(partPath);
		if (!rawPartBytes) {
			continue;
		}
		const xmlText = decoder.decode(rawPartBytes);
		const doc = parseXmlDoc(xmlText);
		if (!doc) {
			continue;
		}

		const relsPath = getCompanionRelsPath(partPath);
		const relsXml = getFileText(files, lowerToPath, relsPath, decoder);
		const partRels = parseRelsMap(relsXml ?? undefined, relsPath);

		let modified = false;

		// 1. Replace <m:oMathPara> and standalone <m:oMath>
		const mathTargets: Element[] = [];
		const allEls = doc.getElementsByTagName("*");
		for (let i = 0; i < allEls.length; i += 1) {
			const el = allEls[i];
			if (!el) {
				continue;
			}
			const local = getLocalName(el);
			if (local === "oMathPara") {
				mathTargets.push(el);
			} else if (local === "oMath") {
				let ancestor: Node | null = el.parentNode;
				let insidePara = false;
				while (ancestor && ancestor.nodeType === 1) {
					if (getLocalName(ancestor as Element) === "oMathPara") {
						insidePara = true;
						break;
					}
					ancestor = ancestor.parentNode;
				}
				if (!insidePara) {
					mathTargets.push(el);
				}
			}
		}

		for (const mathEl of mathTargets) {
			if (!mathEl.parentNode) {
				continue;
			}
			const converted = ommlElementToLatex(mathEl);
			if (!converted.latex) {
				continue;
			}
			const id = mathCounter;
			mathCounter += 1;
			const marker = `${WORD_MATH_MARKER_PREFIX}${id}${WORD_MARKER_SUFFIX}`;
			const placeholder: WordMathPlaceholder = {
				id,
				marker,
				latex: converted.latex,
				display: converted.display,
			};
			mathPlaceholders.set(id, placeholder);
			mathByMarker.set(marker, placeholder);
			replaceElementWithMarker(doc, mathEl, marker);
			modified = true;
		}

		// 2. Replace <w:drawing> elements containing <c:chart>, <cx:chart>, or <dgm:relIds>
		const drawingTargets: Element[] = [];
		const postMathEls = doc.getElementsByTagName("*");
		for (let i = 0; i < postMathEls.length; i += 1) {
			const el = postMathEls[i];
			if (el && getLocalName(el) === "drawing") {
				drawingTargets.push(el);
			}
		}

		for (const drawingEl of drawingTargets) {
			if (!drawingEl.parentNode) {
				continue;
			}

			const chartRefEl = findFirstDescendant(drawingEl, "chart");
			if (chartRefEl) {
				const rId = getAttrByLocalName(chartRefEl, "id");
				const rel = rId ? partRels.get(rId) : undefined;
				const chartXml = rel
					? getFileText(files, lowerToPath, rel.resolvedPath, decoder)
					: null;
				if (chartXml) {
					const parsedChart = parseOoxmlChart(chartXml, theme);
					const id = chartCounter;
					chartCounter += 1;
					const marker = `${WORD_CHART_MARKER_PREFIX}${id}${WORD_MARKER_SUFFIX}`;
					const placeholder: WordChartPlaceholder = {
						id,
						marker,
						chartXml,
						title: parsedChart?.title ?? "",
						theme,
					};
					chartPlaceholders.set(id, placeholder);
					chartByMarker.set(marker, placeholder);
					replaceElementWithMarker(doc, drawingEl, marker);
					modified = true;
					continue;
				}
			}

			const relIdsEl = findFirstDescendant(drawingEl, "relIds");
			if (relIdsEl) {
				const dmId = getAttrByLocalName(relIdsEl, "dm");
				const dmRel = dmId ? partRels.get(dmId) : undefined;
				const dataPartPath = dmRel?.resolvedPath ?? null;
				const dataXml = dataPartPath
					? getFileText(files, lowerToPath, dataPartPath, decoder)
					: null;
				const drawingXml = findSmartArtDrawingXml(
					partRels,
					dataPartPath,
					files,
					lowerToPath,
					decoder
				);

				if (drawingXml || dataXml) {
					const id = smartArtCounter;
					smartArtCounter += 1;
					const marker = `${WORD_SMARTART_MARKER_PREFIX}${id}${WORD_MARKER_SUFFIX}`;
					smartArtPlaceholders.set(id, {
						id,
						marker,
						drawingXml,
						dataXml,
						theme,
					});
					replaceElementWithMarker(doc, drawingEl, marker);
					modified = true;
				}
			}
		}

		if (partPath.toLowerCase() === "word/document.xml") {
			parsedDocumentDoc = doc;
		}

		if (modified) {
			const serialized = serializer.serializeToString(doc);
			files.set(partPath, encoder.encode(serialized));
		}
	}

	const fallbackTitle = (options.fileName ?? "Document").replace(/\.[^.]+$/, "");
	const extracted = parsedDocumentDoc
		? extractDocumentStructure(
				parsedDocumentDoc,
				styleHeadingLevels,
				mathByMarker,
				chartByMarker,
				fallbackTitle
			)
		: {
				headings: [],
				outline: [],
				markdown: "",
				sections: [],
				title: fallbackTitle,
			};

	const zippable: Zippable = {};
	for (const [path, bytes] of files.entries()) {
		zippable[path] = bytes;
	}
	const outputZip = zipSync(zippable, { level: 6 });

	return {
		zipBytes: outputZip,
		arrayBuffer: toExactArrayBuffer(outputZip),
		sanitizationReport: preprocessed.sanitizationReport,
		transcodedMedia: preprocessed.transcodedMedia,
		theme,
		mathPlaceholders,
		chartPlaceholders,
		smartArtPlaceholders,
		headings: extracted.headings,
		outline: extracted.outline,
		markdown: extracted.markdown,
		sections: extracted.sections,
		title: extracted.title,
	};
}
