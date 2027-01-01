import { zipSync, type Zippable } from "fflate";
import {
	CorruptedDocumentError,
	type DocumentOutlineItem,
	type IndexedDocumentSection,
	type OfficeExtension,
	type SanitizationReport,
} from "../../contracts/types";
import { slugifyHeading } from "../../core/legacy-doc";
import { ommlElementToLatex } from "../../core/math";
import {
	extractWordEmbeddedFontFaces,
	preprocessOoxmlPackage,
	type EmbeddedOoxmlFontFace,
	type TranscodedMediaEntry,
} from "../../core/ooxml";
import { DEFAULT_OFFICE_THEME_COLORS, parseOoxmlChart, parseThemeColors, type OfficeThemeColors } from "../../core/ooxml-charts";
import { clamp, escapeMarkdownTableCell, toExactArrayBuffer, toUint8Array, utf8Decoder, utf8Encoder } from "../../utils/dom";
import {
	decryptOfficeBytesIfNeeded,
	findDirectChild,
	findFirstDescendant,
	getAttrByLocalName,
	getCompanionRelsPath,
	getDirectChildren,
	getLocalName,
	getZipText,
	parseRelsMap,
	parseXmlDoc,
	serializeXml,
	type OoxmlRelEntry,
} from "../../utils/ooxml-helpers";

export const WORD_MATH_MARKER_PREFIX = "\u27E6NEOFFICE_MATH_";
export const WORD_CHART_MARKER_PREFIX = "\u27E6NEOFFICE_CHART_";
export const WORD_SMARTART_MARKER_PREFIX = "\u27E6NEOFFICE_SMARTART_";
export const WORD_MARKER_SUFFIX = "\u27E7";

const WORD_MAIN_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const XML_NS = "http://www.w3.org/XML/1998/namespace";
const TARGET_WORD_XML_RE = /^word\/(?:document|footnotes|endnotes|header\d*|footer\d*)\.xml$/i;
const MARKER_TOKEN_RE = /\u27E6NEOFFICE_(MATH|CHART|SMARTART)_(\d+)\u27E7/g;
const INLINE_PARENT_LOCALS = new Set(["p", "hyperlink", "ins", "fldSimple", "sdtContent"]);

export interface WordMathPlaceholder { id: number; marker: string; latex: string; display: boolean }
export interface WordChartPlaceholder { id: number; marker: string; chartXml: string; title: string; theme: OfficeThemeColors }
export interface WordSmartArtPlaceholder { id: number; marker: string; drawingXml: string | null; dataXml: string | null; theme: OfficeThemeColors }
export interface WordHeadingMeta { id: string; title: string; level: number; paragraphIndex: number }
export interface WordCommentItem { id: string; author: string; date: string; text: string; anchorText?: string }
export interface PreparedDocxPackage {
	zipBytes: Uint8Array;
	arrayBuffer: ArrayBuffer;
	sanitizationReport: SanitizationReport;
	transcodedMedia: TranscodedMediaEntry[];
	embeddedFontFaces: EmbeddedOoxmlFontFace[];
	theme: OfficeThemeColors;
	mathPlaceholders: Map<number, WordMathPlaceholder>;
	chartPlaceholders: Map<number, WordChartPlaceholder>;
	smartArtPlaceholders: Map<number, WordSmartArtPlaceholder>;
	headings: WordHeadingMeta[];
	outline: DocumentOutlineItem[];
	comments: WordCommentItem[];
	markdown: string;
	sections: IndexedDocumentSection[];
	title: string;
}
export interface WordDecryptionOptions {
	extension: OfficeExtension;
	password?: string;
	requestPassword?: (reason?: string) => Promise<string | null>;
}

function createMarkerText(doc: Document, marker: string): Element {
	const tEl = doc.createElementNS(WORD_MAIN_NS, "w:t");
	tEl.setAttributeNS(XML_NS, "xml:space", "preserve");
	tEl.textContent = marker;
	return tEl;
}

function createMarkerRun(doc: Document, marker: string): Element {
	const run = doc.createElementNS(WORD_MAIN_NS, "w:r");
	run.appendChild(createMarkerText(doc, marker));
	return run;
}

function createMarkerParagraph(doc: Document, marker: string): Element {
	const p = doc.createElementNS(WORD_MAIN_NS, "w:p");
	p.appendChild(createMarkerRun(doc, marker));
	return p;
}

function replaceElementWithMarker(doc: Document, target: Element, marker: string): void {
	const parent = target.parentNode;
	if (!parent || parent.nodeType !== 1) return;
	const parentEl = parent as Element;
	const parentLocal = getLocalName(parentEl);
	if (parentLocal === "r") {
		parentEl.replaceChild(createMarkerText(doc, marker), target);
	} else if (INLINE_PARENT_LOCALS.has(parentLocal)) {
		const gpLocal = parentEl.parentNode?.nodeType === 1 ? getLocalName(parentEl.parentNode as Element) : "";
		parentEl.replaceChild(parentLocal === "sdtContent" && gpLocal !== "p" ? createMarkerParagraph(doc, marker) : createMarkerRun(doc, marker), target);
	} else {
		parentEl.replaceChild(createMarkerParagraph(doc, marker), target);
	}
}

function readOutlineLevel(pPr: Element | null): number {
	const el = pPr ? findDirectChild(pPr, "outlineLvl") : null;
	const raw = el ? getAttrByLocalName(el, "val") : null;
	if (raw === null) return 0;
	const parsed = Number.parseInt(raw, 10);
	return Number.isFinite(parsed) && parsed >= 0 && parsed <= 5 ? parsed + 1 : 0;
}

function findSmartArtDrawingXml(
	partRels: ReadonlyMap<string, OoxmlRelEntry>,
	dataPartPath: string | null,
	files: ReadonlyMap<string, Uint8Array>,
	lowerToPath: ReadonlyMap<string, string>
): string | null {
	const isDiagramDrawing = (rel: OoxmlRelEntry): boolean =>
		rel.type.toLowerCase().includes("diagramdrawing") || /diagrams\/drawing\d*\.xml$/i.test(rel.resolvedPath);
	if (dataPartPath) {
		const dataRelsPath = getCompanionRelsPath(dataPartPath);
		for (const rel of parseRelsMap(getZipText(files, lowerToPath, dataRelsPath), dataRelsPath).values()) {
			if (isDiagramDrawing(rel)) {
				const xml = getZipText(files, lowerToPath, rel.resolvedPath);
				if (xml) return xml;
			}
		}
	}
	const candidates = Array.from(partRels.values()).filter(isDiagramDrawing).map((rel) => ({ path: rel.resolvedPath, num: /drawing(\d+)\.xml$/i.exec(rel.resolvedPath)?.[1] }));
	const preferredNum = dataPartPath ? /data(\d+)\.xml$/i.exec(dataPartPath)?.[1] : undefined;
	if (preferredNum) {
		const exact = candidates.find((c) => c.num === preferredNum);
		const xml = (exact ? getZipText(files, lowerToPath, exact.path) : null) ?? getZipText(files, lowerToPath, `word/diagrams/drawing${preferredNum}.xml`);
		if (xml) return xml;
	}
	for (const c of candidates) {
		const xml = getZipText(files, lowerToPath, c.path);
		if (xml) return xml;
	}
	return null;
}

function parseStyleHeadingLevels(stylesXml: string | null): Map<string, number> {
	const map = new Map<string, number>();
	if (!stylesXml || !stylesXml.includes("style")) return map;
	const doc = parseXmlDoc(stylesXml);
	if (!doc) return map;
	for (const el of Array.from(doc.getElementsByTagName("*"))) {
		if (getLocalName(el) !== "style") continue;
		const styleId = getAttrByLocalName(el, "styleId");
		if (!styleId) continue;
		const lvl = readOutlineLevel(findDirectChild(el, "pPr"));
		if (lvl > 0) { map.set(styleId.toLowerCase(), lvl); continue; }
		const nameEl = findDirectChild(el, "name");
		const styleName = ((nameEl ? getAttrByLocalName(nameEl, "val") : null) ?? styleId).trim();
		const hm = /^(?:heading|제목)\s*([1-6])$/i.exec(styleName);
		if (hm) map.set(styleId.toLowerCase(), Number.parseInt(hm[1] ?? "1", 10));
		else if (/^title$/i.test(styleName)) map.set(styleId.toLowerCase(), 1);
	}
	return map;
}

function detectParagraphHeadingLevel(pEl: Element, styleLevels: ReadonlyMap<string, number>): number {
	const pPr = findDirectChild(pEl, "pPr");
	if (!pPr) return 0;
	const direct = readOutlineLevel(pPr);
	if (direct > 0) return direct;
	const pStyleEl = findDirectChild(pPr, "pStyle");
	const norm = (pStyleEl ? getAttrByLocalName(pStyleEl, "val") : null)?.trim().toLowerCase();
	if (!norm) return 0;
	const fromStyles = styleLevels.get(norm);
	if (fromStyles) return fromStyles;
	const dm = /^(?:heading|h|제목)\s*([1-6])$/i.exec(norm);
	return dm ? Number.parseInt(dm[1] ?? "1", 10) : norm === "title" ? 1 : 0;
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
		if (
			local === "pPr" ||
			local === "rPr" ||
			local === "tblPr" ||
			local === "tcPr" ||
			local === "del" ||
			local === "moveFrom" ||
			local === "delText"
		) return;
		if (local === "oMathPara" || local === "oMath") {
			const res = ommlElementToLatex(el);
			if (res.latex) {
				plain += ` ${res.latex} `;
				markdown += local === "oMathPara" ? `\n$$\n${res.latex}\n$$\n` : `$${res.latex}$`;
			}
			return;
		}
		if (local === "r") {
			const rPr = findDirectChild(el, "rPr");
			const isBold = Boolean(rPr && findDirectChild(rPr, "b"));
			const isItalic = Boolean(rPr && findDirectChild(rPr, "i"));
			const isStrike = Boolean(rPr && findDirectChild(rPr, "strike"));
			let runText = "";
			for (const ch of getDirectChildren(el)) {
				const cl = getLocalName(ch);
				if (cl === "t") runText += ch.textContent ?? "";
				else if (cl === "tab") runText += "\t";
				else if (cl === "br" || cl === "cr") runText += "\n";
			}
			if (!runText) return;
			if (runText.includes("\u27E6NEOFFICE_")) {
				plain += runText.replace(MARKER_TOKEN_RE, (tok, kind: string) =>
					kind === "MATH" ? (mathByMarker.has(tok) ? ` ${mathByMarker.get(tok)!.latex} ` : tok)
						: kind === "CHART" ? ` ${chartByMarker.get(tok)?.title || "Chart"} ` : " [Diagram] "
				);
				markdown += runText.replace(MARKER_TOKEN_RE, (tok, kind: string) => {
					if (kind === "MATH") {
						const hit = mathByMarker.get(tok);
						return !hit ? tok : hit.display ? `\n$$\n${hit.latex}\n$$\n` : `$${hit.latex}$`;
					}
					return kind === "CHART" ? `[Chart: ${chartByMarker.get(tok)?.title || "Chart"}]` : "[SmartArt diagram]";
				});
				return;
			}
			plain += runText;
			if (!isBold && !isItalic && !isStrike) { markdown += runText; return; }
			const lead = /^(\s*)/.exec(runText)?.[1] ?? "";
			const trail = /(\s*)$/.exec(runText)?.[1] ?? "";
			const core = runText.slice(lead.length, runText.length - trail.length);
			if (!core) { markdown += runText; return; }
			let fmt = isBold && isItalic ? `***${core}***` : isBold ? `**${core}**` : isItalic ? `*${core}*` : core;
			if (isStrike) fmt = `~~${fmt}~~`;
			markdown += `${lead}${fmt}${trail}`;
			return;
		}
		for (const ch of getDirectChildren(el)) walk(ch);
	};
	walk(container);
	return { plain, markdown };
}

function extractDocumentStructure(
	documentDoc: Document,
	styleHeadingLevels: ReadonlyMap<string, number>,
	mathByMarker: ReadonlyMap<string, WordMathPlaceholder>,
	chartByMarker: ReadonlyMap<string, WordChartPlaceholder>,
	fallbackTitle: string
) {
	const body = findFirstDescendant(documentDoc.documentElement, "body");
	if (!body) return { headings: [], outline: [], markdown: "", sections: [], title: fallbackTitle };

	const usedSlugs = new Set<string>();
	const headings: WordHeadingMeta[] = [];
	const outline: DocumentOutlineItem[] = [];
	const mdBlocks: string[] = [];
	const sections: IndexedDocumentSection[] = [];
	let curLabel = "Document";
	let curSubpath = "#page=1";
	let curText: string[] = [];
	let paragraphIndex = 0;

	const flush = (): void => {
		const joined = curText.join("\n").trim();
		if (joined) sections.push({ locationLabel: curLabel, subpath: curSubpath, text: joined });
		curText = [];
	};

	const processBlock = (el: Element): void => {
		const local = getLocalName(el);
		if (local === "p") {
			const pIdx = paragraphIndex++;
			const level = detectParagraphHeadingLevel(el, styleHeadingLevels);
			const numPr = findDirectChild(el, "pPr") ? findDirectChild(findDirectChild(el, "pPr")!, "numPr") : null;
			const { plain, markdown } = extractInlineTextAndMarkdown(el, mathByMarker, chartByMarker);
			const plainTrimmed = plain.replace(/\s+/g, " ").trim();
			const mdTrimmed = markdown.trim();
			if (level > 0 && plainTrimmed) {
				flush();
				const slug = slugifyHeading(plainTrimmed, usedSlugs);
				headings.push({ id: slug, title: plainTrimmed, level, paragraphIndex: pIdx });
				outline.push({ id: slug, title: plainTrimmed, level, subpath: `#${slug}`, target: { kind: "heading", heading: slug } });
				curLabel = plainTrimmed;
				curSubpath = `#${slug}`;
				curText.push(plainTrimmed);
				mdBlocks.push(`${"#".repeat(clamp(level, 1, 6))} ${plainTrimmed}`);
				return;
			}
			if (plainTrimmed) curText.push(plainTrimmed);
			if (mdTrimmed) {
				if (numPr) {
					const ilvl = findDirectChild(numPr, "ilvl");
					mdBlocks.push(`${"  ".repeat(Math.max(0, Number.parseInt((ilvl ? getAttrByLocalName(ilvl, "val") : "0") ?? "0", 10) || 0))}- ${mdTrimmed}`);
				} else mdBlocks.push(mdTrimmed);
			}
		} else if (local === "tbl") {
			const rows = getDirectChildren(el).filter((c) => getLocalName(c) === "tr");
			if (rows.length === 0) return;
			const matrix: string[][] = [];
			for (const row of rows) {
				const rowMd: string[] = [];
				const rowPlain: string[] = [];
				for (const cell of getDirectChildren(row).filter((c) => getLocalName(c) === "tc")) {
					const cMd: string[] = [];
					const cPlain: string[] = [];
					for (const cellP of getDirectChildren(cell).filter((c) => getLocalName(c) === "p")) {
						paragraphIndex += 1;
						const ext = extractInlineTextAndMarkdown(cellP, mathByMarker, chartByMarker);
						if (ext.markdown.trim()) cMd.push(ext.markdown.trim());
						if (ext.plain.trim()) cPlain.push(ext.plain.trim());
					}
					rowMd.push(escapeMarkdownTableCell(cMd.join(" ")));
					rowPlain.push(cPlain.join(" "));
				}
				if (rowPlain.some((c) => c.trim())) curText.push(rowPlain.join("\t"));
				matrix.push(rowMd);
			}
			const colCount = Math.max(1, ...matrix.map((r) => r.length));
			mdBlocks.push(matrix.flatMap((row, r) => {
				const line = `| ${Array.from({ length: colCount }, (_, c) => row[c] ?? "").join(" | ")} |`;
				return r === 0 ? [line, `| ${Array<string>(colCount).fill("---").join(" | ")} |`] : [line];
			}).join("\n"));
		} else if (local === "sdt") {
			const sdtContent = findDirectChild(el, "sdtContent");
			if (sdtContent) for (const ch of getDirectChildren(sdtContent)) processBlock(ch);
		}
	};

	for (const ch of getDirectChildren(body)) processBlock(ch);
	flush();
	return { headings, outline, markdown: mdBlocks.join("\n\n").replace(/\n{3,}/g, "\n\n").trim(), sections, title: headings[0]?.title || fallbackTitle };
}

const EMPTY_WORD_MATH_MAP: ReadonlyMap<string, WordMathPlaceholder> = new Map();
const EMPTY_WORD_CHART_MAP: ReadonlyMap<string, WordChartPlaceholder> = new Map();
const MAX_COMMENT_ANCHOR_LENGTH = 240;

function normalizeCommentParagraphText(raw: string): string {
	return raw
		.replace(/\r\n?/g, "\n")
		.split("\n")
		.map((line) => line.replace(/[ \t]+/g, " ").trim())
		.filter(Boolean)
		.join("\n");
}

function normalizeCommentAnchorText(raw: string): string {
	const collapsed = raw.replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim();
	if (collapsed.length <= MAX_COMMENT_ANCHOR_LENGTH) return collapsed;
	return collapsed.slice(0, MAX_COMMENT_ANCHOR_LENGTH).trim();
}

export function extractDocxCommentAnchorsFromXml(documentXml: string): Map<string, string> {
	const anchors = new Map<string, string>();
	if (!documentXml || (!documentXml.includes("commentRangeStart") && !documentXml.includes("commentReference"))) {
		return anchors;
	}
	const doc = parseXmlDoc(documentXml);
	if (!doc) return anchors;

	const root = findFirstDescendant(doc.documentElement, "body") ?? doc.documentElement;
	const openIds = new Set<string>();

	const walkParagraph = (pEl: Element): void => {
		const associatedIds = new Set<string>(openIds);
		const nestedParagraphs: Element[] = [];
		const textParts: string[] = [];

		const scan = (el: Element, skipText: boolean): void => {
			for (const child of getDirectChildren(el)) {
				const local = getLocalName(child);
				if (local === "p") {
					nestedParagraphs.push(child);
					continue;
				}
				if (local === "commentRangeStart") {
					const id = (getAttrByLocalName(child, "id") ?? "").trim();
					if (id) {
						openIds.add(id);
						associatedIds.add(id);
					}
					continue;
				}
				if (local === "commentRangeEnd") {
					const id = (getAttrByLocalName(child, "id") ?? "").trim();
					if (id) {
						associatedIds.add(id);
						openIds.delete(id);
					}
					continue;
				}
				if (local === "commentReference") {
					const id = (getAttrByLocalName(child, "id") ?? "").trim();
					if (id) associatedIds.add(id);
					continue;
				}
				if (
					local === "pPr" ||
					local === "rPr" ||
					local === "tblPr" ||
					local === "tcPr" ||
					local === "instrText" ||
					local === "fldData" ||
					local === "oMath" ||
					local === "oMathPara"
				) {
					continue;
				}
				const childSkipText = skipText || local === "del" || local === "moveFrom" || local === "delText";
				if (!childSkipText) {
					if (local === "t") {
						textParts.push(child.textContent ?? "");
						continue;
					}
					if (local === "tab" || local === "br" || local === "cr") {
						textParts.push(" ");
						continue;
					}
				}
				scan(child, childSkipText);
			}
		};

		scan(pEl, false);
		const text = normalizeCommentAnchorText(textParts.join(""));
		if (text) {
			for (const id of associatedIds) {
				if (!anchors.has(id)) anchors.set(id, text);
			}
		}
		for (const nestedP of nestedParagraphs) {
			walkParagraph(nestedP);
		}
	};

	const walkContainer = (el: Element): void => {
		for (const child of getDirectChildren(el)) {
			const local = getLocalName(child);
			if (local === "p") {
				walkParagraph(child);
			} else if (local === "commentRangeStart") {
				const id = (getAttrByLocalName(child, "id") ?? "").trim();
				if (id) openIds.add(id);
			} else if (local === "commentRangeEnd") {
				const id = (getAttrByLocalName(child, "id") ?? "").trim();
				if (id) openIds.delete(id);
			} else if (local !== "pPr" && local !== "rPr" && local !== "tblPr" && local !== "tcPr" && local !== "sectPr") {
				walkContainer(child);
			}
		}
	};

	walkContainer(root);
	return anchors;
}

export function extractDocxCommentsFromXml(xml: string): WordCommentItem[] {
	if (!xml || !xml.includes("comment")) return [];
	const doc = parseXmlDoc(xml);
	if (!doc) return [];

	const comments: WordCommentItem[] = [];
	const commentEls = Array.from(doc.getElementsByTagName("*")).filter((el) => getLocalName(el) === "comment");
	for (let i = 0; i < commentEls.length; i += 1) {
		const commentEl = commentEls[i];
		if (!commentEl) continue;

		const paragraphs: string[] = [];
		const collectParagraphs = (el: Element): void => {
			const local = getLocalName(el);
			if (local === "del" || local === "moveFrom" || local === "delText") return;
			if (local === "p") {
				const { plain } = extractInlineTextAndMarkdown(el, EMPTY_WORD_MATH_MAP, EMPTY_WORD_CHART_MAP);
				const cleaned = normalizeCommentParagraphText(plain);
				if (cleaned) paragraphs.push(cleaned);
				return;
			}
			for (const child of getDirectChildren(el)) collectParagraphs(child);
		};
		for (const child of getDirectChildren(commentEl)) collectParagraphs(child);

		let text = paragraphs.join("\n");
		if (!text) {
			const { plain } = extractInlineTextAndMarkdown(commentEl, EMPTY_WORD_MATH_MAP, EMPTY_WORD_CHART_MAP);
			text = normalizeCommentParagraphText(plain);
		}
		if (!text) continue;

		const id = (getAttrByLocalName(commentEl, "id") ?? "").trim() || String(i);
		const author = (getAttrByLocalName(commentEl, "author") ?? getAttrByLocalName(commentEl, "initials") ?? "").trim();
		const date = (getAttrByLocalName(commentEl, "date") ?? "").trim();
		comments.push({ id, author, date, text });
	}
	return comments;
}

export const decryptWordBytesIfNeeded = (rawBytes: Uint8Array, options: WordDecryptionOptions): Promise<Uint8Array> =>
	decryptOfficeBytesIfNeeded(rawBytes, options);

export async function prepareDocxPackage(
	input: ArrayBuffer | Uint8Array,
	options: WordDecryptionOptions & { fileName?: string }
): Promise<PreparedDocxPackage> {
	const decryptedBytes = await decryptWordBytesIfNeeded(toUint8Array(input), options);
	const preprocessed = await preprocessOoxmlPackage(decryptedBytes, {
		format: options.extension,
		resolveMce: true,
		upgradeSvgBlips: true,
		transcodeUnsupportedMedia: true,
		skipRepack: true,
	});

	const files = preprocessed.entries;
	const lowerToPath = preprocessed.lowerToPath;
	if (!files || !lowerToPath) {
		throw new CorruptedDocumentError("Failed to unpack preprocessed Word OOXML package.", options.extension);
	}
	const embeddedFontFaces = extractWordEmbeddedFontFaces(files, lowerToPath);
	const themeXml = getZipText(files, lowerToPath, "word/theme/theme1.xml");
	const theme = themeXml ? parseThemeColors(themeXml) : DEFAULT_OFFICE_THEME_COLORS;
	const styleHeadingLevels = parseStyleHeadingLevels(getZipText(files, lowerToPath, "word/styles.xml"));

	const mathPlaceholders = new Map<number, WordMathPlaceholder>();
	const chartPlaceholders = new Map<number, WordChartPlaceholder>();
	const smartArtPlaceholders = new Map<number, WordSmartArtPlaceholder>();
	const mathByMarker = new Map<string, WordMathPlaceholder>();
	const chartByMarker = new Map<string, WordChartPlaceholder>();
	let mathCounter = 0;
	let chartCounter = 0;
	let smartArtCounter = 0;
	let parsedDocumentDoc: Document | null = null;
	let mainDocumentXml: string | null = null;

	const targetPaths = Array.from(files.keys())
		.filter((p) => TARGET_WORD_XML_RE.test(p))
		.sort((a, b) => (a.toLowerCase() === "word/document.xml" ? 0 : 1) - (b.toLowerCase() === "word/document.xml" ? 0 : 1) || a.localeCompare(b));

	for (const partPath of targetPaths) {
		const rawBytes = files.get(partPath);
		if (!rawBytes) continue;
		const isMainDoc = partPath.toLowerCase() === "word/document.xml";
		const xmlText = utf8Decoder.decode(rawBytes);
		if (isMainDoc) mainDocumentXml = xmlText;
		const hasMath = xmlText.includes("oMath");
		const hasDiagramOrChart = xmlText.includes("drawing") && (xmlText.includes("chart") || xmlText.includes("relIds"));
		if (!isMainDoc && !hasMath && !hasDiagramOrChart) continue;

		const doc = parseXmlDoc(xmlText);
		if (!doc) continue;
		let modified = false;

		if (hasMath) {
			const mathTargets: Element[] = [];
			for (const el of Array.from(doc.getElementsByTagName("*"))) {
				const loc = getLocalName(el);
				if (loc === "oMathPara") mathTargets.push(el);
				else if (loc === "oMath") {
					let anc: Node | null = el.parentNode;
					let insidePara = false;
					while (anc && anc.nodeType === 1) {
						if (getLocalName(anc as Element) === "oMathPara") { insidePara = true; break; }
						anc = anc.parentNode;
					}
					if (!insidePara) mathTargets.push(el);
				}
			}
			for (const mathEl of mathTargets) {
				if (!mathEl.parentNode) continue;
				const conv = ommlElementToLatex(mathEl);
				if (!conv.latex) continue;
				const id = mathCounter++;
				const marker = `${WORD_MATH_MARKER_PREFIX}${id}${WORD_MARKER_SUFFIX}`;
				const ph: WordMathPlaceholder = { id, marker, latex: conv.latex, display: conv.display };
				mathPlaceholders.set(id, ph);
				mathByMarker.set(marker, ph);
				replaceElementWithMarker(doc, mathEl, marker);
				modified = true;
			}
		}

		if (hasDiagramOrChart) {
			const relsPath = getCompanionRelsPath(partPath);
			const partRels = parseRelsMap(getZipText(files, lowerToPath, relsPath), relsPath);
			for (const drawingEl of Array.from(doc.getElementsByTagName("*")).filter((el) => getLocalName(el) === "drawing")) {
				if (!drawingEl.parentNode) continue;
				const chartRef = findFirstDescendant(drawingEl, "chart");
				const chartRel = chartRef ? partRels.get(getAttrByLocalName(chartRef, "id") ?? "") : undefined;
				const chartXml = chartRel ? getZipText(files, lowerToPath, chartRel.resolvedPath) : null;
				if (chartXml) {
					const id = chartCounter++;
					const marker = `${WORD_CHART_MARKER_PREFIX}${id}${WORD_MARKER_SUFFIX}`;
					const ph: WordChartPlaceholder = { id, marker, chartXml, title: parseOoxmlChart(chartXml, theme)?.title ?? "", theme };
					chartPlaceholders.set(id, ph);
					chartByMarker.set(marker, ph);
					replaceElementWithMarker(doc, drawingEl, marker);
					modified = true;
					continue;
				}
				const relIdsEl = findFirstDescendant(drawingEl, "relIds");
				if (relIdsEl) {
					const dataPartPath = partRels.get(getAttrByLocalName(relIdsEl, "dm") ?? "")?.resolvedPath ?? null;
					const dataXml = dataPartPath ? getZipText(files, lowerToPath, dataPartPath) : null;
					const drawingXml = findSmartArtDrawingXml(partRels, dataPartPath, files, lowerToPath);
					if (drawingXml || dataXml) {
						const id = smartArtCounter++;
						const marker = `${WORD_SMARTART_MARKER_PREFIX}${id}${WORD_MARKER_SUFFIX}`;
						smartArtPlaceholders.set(id, { id, marker, drawingXml, dataXml, theme });
						replaceElementWithMarker(doc, drawingEl, marker);
						modified = true;
					}
				}
			}
		}

		if (isMainDoc) parsedDocumentDoc = doc;
		if (modified) files.set(partPath, utf8Encoder.encode(serializeXml(doc)));
	}

	const fallbackTitle = (options.fileName ?? "Document").replace(/\.[^.]+$/, "");
	const extracted = parsedDocumentDoc
		? extractDocumentStructure(parsedDocumentDoc, styleHeadingLevels, mathByMarker, chartByMarker, fallbackTitle)
		: { headings: [], outline: [], markdown: "", sections: [], title: fallbackTitle };
	const commentsXml = getZipText(files, lowerToPath, "word/comments.xml");
	const rawComments = commentsXml ? extractDocxCommentsFromXml(commentsXml) : [];
	const commentAnchors =
		rawComments.length > 0 && mainDocumentXml
			? extractDocxCommentAnchorsFromXml(mainDocumentXml)
			: new Map<string, string>();
	const comments = rawComments.map((comment) => {
		const anchorText = commentAnchors.get(comment.id);
		return anchorText ? { ...comment, anchorText } : comment;
	});

	const zippable: Zippable = {};
	for (const [p, b] of files) zippable[p] = b;
	const zipBytes = zipSync(zippable, { level: 0 });
	const arrayBuffer = toExactArrayBuffer(zipBytes);

	return {
		zipBytes,
		arrayBuffer,
		sanitizationReport: preprocessed.sanitizationReport,
		transcodedMedia: preprocessed.transcodedMedia,
		embeddedFontFaces,
		theme,
		mathPlaceholders,
		chartPlaceholders,
		smartArtPlaceholders,
		comments,
		...extracted,
	};
}
