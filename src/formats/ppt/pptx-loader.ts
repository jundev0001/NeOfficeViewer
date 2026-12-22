import {
	buildPresentation,
	buildTextIndex,
	parseZip,
	parseZipLazyMedia,
	renderSlide,
	type PresentationData,
	type SlideHandle,
	type TextIndexEntry,
} from "@aiden0z/pptx-renderer";
import { unzipSync, zipSync, type Zippable } from "fflate";
import { CorruptedDocumentError, type OfficeExtension, type SanitizationReport } from "../../contracts/types";
import { extractAllOmmlFromXml, ommlElementToLatex, type ExtractedOmmlEquation } from "../../core/math";
import { normalizeZipPath, preprocessOoxmlPackage, resolveOoxmlTargetPath } from "../../core/ooxml";
import { revokeBlobUrls, toExactArrayBuffer, toUint8Array, utf8Decoder, utf8Encoder } from "../../utils/dom";
import {
	decryptOfficeBytesIfNeeded,
	getCompanionRelsPath,
	getDirectChildren,
	getLocalName,
	getZipText,
	indexZipEntries,
	parseXmlDoc,
	sanitizeDomSvgsAndImages,
	serializeXml,
} from "../../utils/ooxml-helpers";

export const PPT_MATH_MARKER_PREFIX = "\u27E6NEOFFICE_PPT_MATH_";
export const PPT_MATH_MARKER_SUFFIX = "\u27E7";

const DRAWINGML_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
const DRAWINGML_NS_SET = new Set([DRAWINGML_NS, "http://purl.oclc.org/ooxml/drawingml/main"]);
const A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main";
const OMML_NS_SET = new Set([
	"http://schemas.openxmlformats.org/officeDocument/2006/math",
	"http://purl.oclc.org/ooxml/officeDocument/math",
]);
const PPTX_MCE_NS = [
	"http://schemas.openxmlformats.org/presentationml/2006/main",
	"http://purl.oclc.org/ooxml/presentationml/main",
	DRAWINGML_NS,
	"http://purl.oclc.org/ooxml/drawingml/main",
	"http://schemas.openxmlformats.org/drawingml/2006/chart",
	"http://purl.oclc.org/ooxml/drawingml/chart",
	"http://schemas.openxmlformats.org/drawingml/2006/diagram",
	"http://purl.oclc.org/ooxml/drawingml/diagram",
	"http://schemas.openxmlformats.org/drawingml/2006/picture",
	"http://schemas.openxmlformats.org/officeDocument/2006/relationships",
	"http://schemas.openxmlformats.org/officeDocument/2006/math",
	"http://purl.oclc.org/ooxml/officeDocument/math",
	"http://schemas.microsoft.com/office/drawing/2008/diagram",
	A14_NS,
	"http://schemas.microsoft.com/office/drawing/2016/SVG/main",
];
const PPTX_MCE_PREFIXES = ["p", "a", "c", "dgm", "dsp", "pic", "r", "a14", "m", "asvg"];
const NATIVE_OMML = new Set([
	"oMath", "oMathPara", "oMathParaPr", "argPr", "ctrlPr", "r", "rPr", "t",
	"f", "fPr", "num", "den", "rad", "radPr", "deg", "e",
	"sSub", "sSubPr", "sSup", "sSupPr", "sSubSup", "sSubSupPr", "sub", "sup",
	"d", "dPr", "nary", "naryPr", "m", "mPr", "mr", "func", "funcPr", "fName",
]);
const OMML_PR = new Set([
	"oMathParaPr", "argPr", "ctrlPr", "rPr", "fPr", "radPr",
	"sSubPr", "sSupPr", "sSubSupPr", "dPr", "naryPr", "mPr", "funcPr",
]);

export interface PptMathPlaceholder { id: number; marker: string; latex: string; display: boolean }
export interface PptSlideModel {
	index: number;
	slideNumber: number;
	title: string;
	bodyText: string;
	speakerNotes: string;
	equations: ExtractedOmmlEquation[];
	mathPlaceholders: Map<number, PptMathPlaceholder>;
}
export interface LoadedPptDeck {
	kind: "pptx" | "ppt";
	width: number;
	height: number;
	slides: PptSlideModel[];
	sanitizationReport: SanitizationReport;
	renderSlideElement: (
		slideIndex: number,
		doc: Document,
		onNavigateSlide?: (targetSlideIndex: number) => void
	) => { element: HTMLElement; ready: Promise<void>; dispose: () => void };
	disposeDeck: () => void;
}
export interface PptLoadOptions {
	extension: OfficeExtension;
	password?: string;
	requestPassword?: (reason?: string) => Promise<string | null>;
}

function isOmmlSupportedByPptxRenderer(a14MathEl: Element): boolean {
	if (a14MathEl.namespaceURI !== A14_NS) return false;
	let hasRoot = false;
	const check = (el: Element): boolean => {
		const loc = getLocalName(el);
		if (!OMML_NS_SET.has(el.namespaceURI ?? "") || !NATIVE_OMML.has(loc)) return false;
		if (OMML_PR.has(loc)) return true;
		if (loc === "oMath" || loc === "oMathPara") hasRoot = true;
		const kids = getDirectChildren(el);
		if (loc === "r") {
			let hasText = false;
			for (const ch of kids) {
				const cNs = ch.namespaceURI ?? "";
				const cLoc = getLocalName(ch);
				if (cLoc === "rPr" && (DRAWINGML_NS_SET.has(cNs) || OMML_NS_SET.has(cNs))) continue;
				if (cLoc === "t" && OMML_NS_SET.has(cNs)) { hasText = true; continue; }
				return false;
			}
			return hasText;
		}
		if (loc === "f") {
			let hasNum = false;
			let hasDen = false;
			for (const ch of kids) {
				const cLoc = getLocalName(ch);
				if (cLoc === "fPr") {
					const val = getDirectChildren(ch).find((c) => getLocalName(c) === "type")?.getAttribute("m:val") ?? getDirectChildren(ch).find((c) => getLocalName(c) === "type")?.getAttribute("val");
					if (val && !["bar", "noBar", "skw", "lin"].includes(val)) return false;
				} else if (cLoc === "num") hasNum = true;
				else if (cLoc === "den") hasDen = true;
				if (!check(ch)) return false;
			}
			return hasNum && hasDen;
		}
		if (loc === "nary") {
			for (const ch of kids) {
				if (getLocalName(ch) === "naryPr") {
					const lim = getDirectChildren(ch).find((c) => getLocalName(c) === "limLoc");
					const val = lim?.getAttribute("m:val") ?? lim?.getAttribute("val");
					if (val && val !== "subSup" && val !== "undOvr") return false;
				}
				if (!check(ch)) return false;
			}
			return true;
		}
		return kids.every(check);
	};
	const top = getDirectChildren(a14MathEl);
	return top.length > 0 && top.every((ch) => (getLocalName(ch) === "oMath" || getLocalName(ch) === "oMathPara") && check(ch)) && hasRoot;
}

function findFirstDrawingMlRunProps(mathWrapper: Element): Element | null {
	let fallback: Element | null = null;
	for (const el of Array.from(mathWrapper.getElementsByTagName("*"))) {
		if (getLocalName(el) !== "rPr") continue;
		const ns = el.namespaceURI ?? "";
		if (!DRAWINGML_NS_SET.has(ns) && (OMML_NS_SET.has(ns) || el.tagName !== "a:rPr")) continue;
		fallback ??= el;
		if (el.hasAttribute("sz") || el.hasAttribute("b") || el.hasAttribute("u") || el.getElementsByTagName("*").length > 0) return el;
	}
	return fallback;
}

export function patchUnsupportedPptxMathInSlideXml(
	slideXml: string
): { xml: string; placeholders: Map<number, PptMathPlaceholder>; changed: boolean } {
	const placeholders = new Map<number, PptMathPlaceholder>();
	if (!slideXml.includes("oMath")) return { xml: slideXml, placeholders, changed: false };
	const doc = parseXmlDoc(slideXml);
	if (!doc) return { xml: slideXml, placeholders, changed: false };

	const a14Els = Array.from(doc.getElementsByTagName("*")).filter(
		(el) => getLocalName(el) === "m" && (el.namespaceURI === A14_NS || el.tagName === "a14:m")
	);
	let counter = 0;
	let changed = false;
	for (const mathWrapper of a14Els) {
		if (!mathWrapper.parentNode || isOmmlSupportedByPptxRenderer(mathWrapper)) continue;
		const conv = ommlElementToLatex(mathWrapper);
		if (!conv.latex) continue;
		const id = counter++;
		const marker = `${PPT_MATH_MARKER_PREFIX}${id}${PPT_MATH_MARKER_SUFFIX}`;
		placeholders.set(id, { id, marker, latex: conv.latex, display: conv.display });

		const runEl = doc.createElementNS(DRAWINGML_NS, "a:r");
		const sourceRPr = findFirstDrawingMlRunProps(mathWrapper);
		if (sourceRPr) {
			const cloned = sourceRPr.cloneNode(true) as Element;
			const italic = cloned.getAttribute("i");
			if (italic === "1" || italic === "true") cloned.removeAttribute("i");
			runEl.appendChild(cloned);
		}
		const textEl = doc.createElementNS(DRAWINGML_NS, "a:t");
		textEl.textContent = marker;
		runEl.appendChild(textEl);
		mathWrapper.parentNode.replaceChild(runEl, mathWrapper);
		changed = true;
	}
	return changed ? { xml: serializeXml(doc), placeholders, changed: true } : { xml: slideXml, placeholders, changed: false };
}

function extractSpeakerNotesText(notesXml: string): string {
	if (!/<[a-z0-9_]*:?t\b/i.test(notesXml)) return "";
	const doc = parseXmlDoc(notesXml);
	if (!doc) return "";
	const paragraphs: string[] = [];
	for (const el of Array.from(doc.getElementsByTagName("*"))) {
		if (getLocalName(el) !== "p") continue;
		let anc: Element | null = el.parentElement;
		let skip = false;
		while (anc) {
			if (getLocalName(anc) === "sp") {
				skip = Array.from(anc.getElementsByTagName("*")).some((d) => {
					const pt = getLocalName(d) === "ph" ? (d.getAttribute("type") ?? "").toLowerCase() : "";
					return pt === "sldnum" || pt === "hdr" || pt === "ftr";
				});
				break;
			}
			anc = anc.parentElement;
		}
		if (skip) continue;
		let line = "";
		for (const ch of getDirectChildren(el)) {
			const loc = getLocalName(ch);
			if (loc === "r") {
				for (const tEl of Array.from(ch.getElementsByTagName("*"))) {
					if (getLocalName(tEl) === "t") line += tEl.textContent ?? "";
				}
			} else if (loc === "br") line += "\n";
			else if (loc === "tab") line += "\t";
		}
		if (line.trim()) paragraphs.push(line.trim());
	}
	return paragraphs.join("\n").trim();
}

function findNotesPathForSlide(slidePath: string, files: ReadonlyMap<string, Uint8Array>, lowerToPath: ReadonlyMap<string, string>): string | null {
	const actualRelsPath = lowerToPath.get(getCompanionRelsPath(slidePath).toLowerCase());
	const relsXml = actualRelsPath ? getZipText(files, lowerToPath, actualRelsPath) : null;
	if (!actualRelsPath || !relsXml || !/notesslide/i.test(relsXml)) return null;
	const relsDoc = parseXmlDoc(relsXml);
	if (!relsDoc) return null;
	for (const el of Array.from(relsDoc.getElementsByTagName("*"))) {
		if (getLocalName(el) !== "Relationship") continue;
		const type = (el.getAttribute("Type") ?? "").toLowerCase();
		const target = el.getAttribute("Target") ?? "";
		if (target && (type.includes("notesslide") || /notesslides\/notesslide\d*\.xml$/i.test(target))) {
			const actual = lowerToPath.get(resolveOoxmlTargetPath(actualRelsPath, target).toLowerCase());
			if (actual) return actual;
		}
	}
	return null;
}

function extractSlideTitleFromXml(slideXml: string): string {
	if (!/title/i.test(slideXml)) return "";
	const doc = parseXmlDoc(slideXml);
	if (!doc) return "";
	for (const el of Array.from(doc.getElementsByTagName("*"))) {
		if (getLocalName(el) !== "sp") continue;
		const desc = Array.from(el.getElementsByTagName("*"));
		const isTitle = desc.some((d) => getLocalName(d) === "ph" && /^(?:title|ctrtitle)$/i.test(d.getAttribute("type") ?? ""));
		if (!isTitle) continue;
		const clean = desc.filter((d) => getLocalName(d) === "t").map((d) => d.textContent ?? "").join("").replace(/\s+/g, " ").trim();
		if (clean) return clean;
	}
	return "";
}

export const decryptPptBytesIfNeeded = (rawBytes: Uint8Array, options: PptLoadOptions): Promise<Uint8Array> =>
	decryptOfficeBytesIfNeeded(rawBytes, options);

export async function loadPptxDeck(input: ArrayBuffer | Uint8Array, options: PptLoadOptions): Promise<LoadedPptDeck> {
	const decryptedBytes = await decryptPptBytesIfNeeded(toUint8Array(input), options);
	const preprocessed = await preprocessOoxmlPackage(decryptedBytes, {
		format: options.extension,
		resolveMce: true,
		mceOptions: { supportedNamespaces: PPTX_MCE_NS, supportedPrefixes: PPTX_MCE_PREFIXES },
		upgradeSvgBlips: true,
		transcodeUnsupportedMedia: true,
	});

	let rawEntries: Record<string, Uint8Array>;
	try {
		rawEntries = unzipSync(preprocessed.data);
	} catch (error) {
		throw new CorruptedDocumentError("Failed to read preprocessed PowerPoint archive.", options.extension, error);
	}

	const { files, lowerToPath } = indexZipEntries(rawEntries);
	const equationsBySlide = new Map<string, ExtractedOmmlEquation[]>();
	const placeholdersBySlide = new Map<string, Map<number, PptMathPlaceholder>>();
	const notesBySlide = new Map<string, string>();
	const titleBySlide = new Map<string, string>();
	let zipModified = false;

	for (const [path, bytes] of Array.from(files.entries())) {
		if (!/^ppt\/slides\/slide\d+\.xml$/i.test(path)) continue;
		const slideXml = utf8Decoder.decode(bytes);
		const lowerPath = path.toLowerCase();
		if (slideXml.includes("oMath")) {
			equationsBySlide.set(lowerPath, extractAllOmmlFromXml(slideXml));
			const patched = patchUnsupportedPptxMathInSlideXml(slideXml);
			if (patched.changed) {
				files.set(path, utf8Encoder.encode(patched.xml));
				placeholdersBySlide.set(lowerPath, patched.placeholders);
				zipModified = true;
			}
		}
		const title = extractSlideTitleFromXml(slideXml);
		if (title) titleBySlide.set(lowerPath, title);
		const notesPath = findNotesPathForSlide(path, files, lowerToPath);
		const notesBytes = notesPath ? files.get(notesPath) : undefined;
		if (notesBytes) notesBySlide.set(lowerPath, extractSpeakerNotesText(utf8Decoder.decode(notesBytes)));
	}

	let finalBuffer = preprocessed.arrayBuffer;
	if (zipModified) {
		const zippable: Zippable = {};
		for (const [path, bytes] of files) zippable[path] = bytes;
		finalBuffer = toExactArrayBuffer(zipSync(zippable, { level: 6 }));
	}

	let presentation: PresentationData;
	try {
		const parsedFiles = finalBuffer.byteLength > 2 * 1024 * 1024 ? await parseZipLazyMedia(finalBuffer) : await parseZip(finalBuffer);
		presentation = buildPresentation(parsedFiles, { lazySlides: false });
	} catch (error) {
		throw new CorruptedDocumentError("Failed to parse PowerPoint presentation.", options.extension, error);
	}

	let textEntries: TextIndexEntry[] = [];
	try { textEntries = buildTextIndex(presentation); } catch { textEntries = []; }
	const textBySlide = new Map<number, string[]>();
	for (const entry of textEntries) {
		const trimmed = entry.text.trim();
		if (!trimmed) continue;
		const list = textBySlide.get(entry.slideIndex) ?? [];
		list.push(trimmed);
		textBySlide.set(entry.slideIndex, list);
	}

	const slides: PptSlideModel[] = presentation.slides.map((slideData, idx) => {
		const slideNumber = idx + 1;
		const key = normalizeZipPath(slideData.slidePath).toLowerCase();
		const textLines = textBySlide.get(idx) ?? [];
		return {
			index: idx,
			slideNumber,
			title: titleBySlide.get(key) || textLines[0]?.slice(0, 80) || `Slide ${slideNumber}`,
			bodyText: textLines.join("\n").trim(),
			speakerNotes: notesBySlide.get(key) ?? "",
			equations: equationsBySlide.get(key) ?? [],
			mathPlaceholders: placeholdersBySlide.get(key) ?? new Map<number, PptMathPlaceholder>(),
		};
	});

	const mediaUrlCache = new Map<string, string>();
	const activeHandles = new Set<SlideHandle>();
	const safeDispose = (h: SlideHandle): void => { try { h.dispose(); } catch { /* ignore */ } };

	return {
		kind: "pptx",
		width: presentation.width || 960,
		height: presentation.height || 540,
		slides,
		sanitizationReport: preprocessed.sanitizationReport,
		renderSlideElement: (slideIndex, doc, onNavigateSlide) => {
			const slideData = presentation.slides[slideIndex];
			if (!slideData) {
				const empty = doc.createElement("div");
				empty.className = "ne-ppt-empty-slide";
				empty.textContent = "Slide not found.";
				return { element: empty, ready: Promise.resolve(), dispose: () => {} };
			}
			const handle = renderSlide(presentation, slideData, {
				externalMedia: "block",
				mediaUrlCache,
				onNavigate: (target) => { if (typeof target.slideIndex === "number") onNavigateSlide?.(target.slideIndex); },
			});
			activeHandles.add(handle);
			sanitizeDomSvgsAndImages(handle.element, doc, { onlyIfSuspicious: true });
			return {
				element: handle.element,
				ready: handle.ready,
				dispose: () => { activeHandles.delete(handle); safeDispose(handle); },
			};
		},
		disposeDeck: () => {
			for (const h of Array.from(activeHandles)) safeDispose(h);
			activeHandles.clear();
			revokeBlobUrls(mediaUrlCache.values());
			mediaUrlCache.clear();
		},
	};
}
