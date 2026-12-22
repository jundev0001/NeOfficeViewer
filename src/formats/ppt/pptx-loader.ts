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
import {
	CorruptedDocumentError,
	PasswordRequiredError,
	type OfficeExtension,
	type SanitizationReport,
} from "../../contracts/types";
import {
	extractAllOmmlFromXml,
	ommlElementToLatex,
	type ExtractedOmmlEquation,
} from "../../core/math";
import {
	decryptOoxmlPackage,
	detectOfficeEncryption,
	normalizeZipPath,
	preprocessOoxmlPackage,
	resolveOoxmlTargetPath,
	sanitizeSvg,
} from "../../core/ooxml";

export const PPT_MATH_MARKER_PREFIX = "\u27E6NEOFFICE_PPT_MATH_";
export const PPT_MATH_MARKER_SUFFIX = "\u27E7";

const DRAWINGML_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
const DRAWINGML_NS_SET = new Set([
	DRAWINGML_NS,
	"http://purl.oclc.org/ooxml/drawingml/main",
]);
const A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main";
const OMML_NS_SET = new Set([
	"http://schemas.openxmlformats.org/officeDocument/2006/math",
	"http://purl.oclc.org/ooxml/officeDocument/math",
]);

/**
 * Namespaces natively supported by `@aiden0z/pptx-renderer@1.4.0` plus `a14` and `m`
 * so `<mc:AlternateContent><mc:Choice Requires="a14">` equation textboxes resolve
 * cleanly without dropping either normal text or equations (Issue #76).
 * Explicitly excludes `p14`/`p15` so PowerPoint media/transition fallbacks stay intact.
 */
const PPTX_MCE_SUPPORTED_NAMESPACES: readonly string[] = [
	"http://schemas.openxmlformats.org/presentationml/2006/main",
	"http://purl.oclc.org/ooxml/presentationml/main",
	"http://schemas.openxmlformats.org/drawingml/2006/main",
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
	"http://schemas.microsoft.com/office/drawing/2010/main",
	"http://schemas.microsoft.com/office/drawing/2016/SVG/main",
];

const PPTX_MCE_SUPPORTED_PREFIXES: readonly string[] = [
	"p",
	"a",
	"c",
	"dgm",
	"dsp",
	"pic",
	"r",
	"a14",
	"m",
	"asvg",
];

/**
 * Direct OMML element localNames that `@aiden0z/pptx-renderer@1.4.0` natively parses into MathML.
 * Any `<a14:m>` containing an OMML element outside this set is substituted with a deterministic
 * marker so we hydrate it into a full `createMathWidget(...)` without losing the equation.
 */
const PPTX_RENDERER_NATIVE_OMML_ELEMENTS = new Set([
	"oMath",
	"oMathPara",
	"oMathParaPr",
	"argPr",
	"ctrlPr",
	"r",
	"rPr",
	"t",
	"f",
	"fPr",
	"num",
	"den",
	"rad",
	"radPr",
	"deg",
	"e",
	"sSub",
	"sSubPr",
	"sSup",
	"sSupPr",
	"sSubSup",
	"sSubSupPr",
	"sub",
	"sup",
	"d",
	"dPr",
	"nary",
	"naryPr",
	"m",
	"mPr",
	"mr",
	"func",
	"funcPr",
	"fName",
]);

const PPTX_RENDERER_OMML_PR_CONTAINERS = new Set([
	"oMathParaPr",
	"argPr",
	"ctrlPr",
	"rPr",
	"fPr",
	"radPr",
	"sSubPr",
	"sSupPr",
	"sSubSupPr",
	"dPr",
	"naryPr",
	"mPr",
	"funcPr",
]);

export interface PptMathPlaceholder {
	id: number;
	marker: string;
	latex: string;
	display: boolean;
}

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

function parseXmlDoc(xml: string): Document | null {
	const doc = new DOMParser().parseFromString(xml, "application/xml");
	if (!doc.documentElement || doc.getElementsByTagName("parsererror").length > 0) {
		return null;
	}
	return doc;
}

function isOmmlSupportedByPptxRenderer(a14MathEl: Element): boolean {
	if (a14MathEl.namespaceURI !== A14_NS) {
		return false;
	}
	let hasOmmlRoot = false;

	const getOmmlDirectChildren = (el: Element): Element[] => {
		const out: Element[] = [];
		for (let i = 0; i < el.childNodes.length; i += 1) {
			const child = el.childNodes[i];
			if (child && child.nodeType === 1) {
				out.push(child as Element);
			}
		}
		return out;
	};

	const checkNode = (el: Element): boolean => {
		const local = getLocalName(el);
		const ns = el.namespaceURI ?? "";
		if (!OMML_NS_SET.has(ns)) {
			return false;
		}
		if (!PPTX_RENDERER_NATIVE_OMML_ELEMENTS.has(local)) {
			return false;
		}
		if (PPTX_RENDERER_OMML_PR_CONTAINERS.has(local)) {
			return true;
		}
		if (local === "oMath" || local === "oMathPara") {
			hasOmmlRoot = true;
		}

		const children = getOmmlDirectChildren(el);

		if (local === "r") {
			let hasText = false;
			for (const childEl of children) {
				const childNs = childEl.namespaceURI ?? "";
				const childLocal = getLocalName(childEl);
				if (childLocal === "rPr" && DRAWINGML_NS_SET.has(childNs)) {
					continue;
				}
				if (OMML_NS_SET.has(childNs) && childLocal === "rPr") {
					continue;
				}
				if (OMML_NS_SET.has(childNs) && childLocal === "t") {
					hasText = true;
					continue;
				}
				return false;
			}
			return hasText;
		}

		if (local === "f") {
			let hasNum = false;
			let hasDen = false;
			for (const childEl of children) {
				const childLocal = getLocalName(childEl);
				if (childLocal === "fPr") {
					const typeEl = getOmmlDirectChildren(childEl).find(
						(c) => getLocalName(c) === "type"
					);
					const val = typeEl?.getAttribute("m:val") ?? typeEl?.getAttribute("val");
					if (val && !["bar", "noBar", "skw", "lin"].includes(val)) {
						return false;
					}
				} else if (childLocal === "num") {
					hasNum = true;
				} else if (childLocal === "den") {
					hasDen = true;
				}
				if (!checkNode(childEl)) {
					return false;
				}
			}
			return hasNum && hasDen;
		}

		if (local === "nary") {
			for (const childEl of children) {
				if (getLocalName(childEl) === "naryPr") {
					const limLocEl = getOmmlDirectChildren(childEl).find(
						(c) => getLocalName(c) === "limLoc"
					);
					const val = limLocEl?.getAttribute("m:val") ?? limLocEl?.getAttribute("val");
					if (val && val !== "subSup" && val !== "undOvr") {
						return false;
					}
				}
				if (!checkNode(childEl)) {
					return false;
				}
			}
			return true;
		}

		for (const childEl of children) {
			if (!checkNode(childEl)) {
				return false;
			}
		}
		return true;
	};

	const topChildren = getOmmlDirectChildren(a14MathEl);
	if (topChildren.length === 0) {
		return false;
	}
	for (const childEl of topChildren) {
		const childLocal = getLocalName(childEl);
		if (childLocal !== "oMath" && childLocal !== "oMathPara") {
			return false;
		}
		if (!checkNode(childEl)) {
			return false;
		}
	}

	return hasOmmlRoot;
}

function findFirstDrawingMlRunProps(mathWrapper: Element): Element | null {
	const descendants = mathWrapper.getElementsByTagName("*");
	let fallbackRPr: Element | null = null;
	for (let i = 0; i < descendants.length; i += 1) {
		const el = descendants[i];
		if (!el || getLocalName(el) !== "rPr") {
			continue;
		}
		const ns = el.namespaceURI ?? "";
		const isDrawingMl =
			DRAWINGML_NS_SET.has(ns) || (!OMML_NS_SET.has(ns) && el.tagName === "a:rPr");
		if (!isDrawingMl) {
			continue;
		}
		if (!fallbackRPr) {
			fallbackRPr = el;
		}
		const hasStyle =
			el.hasAttribute("sz") ||
			el.hasAttribute("b") ||
			el.hasAttribute("u") ||
			el.getElementsByTagName("*").length > 0;
		if (hasStyle) {
			return el;
		}
	}
	return fallbackRPr;
}

export function patchUnsupportedPptxMathInSlideXml(
	slideXml: string
): { xml: string; placeholders: Map<number, PptMathPlaceholder>; changed: boolean } {
	const placeholders = new Map<number, PptMathPlaceholder>();
	if (!slideXml.includes("oMath")) {
		return { xml: slideXml, placeholders, changed: false };
	}

	const doc = parseXmlDoc(slideXml);
	if (!doc) {
		return { xml: slideXml, placeholders, changed: false };
	}

	const a14MathElements: Element[] = [];
	const all = doc.getElementsByTagName("*");
	for (let i = 0; i < all.length; i += 1) {
		const el = all[i];
		if (!el) {
			continue;
		}
		if (
			getLocalName(el) === "m" &&
			(el.namespaceURI === A14_NS || el.tagName === "a14:m")
		) {
			a14MathElements.push(el);
		}
	}

	let counter = 0;
	let changed = false;

	for (const mathWrapper of a14MathElements) {
		if (!mathWrapper.parentNode) {
			continue;
		}
		if (isOmmlSupportedByPptxRenderer(mathWrapper)) {
			continue;
		}
		const converted = ommlElementToLatex(mathWrapper);
		if (!converted.latex) {
			continue;
		}

		const id = counter;
		counter += 1;
		const marker = `${PPT_MATH_MARKER_PREFIX}${id}${PPT_MATH_MARKER_SUFFIX}`;
		placeholders.set(id, {
			id,
			marker,
			latex: converted.latex,
			display: converted.display,
		});

		const runEl = doc.createElementNS(DRAWINGML_NS, "a:r");
		const sourceRPr = findFirstDrawingMlRunProps(mathWrapper);
		if (sourceRPr) {
			const clonedRPr = sourceRPr.cloneNode(true) as Element;
			const italicAttr = clonedRPr.getAttribute("i");
			if (italicAttr === "1" || italicAttr === "true") {
				clonedRPr.removeAttribute("i");
			}
			runEl.appendChild(clonedRPr);
		}
		const textEl = doc.createElementNS(DRAWINGML_NS, "a:t");
		textEl.textContent = marker;
		runEl.appendChild(textEl);
		mathWrapper.parentNode.replaceChild(runEl, mathWrapper);
		changed = true;
	}

	if (!changed) {
		return { xml: slideXml, placeholders, changed: false };
	}

	return {
		xml: new XMLSerializer().serializeToString(doc),
		placeholders,
		changed: true,
	};
}

function extractSpeakerNotesText(notesXml: string): string {
	const doc = parseXmlDoc(notesXml);
	if (!doc) {
		return "";
	}
	const paragraphs: string[] = [];
	const all = doc.getElementsByTagName("*");
	for (let i = 0; i < all.length; i += 1) {
		const el = all[i];
		if (!el || getLocalName(el) !== "p") {
			continue;
		}
		// Skip slide-number placeholder shapes (nvSpPr -> nvPr -> ph type="sldNum")
		let ancestor: Element | null = el.parentElement;
		let isSlideNumShape = false;
		while (ancestor) {
			if (getLocalName(ancestor) === "sp") {
				const phs = ancestor.getElementsByTagName("*");
				for (let j = 0; j < phs.length; j += 1) {
					const candidate = phs[j];
					if (candidate && getLocalName(candidate) === "ph") {
						const phType = (candidate.getAttribute("type") ?? "").toLowerCase();
						if (phType === "sldnum" || phType === "hdr" || phType === "ftr") {
							isSlideNumShape = true;
						}
					}
				}
				break;
			}
			ancestor = ancestor.parentElement;
		}
		if (isSlideNumShape) {
			continue;
		}

		let line = "";
		for (let c = 0; c < el.childNodes.length; c += 1) {
			const child = el.childNodes[c];
			if (!child || child.nodeType !== 1) {
				continue;
			}
			const childEl = child as Element;
			const local = getLocalName(childEl);
			if (local === "r") {
				const texts = childEl.getElementsByTagName("*");
				for (let tIdx = 0; tIdx < texts.length; tIdx += 1) {
					const tEl = texts[tIdx];
					if (tEl && getLocalName(tEl) === "t") {
						line += tEl.textContent ?? "";
					}
				}
			} else if (local === "br") {
				line += "\n";
			} else if (local === "tab") {
				line += "\t";
			}
		}
		const trimmed = line.trim();
		if (trimmed) {
			paragraphs.push(trimmed);
		}
	}
	return paragraphs.join("\n").trim();
}

function findNotesPathForSlide(
	slidePath: string,
	files: ReadonlyMap<string, Uint8Array>,
	lowerToPath: ReadonlyMap<string, string>,
	decoder: TextDecoder
): string | null {
	const relsPath = getCompanionRelsPath(slidePath);
	const actualRelsPath = lowerToPath.get(relsPath.toLowerCase());
	if (!actualRelsPath) {
		return null;
	}
	const relsBytes = files.get(actualRelsPath);
	if (!relsBytes) {
		return null;
	}
	const relsDoc = parseXmlDoc(decoder.decode(relsBytes));
	if (!relsDoc) {
		return null;
	}
	const all = relsDoc.getElementsByTagName("*");
	for (let i = 0; i < all.length; i += 1) {
		const el = all[i];
		if (!el || getLocalName(el) !== "Relationship") {
			continue;
		}
		const type = (el.getAttribute("Type") ?? "").toLowerCase();
		const target = el.getAttribute("Target") ?? "";
		if (
			target &&
			(type.includes("notesslide") || /notesslides\/notesslide\d*\.xml$/i.test(target))
		) {
			const resolved = resolveOoxmlTargetPath(actualRelsPath, target);
			const actual = lowerToPath.get(resolved.toLowerCase());
			if (actual) {
				return actual;
			}
		}
	}
	return null;
}

function extractSlideTitleFromXml(slideXml: string, fallbackTitle: string): string {
	const doc = parseXmlDoc(slideXml);
	if (!doc) {
		return fallbackTitle;
	}
	const all = doc.getElementsByTagName("*");
	for (let i = 0; i < all.length; i += 1) {
		const el = all[i];
		if (!el || getLocalName(el) !== "sp") {
			continue;
		}
		let isTitle = false;
		const descendants = el.getElementsByTagName("*");
		for (let j = 0; j < descendants.length; j += 1) {
			const d = descendants[j];
			if (d && getLocalName(d) === "ph") {
				const type = (d.getAttribute("type") ?? "").toLowerCase();
				if (type === "title" || type === "ctrtitle") {
					isTitle = true;
					break;
				}
			}
		}
		if (isTitle) {
			let titleText = "";
			for (let j = 0; j < descendants.length; j += 1) {
				const d = descendants[j];
				if (d && getLocalName(d) === "t") {
					titleText += d.textContent ?? "";
				}
			}
			const clean = titleText.replace(/\s+/g, " ").trim();
			if (clean) {
				return clean;
			}
		}
	}
	return fallbackTitle;
}

function sanitizeRenderedSlideElement(el: HTMLElement, doc: Document): void {
	const svgs = Array.from(el.querySelectorAll("svg"));
	const serializer = new XMLSerializer();
	const parser = new DOMParser();

	for (const svg of svgs) {
		const serialized = serializer.serializeToString(svg);
		if (!/<script|on\w+\s*=|javascript:/i.test(serialized)) {
			continue;
		}
		const cleaned = sanitizeSvg(serialized);
		const parsed = parser.parseFromString(cleaned, "image/svg+xml");
		if (parsed.documentElement && parsed.documentElement.localName.toLowerCase() === "svg") {
			const imported = doc.importNode(parsed.documentElement, true);
			svg.parentNode?.replaceChild(imported, svg);
		}
	}

	const imgs = el.querySelectorAll("img");
	for (let i = 0; i < imgs.length; i += 1) {
		const img = imgs[i];
		if (!img) {
			continue;
		}
		img.classList.add("ne-preserve-color");
		const src = img.getAttribute("src") ?? "";
		if (/^https?:\/\//i.test(src.trim())) {
			img.removeAttribute("src");
		}
	}
}

export async function decryptPptBytesIfNeeded(
	rawBytes: Uint8Array,
	options: PptLoadOptions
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
 * Loads modern PowerPoint OOXML packages (`.pptx`, `.pptm`, `.ppsx`, `.potx`, `.potm`)
 * through `preprocessOoxmlPackage` (with Issue #76 `a14` MCE preservation) and `@aiden0z/pptx-renderer`.
 */
export async function loadPptxDeck(
	input: ArrayBuffer | Uint8Array,
	options: PptLoadOptions
): Promise<LoadedPptDeck> {
	const rawBytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	const decryptedBytes = await decryptPptBytesIfNeeded(rawBytes, options);

	const preprocessed = await preprocessOoxmlPackage(decryptedBytes, {
		format: options.extension,
		resolveMce: true,
		mceOptions: {
			supportedNamespaces: PPTX_MCE_SUPPORTED_NAMESPACES,
			supportedPrefixes: PPTX_MCE_SUPPORTED_PREFIXES,
		},
		upgradeSvgBlips: true,
		transcodeUnsupportedMedia: true,
	});

	let rawEntries: Record<string, Uint8Array>;
	try {
		rawEntries = unzipSync(preprocessed.data);
	} catch (error) {
		throw new CorruptedDocumentError(
			"Failed to read preprocessed PowerPoint archive.",
			options.extension,
			error
		);
	}

	const decoder = new TextDecoder("utf-8");
	const encoder = new TextEncoder();

	const files = new Map<string, Uint8Array>();
	const lowerToPath = new Map<string, string>();
	for (const [rawPath, bytes] of Object.entries(rawEntries)) {
		const normalized = normalizeZipPath(rawPath);
		if (!normalized || rawPath.endsWith("/")) {
			continue;
		}
		files.set(normalized, bytes);
		lowerToPath.set(normalized.toLowerCase(), normalized);
	}

	const equationsBySlidePath = new Map<string, ExtractedOmmlEquation[]>();
	const placeholdersBySlidePath = new Map<string, Map<number, PptMathPlaceholder>>();
	const notesBySlidePath = new Map<string, string>();
	const titleBySlidePath = new Map<string, string>();

	let zipModified = false;
	for (const [path, bytes] of Array.from(files.entries())) {
		if (!/^ppt\/slides\/slide\d+\.xml$/i.test(path)) {
			continue;
		}
		const slideXml = decoder.decode(bytes);
		const lowerPath = path.toLowerCase();

		equationsBySlidePath.set(lowerPath, extractAllOmmlFromXml(slideXml));
		titleBySlidePath.set(lowerPath, extractSlideTitleFromXml(slideXml, ""));

		const notesPath = findNotesPathForSlide(path, files, lowerToPath, decoder);
		if (notesPath) {
			const notesBytes = files.get(notesPath);
			if (notesBytes) {
				notesBySlidePath.set(lowerPath, extractSpeakerNotesText(decoder.decode(notesBytes)));
			}
		}

		const patched = patchUnsupportedPptxMathInSlideXml(slideXml);
		if (patched.changed) {
			files.set(path, encoder.encode(patched.xml));
			placeholdersBySlidePath.set(lowerPath, patched.placeholders);
			zipModified = true;
		}
	}

	let finalBuffer = preprocessed.arrayBuffer;
	if (zipModified) {
		const zippable: Zippable = {};
		for (const [path, bytes] of files.entries()) {
			zippable[path] = bytes;
		}
		finalBuffer = toExactArrayBuffer(zipSync(zippable, { level: 6 }));
	}

	let presentation: PresentationData;
	try {
		const parsedFiles =
			finalBuffer.byteLength > 2 * 1024 * 1024
				? await parseZipLazyMedia(finalBuffer)
				: await parseZip(finalBuffer);
		presentation = buildPresentation(parsedFiles, { lazySlides: false });
	} catch (error) {
		throw new CorruptedDocumentError(
			"Failed to parse PowerPoint presentation.",
			options.extension,
			error
		);
	}

	let textEntries: TextIndexEntry[] = [];
	try {
		textEntries = buildTextIndex(presentation);
	} catch {
		textEntries = [];
	}

	const textBySlideIndex = new Map<number, string[]>();
	for (const entry of textEntries) {
		const list = textBySlideIndex.get(entry.slideIndex) ?? [];
		const trimmed = entry.text.trim();
		if (trimmed) {
			list.push(trimmed);
		}
		textBySlideIndex.set(entry.slideIndex, list);
	}

	const slides: PptSlideModel[] = presentation.slides.map((slideData, idx) => {
		const slideNumber = idx + 1;
		const key = normalizeZipPath(slideData.slidePath).toLowerCase();
		const textLines = textBySlideIndex.get(idx) ?? [];
		const fallbackTitle = textLines[0]?.slice(0, 80) || `Slide ${slideNumber}`;
		const title = titleBySlidePath.get(key) || fallbackTitle;
		const bodyText = textLines.join("\n").trim();
		const speakerNotes = notesBySlidePath.get(key) ?? "";
		const equations = equationsBySlidePath.get(key) ?? [];
		const mathPlaceholders =
			placeholdersBySlidePath.get(key) ?? new Map<number, PptMathPlaceholder>();

		return {
			index: idx,
			slideNumber,
			title,
			bodyText,
			speakerNotes,
			equations,
			mathPlaceholders,
		};
	});

	const mediaUrlCache = new Map<string, string>();
	const activeHandles = new Set<SlideHandle>();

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
				empty.classList.add("ne-ppt-empty-slide");
				empty.textContent = "Slide not found.";
				return {
					element: empty,
					ready: Promise.resolve(),
					dispose: () => {},
				};
			}

			const handle = renderSlide(presentation, slideData, {
				externalMedia: "block",
				mediaUrlCache,
				onNavigate: (target) => {
					if (typeof target.slideIndex === "number" && onNavigateSlide) {
						onNavigateSlide(target.slideIndex);
					}
				},
			});
			activeHandles.add(handle);
			sanitizeRenderedSlideElement(handle.element, doc);

			return {
				element: handle.element,
				ready: handle.ready,
				dispose: () => {
					activeHandles.delete(handle);
					try {
						handle.dispose();
					} catch {
						// Ignore already-disposed handle errors.
					}
				},
			};
		},
		disposeDeck: () => {
			for (const handle of Array.from(activeHandles)) {
				try {
					handle.dispose();
				} catch {
					// Ignore disposal errors.
				}
			}
			activeHandles.clear();
			for (const url of mediaUrlCache.values()) {
				if (
					url.startsWith("blob:") &&
					typeof URL !== "undefined" &&
					typeof URL.revokeObjectURL === "function"
				) {
					try {
						URL.revokeObjectURL(url);
					} catch {
						// Ignore revoke errors.
					}
				}
			}
			mediaUrlCache.clear();
		},
	};
}
