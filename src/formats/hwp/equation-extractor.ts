import type { HwpDocument } from "@rhwp/core";
import * as CFB from "cfb";
import { inflateSync, unzipSync } from "fflate";
import { hwpEquationToLatex } from "../../core/math";
import { isCfbContainer, isZipContainer } from "../../core/media";

const HWPTAG_PARA_HEADER = 66;
const HWPTAG_EQEDIT = 88;
const HWPX_SECTION_PATH_PATTERN = /^contents\/section(\d*)\.xml$/i;
const HWP_BODY_SECTION_PATTERN = /bodytext\/section(\d+)$/i;

export interface RawExtractedHwpEquation {
	script: string;
	sectionIndex: number;
	paraIndex?: number;
}

export interface HwpEquationBounds {
	x: number;
	y: number;
	w: number;
	h: number;
}

export interface HwpExtractedEquation {
	id: string;
	pageIndex: number;
	script: string;
	latex: string;
	display: boolean;
	sectionIndex?: number;
	paraIndex?: number;
	controlIndex?: number;
	bounds?: HwpEquationBounds;
}

export interface HwpTableCellLayout {
	x: number;
	y: number;
	w: number;
	h: number;
	row: number;
	col: number;
	rowSpan: number;
	colSpan: number;
	cellIdx: number;
}

export interface HwpPageControlItem {
	type: string;
	x: number;
	y: number;
	w: number;
	h: number;
	secIdx?: number;
	paraIdx?: number;
	controlIdx?: number;
	cellIdx?: number;
	cellParaIdx?: number;
	rowCount?: number;
	colCount?: number;
	cells?: HwpTableCellLayout[];
}

interface PageControlLayoutPayload {
	controls?: HwpPageControlItem[];
}

interface EquationPropertiesPayload {
	script?: string;
	fontSize?: number;
	color?: number;
	baseline?: number;
	fontName?: string;
}

interface PageOfPositionPayload {
	ok?: boolean;
	page?: number;
}

interface PositionOfPagePayload {
	ok?: boolean;
	sec?: number;
	para?: number;
}

interface PageSectionInfoPayload {
	sectionIndex?: number;
}

const utf8Decoder = new TextDecoder("utf-8");

const DISPLAY_SCRIPT_KEYWORDS =
	/\b(?:MATRIX|PMATRIX|BMATRIX|DMATRIX|VMATRIX|CASES|EQALIGN|PILE|LPILE|CPILE|RPILE)\b/i;

function decodeUtf16LeSlice(bytes: Uint8Array, byteOffset: number, charCount: number): string {
	const availableChars = Math.min(charCount, Math.floor((bytes.byteLength - byteOffset) / 2));
	if (availableChars <= 0) {
		return "";
	}
	const view = new DataView(bytes.buffer, bytes.byteOffset + byteOffset, availableChars * 2);
	let result = "";
	for (let i = 0; i < availableChars; i += 1) {
		result += String.fromCharCode(view.getUint16(i * 2, true));
	}
	return result;
}

export function shouldUseDisplayMath(
	script: string,
	latex: string,
	bounds?: HwpEquationBounds
): boolean {
	if (script.includes("#") || DISPLAY_SCRIPT_KEYWORDS.test(script)) {
		return true;
	}
	if (latex.includes("\\begin{")) {
		return true;
	}
	if (bounds && bounds.h >= 42) {
		return true;
	}
	return false;
}

export function parsePageControlLayout(doc: HwpDocument, pageIndex: number): HwpPageControlItem[] {
	try {
		const raw = doc.getPageControlLayout(pageIndex);
		if (!raw) {
			return [];
		}
		const parsed = JSON.parse(raw) as PageControlLayoutPayload;
		return Array.isArray(parsed.controls) ? parsed.controls : [];
	} catch {
		return [];
	}
}

/**
 * Checks whether an HWP 5.0 CFB binary is flagged as a view-only distribution document
 * (`FileHeader` property bit 2 = `0x04`).
 */
export function isHwpDistributionDocument(bytes: Uint8Array): boolean {
	if (!isCfbContainer(bytes)) {
		return false;
	}
	try {
		const container = CFB.read(bytes, { type: "array" });
		const headerEntry = CFB.find(container, "FileHeader");
		if (!headerEntry || !headerEntry.content) {
			return false;
		}
		const headerBytes = Uint8Array.from(headerEntry.content);
		if (headerBytes.byteLength < 40) {
			return false;
		}
		const flags = new DataView(
			headerBytes.buffer,
			headerBytes.byteOffset,
			headerBytes.byteLength
		).getUint32(36, true);
		return (flags & 0x04) !== 0;
	} catch {
		return false;
	}
}

function collectEquationScriptsFromElement(root: Element): string[] {
	const scripts: string[] = [];
	const pushFromEquation = (eqEl: Element): void => {
		const children = eqEl.getElementsByTagName("*");
		for (let j = 0; j < children.length; j += 1) {
			const child = children[j];
			if (child && child.localName.toLowerCase() === "script") {
				const script = (child.textContent ?? "").trim();
				if (script.length > 0) {
					scripts.push(script);
				}
				break;
			}
		}
	};

	if (root.localName.toLowerCase() === "equation") {
		pushFromEquation(root);
		return scripts;
	}

	const descendants = root.getElementsByTagName("*");
	for (let i = 0; i < descendants.length; i += 1) {
		const el = descendants[i];
		if (el && el.localName.toLowerCase() === "equation") {
			pushFromEquation(el);
		}
	}
	return scripts;
}

/**
 * Extracts raw Hancom equation scripts with top-level section/paragraph ownership from
 * OWPML `.hwpx` `Contents/section*.xml` `<hp:equation><hp:script>...</hp:script></hp:equation>` nodes.
 */
export function extractEquationsWithLocationFromHwpxBytes(
	bytes: Uint8Array
): RawExtractedHwpEquation[] {
	if (!isZipContainer(bytes)) {
		return [];
	}
	let entries: Record<string, Uint8Array>;
	try {
		entries = unzipSync(bytes);
	} catch {
		return [];
	}

	const sectionKeys = Object.keys(entries)
		.filter((name) => HWPX_SECTION_PATH_PATTERN.test(name.replace(/\\/g, "/")))
		.sort((a, b) => {
			const numA = Number.parseInt(HWPX_SECTION_PATH_PATTERN.exec(a)?.[1] ?? "0", 10) || 0;
			const numB = Number.parseInt(HWPX_SECTION_PATH_PATTERN.exec(b)?.[1] ?? "0", 10) || 0;
			return numA - numB;
		});

	const extracted: RawExtractedHwpEquation[] = [];
	const parser = new DOMParser();

	for (let sectionOrderIdx = 0; sectionOrderIdx < sectionKeys.length; sectionOrderIdx += 1) {
		const key = sectionKeys[sectionOrderIdx];
		if (!key) {
			continue;
		}
		// Section numbers can be sparse. Layout coordinates use the stored number.
		const sectionIndex = Number(HWPX_SECTION_PATH_PATTERN.exec(key.replace(/\\/g, "/"))?.[1]);
		if (!Number.isSafeInteger(sectionIndex)) continue;
		const rawSection = entries[key];
		if (!rawSection || rawSection.byteLength === 0) {
			continue;
		}
		const xmlText = utf8Decoder.decode(rawSection);
		const xmlDoc = parser.parseFromString(xmlText, "application/xml");
		if (xmlDoc.getElementsByTagName("parsererror").length > 0) {
			continue;
		}
		const rootEl = xmlDoc.documentElement;
		if (!rootEl) {
			continue;
		}

		let topParaIdx = 0;
		let sawTopLevelParagraph = false;
		const sectionStartCount = extracted.length;
		for (let i = 0; i < rootEl.childNodes.length; i += 1) {
			const node = rootEl.childNodes[i];
			if (!node || node.nodeType !== 1) {
				continue;
			}
			const childEl = node as Element;
			if (childEl.localName.toLowerCase() === "p") {
				sawTopLevelParagraph = true;
				const scripts = collectEquationScriptsFromElement(childEl);
				for (const script of scripts) {
					extracted.push({
						script,
						sectionIndex,
						paraIndex: topParaIdx,
					});
				}
				topParaIdx += 1;
			} else {
				const scripts = collectEquationScriptsFromElement(childEl);
				for (const script of scripts) {
					extracted.push({
						script,
						sectionIndex,
						paraIndex: topParaIdx > 0 ? topParaIdx - 1 : 0,
					});
				}
			}
		}

		if (!sawTopLevelParagraph && extracted.length === sectionStartCount) {
			const scripts = collectEquationScriptsFromElement(rootEl);
			for (const script of scripts) {
				extracted.push({
					script,
					sectionIndex,
				});
			}
		}
	}

	return extracted;
}

/**
 * Extracts raw Hancom equation scripts from OWPML `.hwpx` `Contents/section*.xml`
 * `<hp:equation><hp:script>...</hp:script></hp:equation>` nodes.
 */
export function extractEquationsFromHwpxBytes(bytes: Uint8Array): string[] {
	return extractEquationsWithLocationFromHwpxBytes(bytes).map((item) => item.script);
}

/**
 * Extracts raw Hancom equation scripts with top-level section/paragraph ownership directly
 * from HWP 5.0 CFB `BodyText/Section*` `HWPTAG_EQEDIT` (tag 88) binary records.
 */
export function extractEquationsWithLocationFromHwpCfbBytes(
	bytes: Uint8Array
): RawExtractedHwpEquation[] {
	if (!isCfbContainer(bytes)) {
		return [];
	}
	let container: CFB.CFB$Container;
	try {
		container = CFB.read(bytes, { type: "array" });
	} catch {
		return [];
	}

	const headerEntry = CFB.find(container, "FileHeader");
	let isCompressed = true;
	if (headerEntry?.content) {
		const headerBytes = Uint8Array.from(headerEntry.content);
		if (headerBytes.byteLength >= 40) {
			const flags = new DataView(
				headerBytes.buffer,
				headerBytes.byteOffset,
				headerBytes.byteLength
			).getUint32(36, true);
			isCompressed = (flags & 0x01) !== 0;
			const isEncrypted = (flags & 0x02) !== 0;
			const isDistribution = (flags & 0x04) !== 0;
			// Encrypted and view-only distribution streams require WASM-side decryption first.
			if (isEncrypted || isDistribution) {
				return [];
			}
		}
	}

	const sectionPaths = container.FullPaths.filter((path) => HWP_BODY_SECTION_PATTERN.test(path)).sort(
		(a, b) => {
			const numA = Number.parseInt(HWP_BODY_SECTION_PATTERN.exec(a)?.[1] ?? "0", 10) || 0;
			const numB = Number.parseInt(HWP_BODY_SECTION_PATTERN.exec(b)?.[1] ?? "0", 10) || 0;
			return numA - numB;
		}
	);

	const extracted: RawExtractedHwpEquation[] = [];
	for (let sectionOrderIdx = 0; sectionOrderIdx < sectionPaths.length; sectionOrderIdx += 1) {
		const path = sectionPaths[sectionOrderIdx];
		if (!path) {
			continue;
		}
		const sectionIndex = Number(HWP_BODY_SECTION_PATTERN.exec(path)?.[1]);
		if (!Number.isSafeInteger(sectionIndex)) continue;
		const entry = CFB.find(container, path);
		if (!entry?.content) {
			continue;
		}
		const rawStream = Uint8Array.from(entry.content);
		let streamBytes: Uint8Array;
		try {
			streamBytes = isCompressed ? inflateSync(rawStream) : rawStream;
		} catch {
			continue;
		}

		const view = new DataView(
			streamBytes.buffer,
			streamBytes.byteOffset,
			streamBytes.byteLength
		);
		let offset = 0;
		let topParaIdx = -1;
		while (offset + 4 <= streamBytes.byteLength) {
			const header = view.getUint32(offset, true);
			offset += 4;
			const tagId = header & 0x3ff;
			const level = (header >>> 10) & 0x3ff;
			let size = (header >>> 20) & 0xfff;
			if (size === 0xfff) {
				if (offset + 4 > streamBytes.byteLength) {
					break;
				}
				size = view.getUint32(offset, true);
				offset += 4;
			}
			if (offset + size > streamBytes.byteLength) {
				break;
			}

			if (tagId === HWPTAG_PARA_HEADER && level === 0) {
				topParaIdx += 1;
			}

			if (tagId === HWPTAG_EQEDIT && size >= 6) {
				const charLen = view.getUint16(offset + 4, true);
				if (charLen > 0 && 6 + charLen * 2 <= size) {
					const script = decodeUtf16LeSlice(streamBytes, offset + 6, charLen).trim();
					if (script.length > 0) {
						extracted.push({
							script,
							sectionIndex,
							paraIndex: topParaIdx >= 0 ? topParaIdx : undefined,
						});
					}
				}
			}

			offset += size;
		}
	}

	return extracted;
}

/**
 * Extracts raw Hancom equation scripts directly from HWP 5.0 CFB `BodyText/Section*`
 * `HWPTAG_EQEDIT` (tag 88) binary records.
 */
export function extractEquationsFromHwpCfbBytes(bytes: Uint8Array): string[] {
	return extractEquationsWithLocationFromHwpCfbBytes(bytes).map((item) => item.script);
}

/**
 * Extracts raw Hancom equation scripts with location metadata from either `.hwpx` ZIP XML or `.hwp` CFB streams.
 */
export function extractEquationsWithLocationFromRawBytes(
	bytes: Uint8Array
): RawExtractedHwpEquation[] {
	if (isZipContainer(bytes)) {
		return extractEquationsWithLocationFromHwpxBytes(bytes);
	}
	if (isCfbContainer(bytes)) {
		return extractEquationsWithLocationFromHwpCfbBytes(bytes);
	}
	return [];
}

/**
 * Extracts raw Hancom equation scripts from either `.hwpx` ZIP XML or `.hwp` CFB streams.
 */
export function extractEquationsFromRawBytes(bytes: Uint8Array): string[] {
	return extractEquationsWithLocationFromRawBytes(bytes).map((item) => item.script);
}

function queryPageOfPosition(
	doc: HwpDocument,
	pageCount: number,
	sectionIndex: number,
	paraIndex: number
): number | null {
	const candidate = doc as unknown as {
		getPageOfPosition?: (sec: number, para: number) => string;
	};
	if (typeof candidate.getPageOfPosition !== "function") {
		return null;
	}
	try {
		const raw = candidate.getPageOfPosition(sectionIndex, paraIndex);
		const parsed = JSON.parse(raw) as PageOfPositionPayload;
		if (
			parsed.ok !== false &&
			typeof parsed.page === "number" &&
			Number.isInteger(parsed.page) &&
			parsed.page >= 0 &&
			parsed.page < pageCount
		) {
			return parsed.page;
		}
	} catch {
		return null;
	}
	return null;
}

interface PageOwnershipIndex {
	pageStarts: Array<{ pageIndex: number; sec: number; para: number }>;
	firstPageBySection: Map<number, number>;
}

function buildPageOwnershipIndex(doc: HwpDocument, pageCount: number): PageOwnershipIndex {
	const pageStarts: Array<{ pageIndex: number; sec: number; para: number }> = [];
	const firstPageBySection = new Map<number, number>();
	const docLike = doc as unknown as {
		getPositionOfPage?: (page: number) => string;
		getPageInfo?: (page: number) => string;
	};

	for (let p = 0; p < pageCount; p += 1) {
		if (typeof docLike.getPositionOfPage === "function") {
			try {
				const pos = JSON.parse(docLike.getPositionOfPage(p)) as PositionOfPagePayload;
				if (
					pos.ok !== false &&
					typeof pos.sec === "number" &&
					Number.isInteger(pos.sec) &&
					typeof pos.para === "number" &&
					Number.isInteger(pos.para)
				) {
					pageStarts.push({ pageIndex: p, sec: pos.sec, para: pos.para });
					if (!firstPageBySection.has(pos.sec)) {
						firstPageBySection.set(pos.sec, p);
					}
				}
			} catch {
				// Ignore page position lookup failures.
			}
		}

		if (typeof docLike.getPageInfo === "function") {
			try {
				const info = JSON.parse(docLike.getPageInfo(p)) as PageSectionInfoPayload;
				if (
					typeof info.sectionIndex === "number" &&
					Number.isInteger(info.sectionIndex) &&
					!firstPageBySection.has(info.sectionIndex)
				) {
					firstPageBySection.set(info.sectionIndex, p);
				}
			} catch {
				// Ignore page info lookup failures.
			}
		}
	}

	return { pageStarts, firstPageBySection };
}

function resolveRawEquationPageIndex(
	doc: HwpDocument,
	pageCount: number,
	rawEq: RawExtractedHwpEquation,
	controlPagesBySecPara: ReadonlyMap<string, number>,
	ownershipIndex: PageOwnershipIndex
): number {
	if (pageCount <= 1) {
		return 0;
	}

	if (rawEq.paraIndex !== undefined) {
		const exactFromWasm = queryPageOfPosition(
			doc,
			pageCount,
			rawEq.sectionIndex,
			rawEq.paraIndex
		);
		if (exactFromWasm !== null) {
			return exactFromWasm;
		}

		const fromControl = controlPagesBySecPara.get(`${rawEq.sectionIndex}:${rawEq.paraIndex}`);
		if (fromControl !== undefined && fromControl >= 0 && fromControl < pageCount) {
			return fromControl;
		}

		let matchedPage: number | null = null;
		for (const start of ownershipIndex.pageStarts) {
			if (
				start.sec < rawEq.sectionIndex ||
				(start.sec === rawEq.sectionIndex && start.para <= rawEq.paraIndex)
			) {
				matchedPage = start.pageIndex;
			} else if (start.sec > rawEq.sectionIndex) {
				break;
			}
		}
		if (matchedPage !== null) {
			return matchedPage;
		}
	}

	const fromSectionStart = queryPageOfPosition(doc, pageCount, rawEq.sectionIndex, 0);
	if (fromSectionStart !== null) {
		return fromSectionStart;
	}

	const fromSectionInfo = ownershipIndex.firstPageBySection.get(rawEq.sectionIndex);
	if (fromSectionInfo !== undefined && fromSectionInfo >= 0 && fromSectionInfo < pageCount) {
		return fromSectionInfo;
	}

	return Math.min(pageCount - 1, Math.max(0, rawEq.sectionIndex));
}

/**
 * Extracts all Hancom equations per page using `@rhwp/core` layout & equation APIs,
 * supplemented by raw `.hwpx` XML / `.hwp` CFB `HWPTAG_EQEDIT` parsing for nested
 * cell or header/footer equations while preserving section/paragraph page ownership.
 */
export function extractEquationsByPage(
	doc: HwpDocument,
	rawBytes?: Uint8Array
): Map<number, HwpExtractedEquation[]> {
	const pageCount = Math.max(0, doc.pageCount());
	const byPage = new Map<number, HwpExtractedEquation[]>();
	const remainingByLocation = new Map<string, number>();
	const remainingUnlocated = new Map<string, number>();
	const controlPagesBySecPara = new Map<string, number>();
	let nextId = 1;

	for (let pageIndex = 0; pageIndex < pageCount; pageIndex += 1) {
		const controls = parsePageControlLayout(doc, pageIndex);
		const pageEquations: HwpExtractedEquation[] = [];

		for (const ctrl of controls) {
			if (typeof ctrl.secIdx === "number" && typeof ctrl.paraIdx === "number") {
				const ownerKey = `${ctrl.secIdx}:${ctrl.paraIdx}`;
				if (!controlPagesBySecPara.has(ownerKey)) {
					controlPagesBySecPara.set(ownerKey, pageIndex);
				}
			}

			if (ctrl.type !== "equation") {
				continue;
			}
			const hasExplicitLocation =
				typeof ctrl.secIdx === "number" && typeof ctrl.paraIdx === "number";
			const secIdx = ctrl.secIdx ?? 0;
			const paraIdx = ctrl.paraIdx ?? 0;
			const controlIdx = ctrl.controlIdx ?? 0;
			const cellIdx = typeof ctrl.cellIdx === "number" ? ctrl.cellIdx : -1;
			const cellParaIdx = typeof ctrl.cellParaIdx === "number" ? ctrl.cellParaIdx : -1;

			let script = "";
			try {
				const propsRaw = doc.getEquationProperties(
					secIdx,
					paraIdx,
					controlIdx,
					cellIdx,
					cellParaIdx
				);
				const props = JSON.parse(propsRaw) as EquationPropertiesPayload;
				script = (props.script ?? "").trim();
			} catch {
				script = "";
			}

			if (!script && (cellIdx !== -1 || cellParaIdx !== -1)) {
				try {
					const fallbackPropsRaw = doc.getEquationProperties(
						secIdx,
						paraIdx,
						controlIdx,
						-1,
						-1
					);
					const fallbackProps = JSON.parse(fallbackPropsRaw) as EquationPropertiesPayload;
					script = (fallbackProps.script ?? "").trim();
				} catch {
					script = "";
				}
			}

			if (!script) {
				continue;
			}

			const latex = hwpEquationToLatex(script);
			if (!latex) {
				continue;
			}

			const bounds: HwpEquationBounds = {
				x: ctrl.x,
				y: ctrl.y,
				w: ctrl.w,
				h: ctrl.h,
			};

			pageEquations.push({
				id: `hwp-eq-${nextId}`,
				pageIndex,
				script,
				latex,
				display: shouldUseDisplayMath(script, latex, bounds),
				sectionIndex: secIdx,
				paraIndex: paraIdx,
				controlIndex: controlIdx,
				bounds,
			});
			nextId += 1;

			if (hasExplicitLocation) {
				const locKey = `${secIdx}:${paraIdx}:${script}`;
				remainingByLocation.set(locKey, (remainingByLocation.get(locKey) ?? 0) + 1);
			} else {
				remainingUnlocated.set(script, (remainingUnlocated.get(script) ?? 0) + 1);
			}
		}

		if (pageEquations.length > 0) {
			byPage.set(pageIndex, pageEquations);
		}
	}

	// Merge any equations present in raw HWPX/HWP container streams that were not exposed
	// by page control layout (e.g. inside nested tables, headers, or footnotes), attributing
	// each equation to its actual section/paragraph page rather than collapsing onto page 1.
	if (rawBytes && pageCount > 0) {
		const rawEquations = extractEquationsWithLocationFromRawBytes(rawBytes);
		let ownershipIndex: PageOwnershipIndex | null = null;

		for (const rawEq of rawEquations) {
			if (rawEq.paraIndex !== undefined) {
				const locKey = `${rawEq.sectionIndex}:${rawEq.paraIndex}:${rawEq.script}`;
				const foundAtLoc = remainingByLocation.get(locKey) ?? 0;
				if (foundAtLoc > 0) {
					remainingByLocation.set(locKey, foundAtLoc - 1);
					continue;
				}
			}

			const foundUnlocated = remainingUnlocated.get(rawEq.script) ?? 0;
			if (foundUnlocated > 0) {
				remainingUnlocated.set(rawEq.script, foundUnlocated - 1);
				continue;
			}

			const latex = hwpEquationToLatex(rawEq.script);
			if (!latex) {
				continue;
			}

			if (!ownershipIndex) {
				ownershipIndex = buildPageOwnershipIndex(doc, pageCount);
			}

			const targetPageIndex = resolveRawEquationPageIndex(
				doc,
				pageCount,
				rawEq,
				controlPagesBySecPara,
				ownershipIndex
			);

			const targetList = byPage.get(targetPageIndex) ?? [];
			targetList.push({
				id: `hwp-eq-${nextId}`,
				pageIndex: targetPageIndex,
				script: rawEq.script,
				latex,
				display: shouldUseDisplayMath(rawEq.script, latex),
				sectionIndex: rawEq.sectionIndex,
				paraIndex: rawEq.paraIndex,
			});
			nextId += 1;
			byPage.set(targetPageIndex, targetList);
		}
	}

	return byPage;
}
