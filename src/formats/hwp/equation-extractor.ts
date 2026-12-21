import type { HwpDocument } from "@rhwp/core";
import * as CFB from "cfb";
import { inflateSync, unzipSync } from "fflate";
import { hwpEquationToLatex } from "../../core/math";
import { isCfbContainer, isZipContainer } from "../../core/media";

const HWPTAG_PARA_HEADER = 66;
const HWPTAG_EQEDIT = 88;

interface RawEquation {
	script: string;
	sectionIndex: number;
	paraIndex: number;
}
const HWPX_SECTION_PATH_PATTERN = /^contents\/section(\d*)\.xml$/i;
const HWP_BODY_SECTION_PATTERN = /bodytext\/section(\d+)$/i;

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

/**
 * Extracts raw Hancom equation scripts from OWPML `.hwpx` `Contents/section*.xml`
 * `<hp:equation><hp:script>...</hp:script></hp:equation>` nodes.
 */
export function extractEquationsFromHwpxBytes(bytes: Uint8Array): string[] {
	return extractHwpxEquations(bytes).map(({ script }) => script);
}

function extractHwpxEquations(bytes: Uint8Array): RawEquation[] {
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

	const scripts: RawEquation[] = [];
	const parser = new DOMParser();

	for (const key of sectionKeys) {
		const rawSection = entries[key];
		if (!rawSection || rawSection.byteLength === 0) {
			continue;
		}
		const xmlText = utf8Decoder.decode(rawSection);
		const xmlDoc = parser.parseFromString(xmlText, "application/xml");
		if (xmlDoc.getElementsByTagName("parsererror").length > 0) {
			continue;
		}
		const sectionIndex = Number(HWPX_SECTION_PATH_PATTERN.exec(key.replace(/\\/g, "/"))?.[1] ?? 0);
		let paraIndex = -1;
		const allElements = xmlDoc.getElementsByTagName("*");
		for (let i = 0; i < allElements.length; i += 1) {
			const el = allElements[i];
			if (el?.parentElement === xmlDoc.documentElement && el.localName.toLowerCase() === "p") {
				paraIndex += 1;
			}
			if (!el || el.localName.toLowerCase() !== "equation") {
				continue;
			}
			const children = el.getElementsByTagName("*");
			for (let j = 0; j < children.length; j += 1) {
				const child = children[j];
				if (child && child.localName.toLowerCase() === "script") {
					const script = (child.textContent ?? "").trim();
					if (script.length > 0) {
						scripts.push({ script, sectionIndex, paraIndex });
					}
					break;
				}
			}
		}
	}

	return scripts;
}

/**
 * Extracts raw Hancom equation scripts directly from HWP 5.0 CFB `BodyText/Section*`
 * `HWPTAG_EQEDIT` (tag 88) binary records.
 */
export function extractEquationsFromHwpCfbBytes(bytes: Uint8Array): string[] {
	return extractCfbEquations(bytes).map(({ script }) => script);
}

function extractCfbEquations(bytes: Uint8Array): RawEquation[] {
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

	const scripts: RawEquation[] = [];
	for (const path of sectionPaths) {
		const sectionIndex = Number(HWP_BODY_SECTION_PATTERN.exec(path)?.[1] ?? 0);
		let paraIndex = -1;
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
		while (offset + 4 <= streamBytes.byteLength) {
			const header = view.getUint32(offset, true);
			offset += 4;
			const tagId = header & 0x3ff;
			const level = (header >>> 10) & 0x3ff;
			if (tagId === HWPTAG_PARA_HEADER && level === 0) {
				paraIndex += 1;
			}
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

			if (tagId === HWPTAG_EQEDIT && size >= 6) {
				const charLen = view.getUint16(offset + 4, true);
				if (charLen > 0 && 6 + charLen * 2 <= size) {
					const script = decodeUtf16LeSlice(streamBytes, offset + 6, charLen).trim();
					if (script.length > 0) {
						scripts.push({ script, sectionIndex, paraIndex });
					}
				}
			}

			offset += size;
		}
	}

	return scripts;
}

/**
 * Extracts raw Hancom equation scripts from either `.hwpx` ZIP XML or `.hwp` CFB streams.
 */
export function extractEquationsFromRawBytes(bytes: Uint8Array): string[] {
	return extractRawEquations(bytes).map(({ script }) => script);
}

function extractRawEquations(bytes: Uint8Array): RawEquation[] {
	if (isZipContainer(bytes)) {
		return extractHwpxEquations(bytes);
	}
	if (isCfbContainer(bytes)) {
		return extractCfbEquations(bytes);
	}
	return [];
}

/**
 * Extracts all Hancom equations per page using `@rhwp/core` layout & equation APIs,
 * supplemented by raw `.hwpx` XML / `.hwp` CFB `HWPTAG_EQEDIT` parsing for nested
 * cell or header/footer equations.
 */
export function extractEquationsByPage(
	doc: HwpDocument,
	rawBytes?: Uint8Array
): Map<number, HwpExtractedEquation[]> {
	const pageCount = Math.max(0, doc.pageCount());
	const byPage = new Map<number, HwpExtractedEquation[]>();
	const discoveredCounts = new Map<string, number>();
	let nextId = 1;

	for (let pageIndex = 0; pageIndex < pageCount; pageIndex += 1) {
		const controls = parsePageControlLayout(doc, pageIndex);
		const pageEquations: HwpExtractedEquation[] = [];

		for (const ctrl of controls) {
			if (ctrl.type !== "equation") {
				continue;
			}
			const secIdx = ctrl.secIdx ?? 0;
			const paraIdx = ctrl.paraIdx ?? 0;
			const controlIdx = ctrl.controlIdx ?? 0;

			let script = "";
			try {
				const propsRaw = doc.getEquationProperties(secIdx, paraIdx, controlIdx, -1, -1);
				const props = JSON.parse(propsRaw) as EquationPropertiesPayload;
				script = (props.script ?? "").trim();
			} catch {
				script = "";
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

			const key = `${secIdx}:${paraIdx}:${script}`;
			discoveredCounts.set(key, (discoveredCounts.get(key) ?? 0) + 1);
		}

		if (pageEquations.length > 0) {
			byPage.set(pageIndex, pageEquations);
		}
	}

	// Merge any equations present in raw HWPX/HWP container streams that were not exposed
	// by top-level page control layout (e.g. inside nested tables, headers, or footnotes).
	if (rawBytes && pageCount > 0) {
		const rawEquations = extractRawEquations(rawBytes);
		const fallbackPageIndex = byPage.size > 0 ? Math.min(...byPage.keys()) : 0;

		for (const { script, sectionIndex, paraIndex } of rawEquations) {
			const key = `${sectionIndex}:${paraIndex}:${script}`;
			const alreadyFound = discoveredCounts.get(key) ?? 0;
			if (alreadyFound > 0) {
				discoveredCounts.set(key, alreadyFound - 1);
				continue;
			}

			const latex = hwpEquationToLatex(script);
			if (!latex) {
				continue;
			}

			let pageIndex = fallbackPageIndex;
			if (paraIndex >= 0) {
				try {
					const position = JSON.parse(doc.getPageOfPosition(sectionIndex, paraIndex)) as { page?: number };
					const page = position.page;
					if (typeof page === "number" && Number.isInteger(page) && page >= 0 && page < pageCount) {
						pageIndex = page;
					}
				} catch {
					// Keep the fallback when the owning paragraph has no layout information.
				}
			}
			const targetList = byPage.get(pageIndex) ?? [];
			targetList.push({
				id: `hwp-eq-${nextId}`,
				pageIndex,
				sectionIndex,
				paraIndex: paraIndex >= 0 ? paraIndex : undefined,
				script,
				latex,
				display: shouldUseDisplayMath(script, latex),
			});
			nextId += 1;
			byPage.set(pageIndex, targetList);
		}
	}

	return byPage;
}
