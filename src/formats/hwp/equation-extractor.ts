import type { HwpDocument } from "@rhwp/core";
import * as CFB from "cfb";
import { inflateSync, unzipSync } from "fflate";
import { hwpEquationToLatex } from "../../core/math";
import { isCfbContainer, isZipContainer } from "../../core/media";
import { clamp, tryParseJson, utf8Decoder } from "../../utils/dom";
import { getDirectChildren, parseXmlDoc } from "../../utils/ooxml-helpers";

const HWPTAG_PARA_HEADER = 66;
const HWPTAG_EQEDIT = 88;
const HWPX_SECTION_RE = /^contents\/section(\d*)\.xml$/i;
const HWP_BODY_SECTION_RE = /bodytext\/section(\d+)$/i;
const DISPLAY_SCRIPT_RE = /\b(?:MATRIX|PMATRIX|BMATRIX|DMATRIX|VMATRIX|CASES|EQALIGN|PILE|LPILE|CPILE|RPILE)\b/i;

export interface RawExtractedHwpEquation { script: string; sectionIndex: number; paraIndex?: number }
export interface HwpEquationBounds { x: number; y: number; w: number; h: number }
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
export interface HwpTableCellLayout { x: number; y: number; w: number; h: number; row: number; col: number; rowSpan: number; colSpan: number; cellIdx: number }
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

function decodeUtf16LeSlice(bytes: Uint8Array, byteOffset: number, charCount: number): string {
	const count = Math.min(charCount, Math.floor((bytes.byteLength - byteOffset) / 2));
	if (count <= 0) return "";
	const view = new DataView(bytes.buffer, bytes.byteOffset + byteOffset, count * 2);
	let out = "";
	for (let i = 0; i < count; i += 1) out += String.fromCharCode(view.getUint16(i * 2, true));
	return out;
}

export const shouldUseDisplayMath = (script: string, latex: string, bounds?: HwpEquationBounds): boolean =>
	script.includes("#") || DISPLAY_SCRIPT_RE.test(script) || latex.includes("\\begin{") || (bounds?.h ?? 0) >= 42;

export function parsePageControlLayout(doc: HwpDocument, pageIndex: number): HwpPageControlItem[] {
	try {
		const parsed = tryParseJson<{ controls?: HwpPageControlItem[] }>(doc.getPageControlLayout(pageIndex));
		return Array.isArray(parsed?.controls) ? parsed.controls : [];
	} catch {
		return [];
	}
}

function readCfbHeaderFlags(container: CFB.CFB$Container): number | null {
	const content = CFB.find(container, "FileHeader")?.content;
	if (!content) return null;
	const bytes = Uint8Array.from(content);
	return bytes.byteLength >= 40 ? new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint32(36, true) : null;
}

export function isHwpDistributionDocument(bytes: Uint8Array): boolean {
	if (!isCfbContainer(bytes)) return false;
	try {
		const flags = readCfbHeaderFlags(CFB.read(bytes, { type: "array" }));
		return flags !== null && (flags & 0x04) !== 0;
	} catch {
		return false;
	}
}

function collectEquationScriptsFromElement(root: Element): string[] {
	const scripts: string[] = [];
	const pushFromEq = (eqEl: Element): void => {
		for (const child of Array.from(eqEl.getElementsByTagName("*"))) {
			if (child.localName.toLowerCase() === "script") {
				const s = (child.textContent ?? "").trim();
				if (s) scripts.push(s);
				break;
			}
		}
	};
	if (root.localName.toLowerCase() === "equation") { pushFromEq(root); return scripts; }
	for (const el of Array.from(root.getElementsByTagName("*"))) {
		if (el.localName.toLowerCase() === "equation") pushFromEq(el);
	}
	return scripts;
}

export function extractEquationsWithLocationFromHwpxBytes(bytes: Uint8Array): RawExtractedHwpEquation[] {
	if (!isZipContainer(bytes)) return [];
	let entries: Record<string, Uint8Array>;
	try { entries = unzipSync(bytes); } catch { return []; }

	const sectionKeys = Object.keys(entries)
		.filter((name) => HWPX_SECTION_RE.test(name.replace(/\\/g, "/")))
		.sort((a, b) => (Number.parseInt(HWPX_SECTION_RE.exec(a)?.[1] ?? "0", 10) || 0) - (Number.parseInt(HWPX_SECTION_RE.exec(b)?.[1] ?? "0", 10) || 0));

	const extracted: RawExtractedHwpEquation[] = [];
	for (const key of sectionKeys) {
		const sectionIndex = Number(HWPX_SECTION_RE.exec(key.replace(/\\/g, "/"))?.[1]);
		if (!Number.isSafeInteger(sectionIndex)) continue;
		const rawSection = entries[key];
		if (!rawSection?.byteLength) continue;
		const xmlText = utf8Decoder.decode(rawSection);
		if (!xmlText.toLowerCase().includes("equation")) continue;
		const rootEl = parseXmlDoc(xmlText)?.documentElement;
		if (!rootEl) continue;

		let topParaIdx = 0;
		let sawTopPara = false;
		const startCount = extracted.length;
		for (const childEl of getDirectChildren(rootEl)) {
			const isP = childEl.localName.toLowerCase() === "p";
			if (isP) sawTopPara = true;
			const paraIdx = isP ? topParaIdx : topParaIdx > 0 ? topParaIdx - 1 : 0;
			for (const script of collectEquationScriptsFromElement(childEl)) extracted.push({ script, sectionIndex, paraIndex: paraIdx });
			if (isP) topParaIdx += 1;
		}
		if (!sawTopPara && extracted.length === startCount) {
			for (const script of collectEquationScriptsFromElement(rootEl)) extracted.push({ script, sectionIndex });
		}
	}
	return extracted;
}

export const extractEquationsFromHwpxBytes = (bytes: Uint8Array): string[] =>
	extractEquationsWithLocationFromHwpxBytes(bytes).map((item) => item.script);

export function extractEquationsWithLocationFromHwpCfbBytes(bytes: Uint8Array): RawExtractedHwpEquation[] {
	if (!isCfbContainer(bytes)) return [];
	let container: CFB.CFB$Container;
	try { container = CFB.read(bytes, { type: "array" }); } catch { return []; }

	const flags = readCfbHeaderFlags(container);
	if (flags !== null && (flags & 0x06) !== 0) return [];
	const isCompressed = flags === null ? true : (flags & 0x01) !== 0;

	const sectionPaths = container.FullPaths.filter((p) => HWP_BODY_SECTION_RE.test(p)).sort(
		(a, b) => (Number.parseInt(HWP_BODY_SECTION_RE.exec(a)?.[1] ?? "0", 10) || 0) - (Number.parseInt(HWP_BODY_SECTION_RE.exec(b)?.[1] ?? "0", 10) || 0)
	);

	const extracted: RawExtractedHwpEquation[] = [];
	for (const path of sectionPaths) {
		const sectionIndex = Number(HWP_BODY_SECTION_RE.exec(path)?.[1]);
		if (!Number.isSafeInteger(sectionIndex)) continue;
		const content = CFB.find(container, path)?.content;
		if (!content) continue;
		let streamBytes: Uint8Array;
		try {
			const rawStream = Uint8Array.from(content);
			streamBytes = isCompressed ? inflateSync(rawStream) : rawStream;
		} catch { continue; }

		const view = new DataView(streamBytes.buffer, streamBytes.byteOffset, streamBytes.byteLength);
		let offset = 0;
		let topParaIdx = -1;
		while (offset + 4 <= streamBytes.byteLength) {
			const header = view.getUint32(offset, true);
			offset += 4;
			const tagId = header & 0x3ff;
			const level = (header >>> 10) & 0x3ff;
			let size = (header >>> 20) & 0xfff;
			if (size === 0xfff) {
				if (offset + 4 > streamBytes.byteLength) break;
				size = view.getUint32(offset, true);
				offset += 4;
			}
			if (offset + size > streamBytes.byteLength) break;
			if (tagId === HWPTAG_PARA_HEADER && level === 0) topParaIdx += 1;
			if (tagId === HWPTAG_EQEDIT && size >= 6) {
				const charLen = view.getUint16(offset + 4, true);
				if (charLen > 0 && 6 + charLen * 2 <= size) {
					const script = decodeUtf16LeSlice(streamBytes, offset + 6, charLen).trim();
					if (script) extracted.push({ script, sectionIndex, paraIndex: topParaIdx >= 0 ? topParaIdx : undefined });
				}
			}
			offset += size;
		}
	}
	return extracted;
}

export const extractEquationsFromHwpCfbBytes = (bytes: Uint8Array): string[] =>
	extractEquationsWithLocationFromHwpCfbBytes(bytes).map((item) => item.script);

export function extractEquationsWithLocationFromRawBytes(bytes: Uint8Array): RawExtractedHwpEquation[] {
	return isZipContainer(bytes)
		? extractEquationsWithLocationFromHwpxBytes(bytes)
		: isCfbContainer(bytes)
			? extractEquationsWithLocationFromHwpCfbBytes(bytes)
			: [];
}

export const extractEquationsFromRawBytes = (bytes: Uint8Array): string[] =>
	extractEquationsWithLocationFromRawBytes(bytes).map((item) => item.script);

interface PageOwnershipIndex {
	pageStarts: Array<{ pageIndex: number; sec: number; para: number }>;
	firstPageBySection: Map<number, number>;
}

function queryPageOfPosition(doc: HwpDocument, pageCount: number, sec: number, para: number): number | null {
	const fn = (doc as unknown as { getPageOfPosition?: (s: number, p: number) => string }).getPageOfPosition;
	if (typeof fn !== "function") return null;
	try {
		const r = tryParseJson<{ ok?: boolean; page?: number }>(fn.call(doc, sec, para));
		return r && r.ok !== false && Number.isInteger(r.page) && r.page! >= 0 && r.page! < pageCount ? r.page! : null;
	} catch { return null; }
}

function buildPageOwnershipIndex(doc: HwpDocument, pageCount: number): PageOwnershipIndex {
	const pageStarts: Array<{ pageIndex: number; sec: number; para: number }> = [];
	const firstPageBySection = new Map<number, number>();
	const d = doc as unknown as { getPositionOfPage?: (p: number) => string; getPageInfo?: (p: number) => string };
	for (let p = 0; p < pageCount; p += 1) {
		try {
			const pos = typeof d.getPositionOfPage === "function" ? tryParseJson<{ ok?: boolean; sec?: number; para?: number }>(d.getPositionOfPage(p)) : null;
			if (pos && pos.ok !== false && Number.isInteger(pos.sec) && Number.isInteger(pos.para)) {
				pageStarts.push({ pageIndex: p, sec: pos.sec!, para: pos.para! });
				if (!firstPageBySection.has(pos.sec!)) firstPageBySection.set(pos.sec!, p);
			}
		} catch { /* ignore */ }
		try {
			const info = typeof d.getPageInfo === "function" ? tryParseJson<{ sectionIndex?: number }>(d.getPageInfo(p)) : null;
			if (Number.isInteger(info?.sectionIndex) && !firstPageBySection.has(info!.sectionIndex!)) firstPageBySection.set(info!.sectionIndex!, p);
		} catch { /* ignore */ }
	}
	return { pageStarts, firstPageBySection };
}

function resolveRawEquationPageIndex(
	doc: HwpDocument,
	pageCount: number,
	rawEq: RawExtractedHwpEquation,
	controlPagesBySecPara: ReadonlyMap<string, number>,
	ownership: PageOwnershipIndex
): number {
	if (pageCount <= 1) return 0;
	if (rawEq.paraIndex !== undefined) {
		const exact = queryPageOfPosition(doc, pageCount, rawEq.sectionIndex, rawEq.paraIndex);
		if (exact !== null) return exact;
		const fromCtrl = controlPagesBySecPara.get(`${rawEq.sectionIndex}:${rawEq.paraIndex}`);
		if (fromCtrl !== undefined && fromCtrl >= 0 && fromCtrl < pageCount) return fromCtrl;
		let matched: number | null = null;
		for (const start of ownership.pageStarts) {
			if (start.sec < rawEq.sectionIndex || (start.sec === rawEq.sectionIndex && start.para <= rawEq.paraIndex)) matched = start.pageIndex;
			else if (start.sec > rawEq.sectionIndex) break;
		}
		if (matched !== null) return matched;
	}
	const fromSecStart = queryPageOfPosition(doc, pageCount, rawEq.sectionIndex, 0);
	if (fromSecStart !== null) return fromSecStart;
	const fromSecInfo = ownership.firstPageBySection.get(rawEq.sectionIndex);
	return fromSecInfo !== undefined && fromSecInfo >= 0 && fromSecInfo < pageCount ? fromSecInfo : clamp(rawEq.sectionIndex, 0, pageCount - 1);
}

export function extractEquationsByPage(doc: HwpDocument, rawBytes?: Uint8Array): Map<number, HwpExtractedEquation[]> {
	const pageCount = Math.max(0, doc.pageCount());
	const byPage = new Map<number, HwpExtractedEquation[]>();
	const remainingByLoc = new Map<string, number>();
	const remainingUnlocated = new Map<string, number>();
	const controlPages = new Map<string, number>();
	let nextId = 1;

	const readScript = (s: number, p: number, c: number, cell: number, cp: number): string => {
		try { return (tryParseJson<{ script?: string }>(doc.getEquationProperties(s, p, c, cell, cp))?.script ?? "").trim(); } catch { return ""; }
	};

	for (let pageIndex = 0; pageIndex < pageCount; pageIndex += 1) {
		const pageEqs: HwpExtractedEquation[] = [];
		for (const ctrl of parsePageControlLayout(doc, pageIndex)) {
			const hasLoc = typeof ctrl.secIdx === "number" && typeof ctrl.paraIdx === "number";
			if (hasLoc) {
				const k = `${ctrl.secIdx}:${ctrl.paraIdx}`;
				if (!controlPages.has(k)) controlPages.set(k, pageIndex);
			}
			if (ctrl.type !== "equation") continue;
			const secIdx = ctrl.secIdx ?? 0;
			const paraIdx = ctrl.paraIdx ?? 0;
			const controlIdx = ctrl.controlIdx ?? 0;
			const cellIdx = typeof ctrl.cellIdx === "number" ? ctrl.cellIdx : -1;
			const cellParaIdx = typeof ctrl.cellParaIdx === "number" ? ctrl.cellParaIdx : -1;
			let script = readScript(secIdx, paraIdx, controlIdx, cellIdx, cellParaIdx);
			if (!script && (cellIdx !== -1 || cellParaIdx !== -1)) script = readScript(secIdx, paraIdx, controlIdx, -1, -1);
			const latex = script ? hwpEquationToLatex(script) : "";
			if (!latex) continue;
			const bounds: HwpEquationBounds = { x: ctrl.x, y: ctrl.y, w: ctrl.w, h: ctrl.h };
			pageEqs.push({ id: `hwp-eq-${nextId++}`, pageIndex, script, latex, display: shouldUseDisplayMath(script, latex, bounds), sectionIndex: secIdx, paraIndex: paraIdx, controlIndex: controlIdx, bounds });
			const key = hasLoc ? `${secIdx}:${paraIdx}:${script}` : script;
			const map = hasLoc ? remainingByLoc : remainingUnlocated;
			map.set(key, (map.get(key) ?? 0) + 1);
		}
		if (pageEqs.length > 0) byPage.set(pageIndex, pageEqs);
	}

	if (rawBytes && pageCount > 0) {
		let ownership: PageOwnershipIndex | null = null;
		for (const rawEq of extractEquationsWithLocationFromRawBytes(rawBytes)) {
			if (rawEq.paraIndex !== undefined) {
				const lk = `${rawEq.sectionIndex}:${rawEq.paraIndex}:${rawEq.script}`;
				const found = remainingByLoc.get(lk) ?? 0;
				if (found > 0) { remainingByLoc.set(lk, found - 1); continue; }
			}
			const foundUn = remainingUnlocated.get(rawEq.script) ?? 0;
			if (foundUn > 0) { remainingUnlocated.set(rawEq.script, foundUn - 1); continue; }
			const latex = hwpEquationToLatex(rawEq.script);
			if (!latex) continue;
			ownership ??= buildPageOwnershipIndex(doc, pageCount);
			const targetPage = resolveRawEquationPageIndex(doc, pageCount, rawEq, controlPages, ownership);
			const list = byPage.get(targetPage) ?? [];
			list.push({ id: `hwp-eq-${nextId++}`, pageIndex: targetPage, script: rawEq.script, latex, display: shouldUseDisplayMath(rawEq.script, latex), sectionIndex: rawEq.sectionIndex, paraIndex: rawEq.paraIndex });
			byPage.set(targetPage, list);
		}
	}
	return byPage;
}
