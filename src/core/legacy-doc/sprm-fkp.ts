import type { FcLcbPair } from "./fib";
import { mapFcRangeToCpRanges, type TextPiece } from "./piece-table";
import type { LegacyDocAlignment, LegacyDocBookmark, LegacyDocRunStyle } from "./types";

export interface ParagraphProps {
	istd: number; alignment?: LegacyDocAlignment; outlineLevel?: number;
	indentLeftPt?: number; spaceBeforePt?: number; spaceAfterPt?: number;
	listLevel?: number; listFormatId?: number; inTable?: boolean; isTableRowEnd?: boolean;
	innerTableCell?: boolean; innerTableRowEnd?: boolean; tableDepth?: number; pageBreakBefore?: boolean;
}
export interface CpStyledSpan<T> { cpStart: number; cpEnd: number; props: T; }
export interface StyleSheetEntry { istd: number; name: string; headingLevel?: number; }
export interface StyleSheetMap { byIstd: Map<number, StyleSheetEntry>; }
export interface FootnoteRange { index: number; cpRef?: number; cpTxtStart: number; cpTxtEnd: number; }

const WORD_ICO: readonly string[] = [
	"", "#000000", "#0000ff", "#00ffff", "#00ff00", "#ff00ff", "#ff0000", "#ffff00", "#ffffff",
	"#000080", "#008080", "#008000", "#800080", "#800000", "#808000", "#808080", "#c0c0c0",
];
const JUSTIFY: readonly LegacyDocAlignment[] = ["left", "center", "right", "justify", "justify"];
const utf16Le = new TextDecoder("utf-16le");
const viewOf = (u: Uint8Array): DataView => new DataView(u.buffer, u.byteOffset, u.byteLength);
const hex2 = (v: number): string => (v & 0xff).toString(16).padStart(2, "0");

function sprmOperandSize(sprm: number, data: Uint8Array, off: number): number {
	const spra = (sprm >>> 13) & 0x07;
	if (spra <= 1) return 1;
	if (spra === 2 || spra === 4 || spra === 5) return 2;
	if (spra === 3) return 4;
	if (spra === 7) return 3;
	if (sprm === 0xd608) return off + 2 > data.byteLength ? data.byteLength - off : viewOf(data).getUint16(off, true) + 1;
	if (off >= data.byteLength) return 0;
	const cb = data[off] ?? 0;
	if (sprm === 0xc615 && cb === 255) {
		if (off + 2 >= data.byteLength) return data.byteLength - off;
		const delMax = data[off + 1] ?? 0;
		const addMax = data[off + 2 + delMax * 4] ?? 0;
		return 3 + delMax * 4 + addMax * 3;
	}
	return 1 + cb;
}

const toggle = (op: number, inh?: boolean): boolean =>
	op === 0 ? false : op === 1 ? true : op === 0x80 ? Boolean(inh) : op === 0x81 ? !inh : (op & 1) !== 0;

export function applyChpxGrpprl(grpprl: Uint8Array, base: LegacyDocRunStyle = {}): LegacyDocRunStyle {
	const s: LegacyDocRunStyle = { ...base };
	const v = viewOf(grpprl);
	for (let off = 0; off + 2 <= grpprl.byteLength; ) {
		const sprm = v.getUint16(off, true), op = off + 2, sz = sprmOperandSize(sprm, grpprl, op);
		if (op + sz > grpprl.byteLength) break;
		const b0 = grpprl[op] ?? 0;
		switch (sprm) {
			case 0x0835: s.bold = toggle(b0, s.bold); break;
			case 0x0836: s.italic = toggle(b0, s.italic); break;
			case 0x0837: case 0x2a53: s.strike = toggle(b0, s.strike); break;
			case 0x2a3e: s.underlineStyle = b0; s.underline = b0 !== 0; break;
			case 0x2a48: if (b0 === 1) s.script = "sup"; else if (b0 === 2) s.script = "sub"; else delete s.script; break;
			case 0x4a43: { const hps = v.getUint16(op, true); if (hps > 0 && hps <= 3276) s.fontSizePt = hps / 2; break; }
			case 0x6870: if ((grpprl[op + 3] ?? 0) !== 0xff) s.color = `#${hex2(b0)}${hex2(grpprl[op + 1] ?? 0)}${hex2(grpprl[op + 2] ?? 0)}`; break;
			case 0x2a42: if (WORD_ICO[b0]) s.color = WORD_ICO[b0]; break;
			case 0x4a4f: case 0x4a50: case 0x4a51: s.fontIndex = v.getUint16(op, true); break;
			case 0x0855: s.isSpecial = b0 !== 0; break;
			case 0x6a03: s.picLocation = v.getUint32(op, true); break;
			default: break;
		}
		off = op + sz;
	}
	return s;
}

export function applyPapxGrpprl(grpprl: Uint8Array, istd: number, base?: Partial<ParagraphProps>): ParagraphProps {
	const p: ParagraphProps = { istd, ...base };
	const v = viewOf(grpprl);
	for (let off = 0; off + 2 <= grpprl.byteLength; ) {
		const sprm = v.getUint16(off, true), op = off + 2, sz = sprmOperandSize(sprm, grpprl, op);
		if (op + sz > grpprl.byteLength) break;
		const b0 = grpprl[op] ?? 0;
		switch (sprm) {
			case 0x2403: case 0x2461: p.alignment = JUSTIFY[b0] ?? "left"; break;
			case 0x2640: if (b0 <= 8) p.outlineLevel = b0 + 1; else delete p.outlineLevel; break;
			case 0x840f: case 0x845e: p.indentLeftPt = Math.max(0, Math.round((v.getInt16(op, true) / 20) * 10) / 10); break;
			case 0xa413: p.spaceBeforePt = Math.round((v.getUint16(op, true) / 20) * 10) / 10; break;
			case 0xa414: p.spaceAfterPt = Math.round((v.getUint16(op, true) / 20) * 10) / 10; break;
			case 0x260a: p.listLevel = b0; break;
			case 0x460b: p.listFormatId = v.getUint16(op, true); break;
			case 0x2416: p.inTable = b0 !== 0; break;
			case 0x2417: p.isTableRowEnd = b0 !== 0; break;
			case 0x244b: p.innerTableCell = b0 !== 0; break;
			case 0x244c: p.innerTableRowEnd = b0 !== 0; break;
			case 0x6649: { const d = v.getUint32(op, true); p.tableDepth = d; if (d > 0) p.inTable = true; break; }
			case 0x2407: p.pageBreakBefore = b0 !== 0; break;
			default: break;
		}
		off = op + sz;
	}
	return p;
}

function readBinPages(tableStream: Uint8Array, pair: FcLcbPair): number[] {
	if (pair.lcb < 12 || pair.fc + pair.lcb > tableStream.byteLength) return [];
	const n = Math.floor((pair.lcb - 4) / 8);
	if (n <= 0) return [];
	const v = viewOf(tableStream), pnStart = pair.fc + (n + 1) * 4, pages: number[] = [];
	for (let i = 0; i < n && pnStart + (i + 1) * 4 <= tableStream.byteLength; i += 1) {
		pages.push(v.getUint32(pnStart + i * 4, true) & 0x3fffff);
	}
	return pages;
}

function parseFkpSpans<T>(
	wordStream: Uint8Array, tableStream: Uint8Array, pair: FcLcbPair, pieces: readonly TextPiece[],
	entryStride: number, decodeEntry: (pageOff: number, bOff: number, v: DataView) => T | null
): CpStyledSpan<T>[] {
	const pages = readBinPages(tableStream, pair);
	if (pages.length === 0) return [];
	const wv = viewOf(wordStream), spans: CpStyledSpan<T>[] = [];
	for (const pn of pages) {
		const pageOff = pn * 512;
		if (pageOff + 512 > wordStream.byteLength) continue;
		const count = wordStream[pageOff + 511] ?? 0;
		if (count === 0 || (count + 1) * 4 + count * entryStride > 511) continue;
		const rgbStart = pageOff + (count + 1) * 4;
		for (let i = 0; i < count; i += 1) {
			const fcStart = wv.getUint32(pageOff + i * 4, true), fcEnd = wv.getUint32(pageOff + (i + 1) * 4, true);
			if (fcEnd <= fcStart) continue;
			const props = decodeEntry(pageOff, wordStream[rgbStart + i * entryStride] ?? 0, wv);
			if (!props) continue;
			for (const r of mapFcRangeToCpRanges(pieces, fcStart, fcEnd)) spans.push({ cpStart: r.cpStart, cpEnd: r.cpEnd, props });
		}
	}
	spans.sort((a, b) => a.cpStart - b.cpStart || a.cpEnd - b.cpEnd);
	return spans;
}

export function parseChpxSpans(wordStream: Uint8Array, tableStream: Uint8Array, pair: FcLcbPair, pieces: readonly TextPiece[]): CpStyledSpan<LegacyDocRunStyle>[] {
	return parseFkpSpans(wordStream, tableStream, pair, pieces, 1, (pageOff, bOff) => {
		if (bOff === 0) return null;
		const off = pageOff + bOff * 2;
		if (off >= pageOff + 511) return null;
		const cb = wordStream[off] ?? 0;
		return cb === 0 || off + 1 + cb > pageOff + 512 ? null : applyChpxGrpprl(wordStream.subarray(off + 1, off + 1 + cb));
	});
}

export function parsePapxSpans(wordStream: Uint8Array, tableStream: Uint8Array, pair: FcLcbPair, pieces: readonly TextPiece[]): CpStyledSpan<ParagraphProps>[] {
	return parseFkpSpans(wordStream, tableStream, pair, pieces, 13, (pageOff, bOff, wv) => {
		if (bOff === 0) return { istd: 0 };
		const off = pageOff + bOff * 2;
		if (off + 2 > pageOff + 511) return { istd: 0 };
		const cb = wordStream[off] ?? 0;
		const gStart = cb === 0 ? off + 2 : off + 1;
		const gLen = cb === 0 ? (wordStream[off + 1] ?? 0) * 2 : cb * 2 - 1;
		if (gLen < 2 || gStart + gLen > pageOff + 512) return { istd: 0 };
		return applyPapxGrpprl(wordStream.subarray(gStart + 2, gStart + gLen), wv.getUint16(gStart, true));
	});
}

function detectHeadingLevel(name: string): number | undefined {
	const t = name.trim();
	const m = /^(?:heading|제목)\s*([1-9])$/i.exec(t);
	return m?.[1] ? Number.parseInt(m[1], 10) : /^title$/i.test(t) ? 1 : undefined;
}

export function parseStyleSheet(tableStream: Uint8Array, pair: FcLcbPair): StyleSheetMap {
	const byIstd = new Map<number, StyleSheetEntry>();
	for (let lvl = 1; lvl <= 9; lvl += 1) byIstd.set(lvl, { istd: lvl, name: `Heading ${lvl}`, headingLevel: lvl });
	if (pair.lcb < 10 || pair.fc + pair.lcb > tableStream.byteLength) return { byIstd };

	const v = viewOf(tableStream), end = pair.fc + pair.lcb;
	const cbStshi = v.getUint16(pair.fc, true);
	let pos = pair.fc + 2;
	if (cbStshi < 4 || pos + cbStshi > end) return { byIstd };
	const cstd = v.getUint16(pos, true), cbStdBase = v.getUint16(pos + 2, true);
	pos += cbStshi;

	for (let istd = 0; istd < cstd && pos + 2 <= end; istd += 1) {
		const cbStd = v.getUint16(pos, true);
		const stdStart = pos + 2, stdEnd = stdStart + cbStd;
		pos = Math.min(end, stdEnd);
		if (cbStd === 0 || stdEnd > end) continue;
		const namePos = stdStart + cbStdBase;
		if (namePos + 2 <= stdEnd) {
			const cch = v.getUint16(namePos, true);
			if (cch > 0 && namePos + 2 + cch * 2 <= stdEnd) {
				const rawName = utf16Le.decode(tableStream.subarray(namePos + 2, namePos + 2 + cch * 2)).replace(/\0+$/g, "").trim();
				if (rawName) {
					byIstd.set(istd, { istd, name: rawName, headingLevel: detectHeadingLevel(rawName) ?? byIstd.get(istd)?.headingLevel });
				}
			}
		}
	}
	return { byIstd };
}

export function parseFontTable(tableStream: Uint8Array, pair: FcLcbPair): string[] {
	if (pair.lcb < 4 || pair.fc + pair.lcb > tableStream.byteLength) return [];
	const v = viewOf(tableStream), end = pair.fc + pair.lcb;
	let pos = pair.fc;
	const first = v.getUint16(pos, true);
	let count: number;
	if (first === 0xffff) { if (pos + 6 > end) return []; count = v.getUint16(pos + 2, true); pos += 6; }
	else { count = first; pos += 4; }

	const fonts: string[] = [];
	for (let i = 0; i < count && pos < end; i += 1) {
		const cb = tableStream[pos] ?? 0, entryEnd = pos + 1 + cb;
		if (cb < 40 || entryEnd > end) break;
		let nameEnd = pos + 40;
		while (nameEnd + 1 < entryEnd && ((tableStream[nameEnd] ?? 0) !== 0 || (tableStream[nameEnd + 1] ?? 0) !== 0)) nameEnd += 2;
		if (nameEnd > pos + 40) {
			const name = utf16Le.decode(tableStream.subarray(pos + 40, nameEnd)).trim();
			if (name) fonts.push(name);
		}
		pos = entryEnd;
	}
	return fonts;
}

export function parseBookmarks(tableStream: Uint8Array, sttbfBkmk: FcLcbPair, plcfBkf: FcLcbPair): LegacyDocBookmark[] {
	if (sttbfBkmk.lcb < 6 || sttbfBkmk.fc + sttbfBkmk.lcb > tableStream.byteLength || plcfBkf.lcb < 8 || plcfBkf.fc + plcfBkf.lcb > tableStream.byteLength) return [];
	const v = viewOf(tableStream), end = sttbfBkmk.fc + sttbfBkmk.lcb;
	let pos = sttbfBkmk.fc;
	const ext = v.getUint16(pos, true) === 0xffff;
	const cData = v.getUint16(pos + (ext ? 2 : 0), true), cbExtra = v.getUint16(pos + (ext ? 4 : 2), true);
	pos += ext ? 6 : 4;

	const names: string[] = [];
	for (let i = 0; i < cData && pos < end; i += 1) {
		if (ext) {
			if (pos + 2 > end) break;
			const len = v.getUint16(pos, true) * 2;
			pos += 2;
			if (pos + len > end) break;
			names.push(utf16Le.decode(tableStream.subarray(pos, pos + len)).trim());
			pos += len + cbExtra;
		} else {
			const cch = tableStream[pos] ?? 0;
			pos += 1;
			if (pos + cch > end) break;
			let str = "";
			for (let j = 0; j < cch; j += 1) str += String.fromCharCode(tableStream[pos + j] ?? 0);
			names.push(str.trim());
			pos += cch + cbExtra;
		}
	}
	const count = Math.min(names.length, Math.floor((plcfBkf.lcb - 4) / 8));
	const out: LegacyDocBookmark[] = [];
	for (let i = 0; i < count; i += 1) {
		const name = names[i];
		if (name) out.push({ name, cpStart: v.getUint32(plcfBkf.fc + i * 4, true) });
	}
	return out;
}

export function parseFootnoteRanges(
	tableStream: Uint8Array, plcfFndRef: FcLcbPair, plcfFndTxt: FcLcbPair, footnoteBaseCp: number, ccpFtn: number
): FootnoteRange[] {
	if (ccpFtn <= 0 || plcfFndTxt.lcb < 8 || plcfFndTxt.fc + plcfFndTxt.lcb > tableStream.byteLength) return [];
	const v = viewOf(tableStream), cpCount = Math.floor(plcfFndTxt.lcb / 4);
	if (cpCount < 2) return [];
	const refCps: number[] = [];
	if (plcfFndRef.lcb >= 6 && plcfFndRef.fc + plcfFndRef.lcb <= tableStream.byteLength) {
		const refCount = Math.floor((plcfFndRef.lcb - 4) / 6);
		for (let i = 0; i < refCount; i += 1) refCps.push(v.getUint32(plcfFndRef.fc + i * 4, true));
	}
	const ranges: FootnoteRange[] = [];
	for (let i = 0; i < cpCount - 1; i += 1) {
		const relStart = v.getUint32(plcfFndTxt.fc + i * 4, true), relEnd = v.getUint32(plcfFndTxt.fc + (i + 1) * 4, true);
		if (relEnd <= relStart || relStart >= ccpFtn) continue;
		const cpTxtStart = footnoteBaseCp + relStart, cpTxtEnd = footnoteBaseCp + Math.min(relEnd, ccpFtn);
		if (cpTxtEnd > cpTxtStart) ranges.push({ index: ranges.length + 1, cpRef: refCps[i], cpTxtStart, cpTxtEnd });
	}
	return ranges;
}
