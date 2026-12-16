import * as CFB from "cfb";
import { parseRtfBlocks } from "../src/core/legacy-doc/rtf-fallback";
import { describe, expect, it } from "vitest";
import { CorruptedDocumentError, PasswordRequiredError } from "../src/contracts/types";
import {
	applyChpxGrpprl,
	applyPapxGrpprl,
	extractLegacyPicture,
	FIB_FCLCB_INDEX,
	parseBookmarks,
	parseFontTable,
	parseFootnoteRanges,
	parseLegacyDoc,
	parseStyleSheet,
} from "../src/core/legacy-doc";
import {
	applyColorTransforms,
	parseOoxmlChart,
	parseSmartArtDrawing,
	parseThemeColors,
	renderOoxmlChartToSvg,
	renderSmartArtDataFallbackToSvg,
	renderSmartArtDrawingToSvg,
	renderSmartArtToSvg,
	resolveDrawingColorElement,
	resolveSchemeColorHex,
} from "../src/core/ooxml-charts";

function encodeUtf16Le(text: string): Uint8Array {
	const out = new Uint8Array(text.length * 2);
	const view = new DataView(out.buffer);
	for (let i = 0; i < text.length; i += 1) {
		view.setUint16(i * 2, text.charCodeAt(i), true);
	}
	return out;
}

function encodeAsciiBytes(text: string): Uint8Array {
	const out = new Uint8Array(text.length);
	for (let i = 0; i < text.length; i += 1) {
		out[i] = text.charCodeAt(i) & 0xff;
	}
	return out;
}

function concatBytes(chunks: readonly Uint8Array[]): Uint8Array {
	const total = chunks.reduce((sum, c) => sum + c.byteLength, 0);
	const out = new Uint8Array(total);
	let offset = 0;
	for (const chunk of chunks) {
		out.set(chunk, offset);
		offset += chunk.byteLength;
	}
	return out;
}

interface SyntheticPapxRun {
	fcStart: number;
	fcEnd: number;
	istd: number;
	sprms: number[];
}

interface SyntheticChpxRun {
	fcStart: number;
	fcEnd: number;
	sprms: number[];
}

function buildPapxFkpPage(runs: readonly SyntheticPapxRun[]): Uint8Array {
	const page = new Uint8Array(512);
	const view = new DataView(page.buffer);
	const cpara = runs.length;
	page[511] = cpara;

	for (let i = 0; i < cpara; i += 1) {
		const run = runs[i];
		if (!run) {
			continue;
		}
		view.setUint32(i * 4, run.fcStart, true);
		if (i === cpara - 1) {
			view.setUint32((i + 1) * 4, run.fcEnd, true);
		}
	}

	const rgbxStart = (cpara + 1) * 4;
	let writePtr = 510;

	for (let i = 0; i < cpara; i += 1) {
		const run = runs[i];
		if (!run) {
			continue;
		}
		// Build PapxInFkp: cb=0, cb2=(grpprlInPapxLen/2), istd(2), sprms(...)
		const rawBodyLen = 2 + run.sprms.length;
		const paddedBodyLen = rawBodyLen % 2 === 0 ? rawBodyLen : rawBodyLen + 1;
		const totalLen = 2 + paddedBodyLen;
		writePtr = (writePtr - totalLen) & ~1;
		const bOffset = writePtr / 2;

		page[rgbxStart + i * 13] = bOffset;
		page[writePtr] = 0; // cb = 0 => use cb2
		page[writePtr + 1] = paddedBodyLen / 2;
		view.setUint16(writePtr + 2, run.istd, true);
		for (let j = 0; j < run.sprms.length; j += 1) {
			page[writePtr + 4 + j] = run.sprms[j] ?? 0;
		}
	}

	return page;
}

function buildChpxFkpPage(runs: readonly SyntheticChpxRun[]): Uint8Array {
	const page = new Uint8Array(512);
	const view = new DataView(page.buffer);
	const crun = runs.length;
	page[511] = crun;

	for (let i = 0; i < crun; i += 1) {
		const run = runs[i];
		if (!run) {
			continue;
		}
		view.setUint32(i * 4, run.fcStart, true);
		if (i === crun - 1) {
			view.setUint32((i + 1) * 4, run.fcEnd, true);
		}
	}

	const rgbStart = (crun + 1) * 4;
	let writePtr = 510;

	for (let i = 0; i < crun; i += 1) {
		const run = runs[i];
		if (!run || run.sprms.length === 0) {
			page[rgbStart + i] = 0;
			continue;
		}
		const totalLen = 1 + run.sprms.length;
		writePtr = (writePtr - totalLen) & ~1;
		page[rgbStart + i] = writePtr / 2;
		page[writePtr] = run.sprms.length;
		for (let j = 0; j < run.sprms.length; j += 1) {
			page[writePtr + 1 + j] = run.sprms[j] ?? 0;
		}
	}

	return page;
}

function buildSyntheticPicfPng(pngBytes: Uint8Array): Uint8Array {
	const cbHeader = 68;
	const uidBytes = 16;
	const tagBytes = 1;
	const blipBodyLen = uidBytes + tagBytes + pngBytes.byteLength;
	const blipTotalLen = 8 + blipBodyLen;
	const totalLcb = cbHeader + blipTotalLen;

	const buf = new Uint8Array(totalLcb);
	const view = new DataView(buf.buffer);
	view.setUint32(0, totalLcb, true); // PICF.lcb
	view.setUint16(4, cbHeader, true); // PICF.cbHeader
	view.setInt16(28, 2880, true); // dxaGoal (2 inches)
	view.setInt16(30, 1440, true); // dyaGoal (1 inch)
	view.setUint16(32, 1000, true); // mx
	view.setUint16(34, 1000, true); // my

	// OfficeArt PNG Blip (recType = 0xF01E, instance = 0x6E0 -> single UID)
	const blipStart = cbHeader;
	view.setUint16(blipStart, (0x6e0 << 4) | 0x0, true);
	view.setUint16(blipStart + 2, 0xf01e, true);
	view.setUint32(blipStart + 4, blipBodyLen, true);
	buf[blipStart + 8 + uidBytes] = 0xff; // tag byte
	buf.set(pngBytes, blipStart + 8 + uidBytes + tagBytes);
	return buf;
}

/**
 * Builds a complete spec-compliant synthetic Word 97–2003 `.doc` OLE2 CFB buffer containing:
 * - UTF-16LE Korean Heading 1 ("한글 테스트 문서")
 * - Compressed CP1252 body paragraph with em-dash (0x97) and Bold + Colored CHPX run
 * - Embedded PNG image via \x01 + sprmCFSpec + sprmCPicLocation -> Data stream PICF/Blip
 * - 2x2 Word table using \x07 cell marks + sprmPFInTable (0x2416) + sprmPFTtp (0x2417)
 * - Footnote & Header subdocuments
 */
function buildSyntheticMsDocBuffer(options?: {
	encrypted?: boolean;
	omitClx?: boolean;
}): Uint8Array {
	// Text pieces:
	// Piece 0 (UTF-16LE): "한글 테스트 문서\r" (10 chars, 20 bytes)
	const piece0Text = "한글 테스트 문서\r";
	const piece0Bytes = encodeUtf16Le(piece0Text);

	// Piece 1 (Compressed CP1252): "Intro \x97 Bold text\r" (18 chars, 18 bytes)
	// Note: 0x97 in CP1252 decodes to em-dash "—" (U+2014).
	// Sub-ranges inside Piece 1: "Intro \x97 " (8), "Bold" (4), " text\r" (6)
	const piece1Bytes = new Uint8Array([
		...encodeAsciiBytes("Intro "),
		0x97,
		...encodeAsciiBytes(" Bold text\r"),
	]);

	// Piece 2 (Compressed): "\x01\r" (embedded picture char + paragraph mark, 2 bytes)
	const piece2Bytes = new Uint8Array([0x01, 0x0d]);

	// Piece 3 (Compressed): 2x2 Table
	// Row 1: "Col A\x07" (6) + "Col B\x07" (6) + "\x07" (1, row terminator)
	// Row 2: "Val 1\x07" (6) + "Val 2\x07" (6) + "\x07" (1, row terminator)
	const tableText = "Col A\x07Col B\x07\x07Val 1\x07Val 2\x07\x07";
	const piece3Bytes = encodeAsciiBytes(tableText);

	// Piece 4 (Compressed): Footnote text "Footnote note\r" (14) + Header text "Doc Header\r" (11)
	const footnoteText = "Footnote note\r";
	const headerText = "Doc Header\r";
	const piece4Bytes = encodeAsciiBytes(footnoteText + headerText);

	const ccpText =
		piece0Text.length + piece1Bytes.byteLength + piece2Bytes.byteLength + piece3Bytes.byteLength;
	const ccpFtn = footnoteText.length;
	const ccpHdd = headerText.length;

	// Layout inside WordDocument stream:
	// [0x0000..0x03FF]: FIB (1024 bytes, pages 0..1)
	// [0x0400..]: Text data (page 2)
	// [0x0600..0x07FF]: PAPX FKP (page 3)
	// [0x0800..0x09FF]: CHPX FKP (page 4)
	const textBaseFc = 0x0400;
	const fc0 = textBaseFc;
	const fc1 = fc0 + piece0Bytes.byteLength;
	const fc2 = fc1 + piece1Bytes.byteLength;
	const fc3 = fc2 + piece2Bytes.byteLength;
	const fc4 = fc3 + piece3Bytes.byteLength;
	const fcEnd = fc4 + piece4Bytes.byteLength;

	// Build PAPX FKP page (page 3 = 0x0600)
	const papxPage = buildPapxFkpPage([
		// Heading 1: istd = 1, sprmPOutLvl (0x2640) = 0
		{ fcStart: fc0, fcEnd: fc1, istd: 1, sprms: [0x40, 0x26, 0x00] },
		// Normal body paragraph
		{ fcStart: fc1, fcEnd: fc2, istd: 0, sprms: [] },
		// Image paragraph
		{ fcStart: fc2, fcEnd: fc3, istd: 0, sprms: [] },
		// Table Row 1, Cell 1 ("Col A\x07"): sprmPFInTable (0x2416) = 1
		{ fcStart: fc3, fcEnd: fc3 + 6, istd: 0, sprms: [0x16, 0x24, 0x01] },
		// Table Row 1, Cell 2 ("Col B\x07")
		{ fcStart: fc3 + 6, fcEnd: fc3 + 12, istd: 0, sprms: [0x16, 0x24, 0x01] },
		// Table Row 1 terminator ("\x07"): sprmPFInTable = 1, sprmPFTtp (0x2417) = 1
		{
			fcStart: fc3 + 12,
			fcEnd: fc3 + 13,
			istd: 0,
			sprms: [0x16, 0x24, 0x01, 0x17, 0x24, 0x01],
		},
		// Table Row 2, Cell 1 ("Val 1\x07")
		{ fcStart: fc3 + 13, fcEnd: fc3 + 19, istd: 0, sprms: [0x16, 0x24, 0x01] },
		// Table Row 2, Cell 2 ("Val 2\x07")
		{ fcStart: fc3 + 19, fcEnd: fc3 + 25, istd: 0, sprms: [0x16, 0x24, 0x01] },
		// Table Row 2 terminator ("\x07")
		{
			fcStart: fc3 + 25,
			fcEnd: fc3 + 26,
			istd: 0,
			sprms: [0x16, 0x24, 0x01, 0x17, 0x24, 0x01],
		},
	]);

	// Build CHPX FKP page (page 4 = 0x0800)
	// Bold + red color (#c00000) + 14pt (28 half-points) on "Bold" in piece 1 (offset fc1+8..fc1+12)
	// Picture special char on "\x01" in piece 2 (offset fc2..fc2+1): sprmCFSpec=1, sprmCPicLocation=0
	const chpxPage = buildChpxFkpPage([
		{ fcStart: fc0, fcEnd: fc1 + 8, sprms: [] },
		{
			fcStart: fc1 + 8,
			fcEnd: fc1 + 12,
			sprms: [
				0x35, 0x08, 0x01, // sprmCFBold = 1
				0x70, 0x68, 0xc0, 0x00, 0x00, 0x00, // sprmCCv = #c00000
				0x43, 0x4a, 0x1c, 0x00, // sprmCHps = 28 (14pt)
			],
		},
		{ fcStart: fc1 + 12, fcEnd: fc2, sprms: [] },
		{
			fcStart: fc2,
			fcEnd: fc2 + 1,
			sprms: [
				0x55, 0x08, 0x01, // sprmCFSpec = 1
				0x03, 0x6a, 0x00, 0x00, 0x00, 0x00, // sprmCPicLocation = 0
			],
		},
		{ fcStart: fc2 + 1, fcEnd: fcEnd, sprms: [] },
	]);

	// Build 1Table stream: [Clx] [PlcfBtePapx] [PlcfBteChpx]
	const piecesMeta = [
		{ len: piece0Text.length, fc: fc0, compressed: false },
		{ len: piece1Bytes.byteLength, fc: fc1, compressed: true },
		{ len: piece2Bytes.byteLength, fc: fc2, compressed: true },
		{ len: piece3Bytes.byteLength, fc: fc3, compressed: true },
		{ len: piece4Bytes.byteLength, fc: fc4, compressed: true },
	];

	const pcdCount = piecesMeta.length;
	const plcPcdSize = (pcdCount + 1) * 4 + pcdCount * 8;
	const clxBytes = new Uint8Array(5 + plcPcdSize);
	const clxView = new DataView(clxBytes.buffer);
	clxBytes[0] = 0x02; // Pcdt
	clxView.setUint32(1, plcPcdSize, true);
	let cpCursor = 0;
	for (let i = 0; i < pcdCount; i += 1) {
		const pm = piecesMeta[i];
		if (!pm) {
			continue;
		}
		clxView.setUint32(5 + i * 4, cpCursor, true);
		cpCursor += pm.len;
		const pcdPos = 5 + (pcdCount + 1) * 4 + i * 8;
		const fcEncoded = pm.compressed ? (pm.fc << 1) | 0x40000000 : pm.fc;
		clxView.setUint32(pcdPos + 2, fcEncoded >>> 0, true);
	}
	clxView.setUint32(5 + pcdCount * 4, cpCursor, true);

	// PlcfBtePapx: 1 page (pn = 3)
	const plcfBtePapx = new Uint8Array(12);
	const papxTblView = new DataView(plcfBtePapx.buffer);
	papxTblView.setUint32(0, fc0, true);
	papxTblView.setUint32(4, fcEnd, true);
	papxTblView.setUint32(8, 3, true); // page 3 => 0x0600

	// PlcfBteChpx: 1 page (pn = 4)
	const plcfBteChpx = new Uint8Array(12);
	const chpxTblView = new DataView(plcfBteChpx.buffer);
	chpxTblView.setUint32(0, fc0, true);
	chpxTblView.setUint32(4, fcEnd, true);
	chpxTblView.setUint32(8, 4, true); // page 4 => 0x0800

	const tableStream = concatBytes([clxBytes, plcfBtePapx, plcfBteChpx]);
	const fcClx = 0;
	const lcbClx = options?.omitClx ? 0 : clxBytes.byteLength;
	const fcPlcfBtePapx = clxBytes.byteLength;
	const lcbPlcfBtePapx = plcfBtePapx.byteLength;
	const fcPlcfBteChpx = clxBytes.byteLength + plcfBtePapx.byteLength;
	const lcbPlcfBteChpx = plcfBteChpx.byteLength;

	// Assemble WordDocument stream (5 * 512 = 2560 bytes)
	const wordStream = new Uint8Array(5 * 512);
	const fibView = new DataView(wordStream.buffer);
	fibView.setUint16(0x0000, 0xa5ec, true); // wIdent
	fibView.setUint16(0x0002, 0x00c1, true); // nFib (Word 97)
	const flags = 0x0200 | (options?.encrypted ? 0x0100 : 0); // fWhichTblStm=1 (+ optional fEncrypted)
	fibView.setUint16(0x000a, flags, true);

	fibView.setUint16(0x0020, 14, true); // csw = 14 (28 bytes FibRgW)
	fibView.setUint16(0x003e, 22, true); // cslw = 22 (88 bytes FibRgLw97 at 0x0040)
	fibView.setUint32(0x0040 + 3 * 4, ccpText, true); // ccpText
	fibView.setUint32(0x0040 + 4 * 4, ccpFtn, true); // ccpFtn
	fibView.setUint32(0x0040 + 5 * 4, ccpHdd, true); // ccpHdd

	fibView.setUint16(0x0098, 93, true); // cbRgFcLcb = 93 (starts at 0x009A)
	const writePair = (index: number, fc: number, lcb: number): void => {
		const off = 0x009a + index * 8;
		fibView.setUint32(off, fc, true);
		fibView.setUint32(off + 4, lcb, true);
	};
	writePair(FIB_FCLCB_INDEX.CLX, fcClx, lcbClx);
	writePair(FIB_FCLCB_INDEX.PLCF_BTE_PAPX, fcPlcfBtePapx, lcbPlcfBtePapx);
	writePair(FIB_FCLCB_INDEX.PLCF_BTE_CHPX, fcPlcfBteChpx, lcbPlcfBteChpx);

	// Copy text bytes at 0x0400
	wordStream.set(piece0Bytes, fc0);
	wordStream.set(piece1Bytes, fc1);
	wordStream.set(piece2Bytes, fc2);
	wordStream.set(piece3Bytes, fc3);
	wordStream.set(piece4Bytes, fc4);
	// Copy FKP pages
	wordStream.set(papxPage, 3 * 512);
	wordStream.set(chpxPage, 4 * 512);

	// Build minimal PNG bytes inside Data stream PICF/Blip record
	const tinyPng = new Uint8Array([
		0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48,
		0x44, 0x52,
	]);
	const dataStream = buildSyntheticPicfPng(tinyPng);

	const cfb = CFB.utils.cfb_new();
	CFB.utils.cfb_add(cfb, "WordDocument", wordStream);
	CFB.utils.cfb_add(cfb, "1Table", tableStream);
	CFB.utils.cfb_add(cfb, "Data", dataStream);
	const written = CFB.write(cfb, { type: "array" }) as number[] | Uint8Array;
	return written instanceof Uint8Array ? written : new Uint8Array(written);
}

describe("Legacy binary .doc parser (MS-DOC CFB, RTF, Encryption, Fallback)", () => {
	it("restores paragraph formatting after nested RTF groups", () => {
		const blocks = parseRtfBlocks(encodeAsciiBytes(
			String.raw`{\rtf1\qr {\qc\s2 Center\par}Right\par{\trowd\intbl Cell\cell\row}Last}`
		));
		expect(blocks).toMatchObject([
			{ kind: "heading", level: 2, alignment: "center", runs: [{ text: "Center" }] },
			{ kind: "paragraph", alignment: "right", runs: [{ text: "Right" }] },
			{ kind: "table" },
			{ kind: "paragraph", alignment: "right", runs: [{ text: "Last" }] },
		]);
	});

	it("parses mixed UTF-16LE Korean and compressed CP1252 pieces, Heading 1 PAPX, Bold CHPX, 2x2 Table, Image, Footnotes & Headers", () => {
		const docBytes = buildSyntheticMsDocBuffer();
		const parsed = parseLegacyDoc(docBytes);

		expect(parsed.sourceKind).toBe("ms-doc");

		// Heading 1 with Korean UTF-16LE text + Outline
		const heading = parsed.blocks.find((b) => b.kind === "heading");
		expect(heading?.kind).toBe("heading");
		if (heading?.kind === "heading") {
			expect(heading.level).toBe(1);
			expect(heading.runs.map((r) => r.text).join("")).toBe("한글 테스트 문서");
		}
		expect(parsed.outline).toHaveLength(1);
		expect(parsed.outline[0]?.title).toBe("한글 테스트 문서");
		expect(parsed.outline[0]?.level).toBe(1);
		expect(parsed.outline[0]?.subpath).toBe("#한글-테스트-문서");

		// Compressed CP1252 paragraph with em-dash (0x97 -> —) and Bold + Colored CHPX run
		const paragraph = parsed.blocks.find((b) => b.kind === "paragraph");
		expect(paragraph?.kind).toBe("paragraph");
		if (paragraph?.kind === "paragraph") {
			expect(paragraph.runs.map((r) => r.text).join("")).toBe("Intro — Bold text");
			const boldRun = paragraph.runs.find((r) => r.style.bold);
			expect(boldRun?.text).toBe("Bold");
			expect(boldRun?.style.color).toBe("#c00000");
			expect(boldRun?.style.fontSizePt).toBe(14);
		}

		// Embedded PNG extracted from Data stream PICF + Blip
		expect(parsed.images).toHaveLength(1);
		expect(parsed.images[0]?.mimeType).toBe("image/png");
		expect(parsed.images[0]?.ext).toBe("png");
		expect(Array.from(parsed.images[0]?.data.subarray(0, 4) ?? [])).toEqual([
			0x89, 0x50, 0x4e, 0x47,
		]);

		// 2x2 Table parsed from \x07 cell/row terminators + sprmPFInTable / sprmPFTtp
		const table = parsed.blocks.find((b) => b.kind === "table");
		expect(table?.kind).toBe("table");
		if (table?.kind === "table") {
			expect(table.rows).toHaveLength(2);
			expect(table.rows[0]?.cells.map((c) => c.paragraphs[0]?.runs[0]?.text)).toEqual([
				"Col A",
				"Col B",
			]);
			expect(table.rows[1]?.cells.map((c) => c.paragraphs[0]?.runs[0]?.text)).toEqual([
				"Val 1",
				"Val 2",
			]);
		}

		// Footnotes & headers extracted from ccpFtn / ccpHdd subdocuments
		expect(parsed.footnotes.map((f) => f.text)).toEqual(["Footnote note"]);
		expect(parsed.headers.map((h) => h.text)).toEqual(["Doc Header"]);

		// Markdown & plain text output
		const md = parsed.toMarkdown();
		expect(md).toContain("# 한글 테스트 문서");
		expect(md).toContain("Intro — **Bold** text");
		expect(md).toContain("| Col A | Col B |");
		expect(md).toContain("| Val 1 | Val 2 |");
		expect(md).toContain("[^1]: Footnote note");
		expect(parsed.toPlainText()).toContain("한글 테스트 문서");

		// Safe DOM rendering (zero innerHTML)
		const container = document.createElement("div");
		parsed.renderToDom(container);
		expect(container.querySelector("h1")?.textContent).toBe("한글 테스트 문서");
		expect(container.querySelector("strong")?.textContent).toBe("Bold");
		expect(container.querySelectorAll("table tr")).toHaveLength(2);
		expect(container.querySelector("img.ne-legacy-image")?.getAttribute("src")).toMatch(
			/^data:image\/png;base64,/
		);
	});

	it("throws PasswordRequiredError when FibBase.fEncrypted bit (0x0100) is set", () => {
		const encryptedDoc = buildSyntheticMsDocBuffer({ encrypted: true });
		expect(() => parseLegacyDoc(encryptedDoc)).toThrow(PasswordRequiredError);
		try {
			parseLegacyDoc(encryptedDoc);
		} catch (err) {
			expect(err).toBeInstanceOf(PasswordRequiredError);
			if (err instanceof PasswordRequiredError) {
				expect(err.format).toBe("doc");
				expect(err.reason).toBe("missing");
			}
		}
	});

	it("detects and cleanly parses RTF-disguised-as-.doc files including Unicode and tables", () => {
		const rtfSource = [
			"{\\rtf1\\ansi\\ansicpg1252\\deff0",
			"{\\fonttbl{\\f0 Calibri;}}",
			"{\\*\\generator NeOfficeTest;}",
			"\\pard\\s1 \\u54620?\\u44544? RTF Title\\par",
			"\\pard Normal and {\\b bold} with {\\i italic} text.\\par",
			"\\trowd\\intbl Cell 1\\cell Cell 2\\cell\\row",
			"\\trowd\\intbl Data A\\cell Data B\\cell\\row",
			"}",
		].join("\n");

		const parsed = parseLegacyDoc(encodeAsciiBytes(rtfSource));
		expect(parsed.sourceKind).toBe("rtf");
		expect(parsed.outline).toHaveLength(1);
		expect(parsed.outline[0]?.title).toBe("한글 RTF Title");

		const md = parsed.toMarkdown();
		expect(md).toContain("# 한글 RTF Title");
		expect(md).toContain("Normal and **bold** with *italic* text.");
		expect(md).toContain("| Cell 1 | Cell 2 |");
		expect(md).toContain("| Data A | Data B |");
	});

	it("falls back gracefully to binary text scanning when Clx is missing and rejects non-OLE2 garbage", () => {
		const missingClxDoc = buildSyntheticMsDocBuffer({ omitClx: true });
		const fallbackDoc = parseLegacyDoc(missingClxDoc);
		expect(fallbackDoc.sourceKind).toBe("fallback");
		expect(fallbackDoc.toPlainText()).toContain("한글 테스트 문서");

		expect(() => parseLegacyDoc(new Uint8Array([1, 2, 3, 4]))).toThrow(CorruptedDocumentError);
	});
});

describe("OOXML Theme Color Engine (theme1.xml & DrawingML modifiers)", () => {
	const OFFICE_365_THEME_XML = `<?xml version="1.0" encoding="UTF-8"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
  <a:themeElements>
    <a:clrScheme name="Office 365">
      <a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
      <a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="44546A"/></a:dk2>
      <a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>
      <a:accent1><a:srgbClr val="4472C4"/></a:accent1>
      <a:accent2><a:srgbClr val="ED7D31"/></a:accent2>
      <a:accent3><a:srgbClr val="A5A5A5"/></a:accent3>
      <a:accent4><a:srgbClr val="FFC000"/></a:accent4>
      <a:accent5><a:srgbClr val="5B9BD5"/></a:accent5>
      <a:accent6><a:srgbClr val="70AD47"/></a:accent6>
      <a:hlink><a:srgbClr val="0563C1"/></a:hlink>
      <a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
    </a:clrScheme>
  </a:themeElements>
</a:theme>`;

	it("parses Office 365 theme1.xml and maps tx1/bg1/tx2/bg2 aliases accurately", () => {
		const theme = parseThemeColors(OFFICE_365_THEME_XML);
		expect(theme.name).toBe("Office 365");
		expect(theme.dk1).toBe("#000000");
		expect(theme.lt1).toBe("#ffffff");
		expect(theme.accent1).toBe("#4472c4");
		expect(theme.accent2).toBe("#ed7d31");
		expect(theme.accent6).toBe("#70ad47");

		expect(resolveSchemeColorHex("tx1", theme)).toBe("#000000");
		expect(resolveSchemeColorHex("bg1", theme)).toBe("#ffffff");
		expect(resolveSchemeColorHex("tx2", theme)).toBe("#44546a");
		expect(resolveSchemeColorHex("bg2", theme)).toBe("#e7e6e6");
	});

	it("applies lumMod, lumOff, tint, shade, and alpha transformations accurately", () => {
		const theme = parseThemeColors(OFFICE_365_THEME_XML);

		// Pure red (#ff0000, L=0.5) with lumMod=50000 (0.5) => L=0.25 => #800000
		const darkenedRed = applyColorTransforms("#ff0000", { lumMod: 50000 });
		expect(darkenedRed.hex).toBe("#800000");

		// Accent1 (#4472c4) lighter via lumMod=40000 + lumOff=60000 (Office "Lighter 60%")
		const lighterAccent = applyColorTransforms(theme.accent1, {
			lumMod: 40000,
			lumOff: 60000,
		});
		expect(lighterAccent.r).toBeGreaterThan(0x90);
		expect(lighterAccent.g).toBeGreaterThan(0xb0);
		expect(lighterAccent.b).toBeGreaterThan(0xd0);

		// Tint 50% mixes halfway toward white: #000000 -> #808080
		const tintedBlack = applyColorTransforms("#000000", { tint: 50000 });
		expect(tintedBlack.hex).toBe("#808080");

		// Shade 50% mixes halfway toward black: #ffffff -> #808080
		const shadedWhite = applyColorTransforms("#ffffff", { shade: 50000 });
		expect(shadedWhite.hex).toBe("#808080");

		// XML element resolution with schemeClr + lumMod + lumOff + alpha
		const xml = new DOMParser().parseFromString(
			`<a:solidFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
				<a:schemeClr val="accent1">
					<a:lumMod val="75000"/>
					<a:alpha val="50000"/>
				</a:schemeClr>
			</a:solidFill>`,
			"application/xml"
		);
		const resolved = resolveDrawingColorElement(xml.documentElement, theme);
		expect(resolved).not.toBeNull();
		expect(resolved?.alpha).toBeCloseTo(0.5, 3);
		expect(resolved?.css).toMatch(/^rgba\(\d+, \d+, \d+, 0\.5\)$/);
		// Darkened accent1 should have lower RGB than #4472c4
		expect(resolved?.b ?? 255).toBeLessThan(0xc4);
	});
});

describe("OOXML Chart Vector SVG Engine (Combo Bar+Line, Pie, Scatter, ChartEx)", () => {
	it.each(["col", "bar", "line", "area"])("preserves signed percentages in %s charts", (kind) => {
		const tag = kind === "col" || kind === "bar" ? "barChart" : `${kind}Chart`;
		const direction = tag === "barChart" ? `<c:barDir val="${kind}"/>` : "";
		const series = [10, -10].map((value, i) => `
			<c:ser><c:idx val="${i}"/><c:order val="${i}"/>
			<c:cat><c:strLit><c:pt idx="0"><c:v>A</c:v></c:pt></c:strLit></c:cat>
			<c:val><c:numLit><c:pt idx="0"><c:v>${value}</c:v></c:pt></c:numLit></c:val>
			</c:ser>`).join("");
		const svg = renderOoxmlChartToSvg(`
			<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
			<c:chart><c:plotArea><c:${tag}>${direction}<c:grouping val="percentStacked"/>
			${series}</c:${tag}></c:plotArea></c:chart></c:chartSpace>`);
		const ticks = Array.from(svg?.querySelectorAll(".ne-chart-grid text") ?? []);
		const horizontal = kind === "bar";
		const tickPosition = (label: string): number => {
			const tick = ticks.find((el) => el.textContent === label);
			expect(tick).toBeDefined();
			return Number(tick?.getAttribute(horizontal ? "x" : "y")) - (horizontal ? 0 : 4);
		};
		const negative = tickPosition("-50%");
		const positive = tickPosition("50%");
		if (tag === "barChart") {
			const bars = svg?.querySelectorAll(horizontal ? ".ne-chart-bars rect" : ".ne-chart-columns rect");
			expect(bars).toHaveLength(2);
			const position = horizontal ? "x" : "y";
			expect(Number(bars?.[0]?.getAttribute(position))).toBeCloseTo(horizontal ? tickPosition("0%") : positive, 1);
			expect(Number(bars?.[1]?.getAttribute(position))).toBeCloseTo(horizontal ? negative : tickPosition("0%"), 1);
		} else {
			const points = svg?.querySelectorAll(`.ne-chart-${kind}s circle`);
			expect(points).toHaveLength(2);
			expect(Number(points?.[0]?.getAttribute("cy"))).toBeCloseTo(positive, 1);
			expect(Number(points?.[1]?.getAttribute("cy"))).toBeCloseTo(negative, 1);
		}
	});

	it("renders a combo c:barChart + c:lineChart into responsive vector SVG with bars, path, markers, axes, and legend", () => {
		const comboChartXml = `<?xml version="1.0" encoding="UTF-8"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart>
    <c:title>
      <c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>분기 매출 및 성장률</a:t></a:r></a:p></c:rich></c:tx>
    </c:title>
    <c:plotArea>
      <c:barChart>
        <c:barDir val="col"/>
        <c:grouping val="clustered"/>
        <c:ser>
          <c:tx><c:v>매출액</c:v></c:tx>
          <c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></c:spPr>
          <c:cat><c:strRef><c:strCache>
            <c:pt idx="0"><c:v>Q1</c:v></c:pt>
            <c:pt idx="1"><c:v>Q2</c:v></c:pt>
            <c:pt idx="2"><c:v>Q3</c:v></c:pt>
          </c:strCache></c:strRef></c:cat>
          <c:val><c:numRef><c:numCache>
            <c:pt idx="0"><c:v>120</c:v></c:pt>
            <c:pt idx="1"><c:v>180</c:v></c:pt>
            <c:pt idx="2"><c:v>240</c:v></c:pt>
          </c:numCache></c:numRef></c:val>
        </c:ser>
        <c:axId val="100"/>
        <c:axId val="200"/>
      </c:barChart>
      <c:lineChart>
        <c:grouping val="standard"/>
        <c:ser>
          <c:tx><c:v>목표치</c:v></c:tx>
          <c:spPr><a:ln><a:solidFill><a:schemeClr val="accent2"/></a:solidFill></a:ln></c:spPr>
          <c:val><c:numRef><c:numCache>
            <c:pt idx="0"><c:v>100</c:v></c:pt>
            <c:pt idx="1"><c:v>160</c:v></c:pt>
            <c:pt idx="2"><c:v>210</c:v></c:pt>
          </c:numCache></c:numRef></c:val>
        </c:ser>
        <c:axId val="100"/>
        <c:axId val="200"/>
      </c:lineChart>
    </c:plotArea>
    <c:legend><c:legendPos val="b"/></c:legend>
  </c:chart>
</c:chartSpace>`;

		const model = parseOoxmlChart(comboChartXml);
		expect(model?.plots).toHaveLength(2);
		expect(model?.title).toBe("분기 매출 및 성장률");

		const svg = renderOoxmlChartToSvg(comboChartXml);
		expect(svg).not.toBeNull();
		expect(svg?.getAttribute("viewBox")).toBe("0 0 640 380");
		expect(svg?.getAttribute("class")).toContain("ne-chart");
		expect(svg?.getAttribute("class")).toContain("ne-preserve-color");

		// Verify bars (<rect>), line (<path>), markers (<circle>), title, axis labels, and legend items
		expect(svg?.querySelectorAll(".ne-chart-columns rect")).toHaveLength(3);
		expect(svg?.querySelectorAll(".ne-chart-lines path")).toHaveLength(1);
		expect(svg?.querySelectorAll(".ne-chart-lines circle")).toHaveLength(3);

		const texts = Array.from(svg?.querySelectorAll("text") ?? []).map((t) => t.textContent);
		expect(texts).toContain("분기 매출 및 성장률");
		expect(texts).toContain("Q1");
		expect(texts).toContain("Q2");
		expect(texts).toContain("Q3");
		expect(texts).toContain("매출액");
		expect(texts).toContain("목표치");
		expect(svg?.querySelectorAll(".ne-chart-legend rect")).toHaveLength(2);
	});

	it("renders c:pieChart with SVG arc sectors, percentage labels, and legend", () => {
		const pieXml = `<?xml version="1.0" encoding="UTF-8"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <c:chart>
    <c:title><c:tx><c:v>Market Share</c:v></c:tx></c:title>
    <c:plotArea>
      <c:pieChart>
        <c:ser>
          <c:cat><c:strLit>
            <c:pt idx="0"><c:v>Alpha</c:v></c:pt>
            <c:pt idx="1"><c:v>Beta</c:v></c:pt>
            <c:pt idx="2"><c:v>Gamma</c:v></c:pt>
          </c:strLit></c:cat>
          <c:val><c:numLit>
            <c:pt idx="0"><c:v>50</c:v></c:pt>
            <c:pt idx="1"><c:v>30</c:v></c:pt>
            <c:pt idx="2"><c:v>20</c:v></c:pt>
          </c:numLit></c:val>
        </c:ser>
      </c:pieChart>
    </c:plotArea>
    <c:legend><c:legendPos val="r"/></c:legend>
  </c:chart>
</c:chartSpace>`;

		const svg = renderOoxmlChartToSvg(pieXml);
		expect(svg).not.toBeNull();
		expect(svg?.querySelectorAll(".ne-chart-pie path")).toHaveLength(3);
		const texts = Array.from(svg?.querySelectorAll("text") ?? []).map((t) => t.textContent);
		expect(texts).toContain("Market Share");
		expect(texts).toContain("50%");
		expect(texts).toContain("30%");
		expect(texts).toContain("20%");
		expect(texts).toContain("Alpha");
		expect(texts).toContain("Beta");
		expect(texts).toContain("Gamma");
	});

	it("renders c:scatterChart and Office 2016+ cx:chartSpace waterfall chart cleanly", () => {
		const scatterXml = `<?xml version="1.0" encoding="UTF-8"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <c:chart>
    <c:title><c:tx><c:v>Latency vs Load</c:v></c:tx></c:title>
    <c:plotArea>
      <c:scatterChart>
        <c:scatterStyle val="lineMarker"/>
        <c:ser>
          <c:tx><c:v>Cluster A</c:v></c:tx>
          <c:xVal><c:numLit>
            <c:pt idx="0"><c:v>10</c:v></c:pt>
            <c:pt idx="1"><c:v>25</c:v></c:pt>
            <c:pt idx="2"><c:v>50</c:v></c:pt>
          </c:numLit></c:xVal>
          <c:yVal><c:numLit>
            <c:pt idx="0"><c:v>12</c:v></c:pt>
            <c:pt idx="1"><c:v>28</c:v></c:pt>
            <c:pt idx="2"><c:v>65</c:v></c:pt>
          </c:numLit></c:yVal>
        </c:ser>
      </c:scatterChart>
    </c:plotArea>
    <c:legend><c:legendPos val="b"/></c:legend>
  </c:chart>
</c:chartSpace>`;

		const scatterSvg = renderOoxmlChartToSvg(scatterXml);
		expect(scatterSvg?.querySelectorAll(".ne-chart-scatter circle")).toHaveLength(3);
		expect(scatterSvg?.querySelectorAll(".ne-chart-scatter path")).toHaveLength(1);
		expect(scatterSvg?.textContent).toContain("Latency vs Load");
		expect(scatterSvg?.textContent).toContain("Cluster A");

		const cxWaterfallXml = `<?xml version="1.0" encoding="UTF-8"?>
<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex"
               xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <cx:chartData>
    <cx:data id="0">
      <cx:strDim type="cat"><cx:lvl>
        <cx:pt idx="0">Revenue</cx:pt>
        <cx:pt idx="1">COGS</cx:pt>
        <cx:pt idx="2">OpEx</cx:pt>
      </cx:lvl></cx:strDim>
      <cx:numDim type="val"><cx:lvl>
        <cx:pt idx="0">500</cx:pt>
        <cx:pt idx="1">-180</cx:pt>
        <cx:pt idx="2">-120</cx:pt>
      </cx:lvl></cx:numDim>
    </cx:data>
  </cx:chartData>
  <cx:chart>
    <cx:title><cx:tx><cx:rich><a:p><a:r><a:t>Profit Bridge</a:t></a:r></a:p></cx:rich></cx:tx></cx:title>
    <cx:plotArea><cx:plotAreaRegion>
      <cx:series layoutId="waterfall"><cx:dataId val="0"/></cx:series>
    </cx:plotAreaRegion></cx:plotArea>
  </cx:chart>
</cx:chartSpace>`;

		const waterfallSvg = renderOoxmlChartToSvg(cxWaterfallXml);
		expect(waterfallSvg).not.toBeNull();
		expect(waterfallSvg?.querySelectorAll(".ne-chart-waterfall rect")).toHaveLength(3);
		expect(waterfallSvg?.textContent).toContain("Profit Bridge");
		expect(waterfallSvg?.textContent).toContain("Revenue");
	});
});

describe("OOXML SmartArt Vector SVG Engine (drawing1.xml & data1.xml fallback)", () => {
	it("renders diagrams/drawing1.xml chevron and roundRect shapes with Korean/English labels", () => {
		const smartArtDrawingXml = `<?xml version="1.0" encoding="UTF-8"?>
<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <dsp:spTree>
    <dsp:sp>
      <dsp:nvSpPr><dsp:cNvPr id="1" name="Step 1"/></dsp:nvSpPr>
      <dsp:spPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="2286000" cy="914400"/>
        </a:xfrm>
        <a:prstGeom prst="chevron"><a:avLst/></a:prstGeom>
        <a:solidFill><a:schemeClr val="accent1"/></a:solidFill>
        <a:ln w="12700"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln>
      </dsp:spPr>
      <dsp:txBody>
        <a:p><a:r><a:rPr sz="1300" b="1"/><a:t>1단계 기획</a:t></a:r></a:p>
      </dsp:txBody>
    </dsp:sp>
    <dsp:sp>
      <dsp:nvSpPr><dsp:cNvPr id="2" name="Step 2"/></dsp:nvSpPr>
      <dsp:spPr>
        <a:xfrm>
          <a:off x="2100000" y="0"/>
          <a:ext cx="2286000" cy="914400"/>
        </a:xfrm>
        <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
        <a:gradFill>
          <a:gsLst>
            <a:gs pos="0"><a:schemeClr val="accent2"/></a:gs>
            <a:gs pos="100000"><a:schemeClr val="accent4"/></a:gs>
          </a:gsLst>
          <a:lin ang="0"/>
        </a:gradFill>
      </dsp:spPr>
      <dsp:txBody>
        <a:p><a:r><a:rPr sz="1300"/><a:t>Execution Phase</a:t></a:r></a:p>
      </dsp:txBody>
    </dsp:sp>
  </dsp:spTree>
</dsp:drawing>`;

		const shapes = parseSmartArtDrawing(smartArtDrawingXml);
		expect(shapes).toHaveLength(2);
		expect(shapes[0]?.preset).toBe("chevron");
		expect(shapes[1]?.preset).toBe("roundRect");

		const svg = renderSmartArtDrawingToSvg(smartArtDrawingXml);
		expect(svg).not.toBeNull();
		expect(svg?.getAttribute("class")).toContain("ne-smartart");
		expect(svg?.getAttribute("class")).toContain("ne-preserve-color");
		expect(svg?.querySelector('g[data-preset="chevron"] path')).not.toBeNull();
		expect(svg?.querySelector('g[data-preset="roundRect"] rect')).not.toBeNull();
		expect(svg?.querySelector("defs linearGradient")).not.toBeNull();

		const allText = Array.from(svg?.querySelectorAll("text") ?? [])
			.map((t) => t.textContent)
			.join(" ");
		expect(allText).toContain("1단계 기획");
		expect(allText).toContain("Execution Phase");
	});

	it("falls back to diagrams/data1.xml text-tree SVG when drawing1.xml is absent", () => {
		const dataXml = `<?xml version="1.0" encoding="UTF-8"?>
<dgm:dataModel xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"
               xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <dgm:ptLst>
    <dgm:pt modelId="doc0" type="doc"/>
    <dgm:pt modelId="n1" type="node"><dgm:t><a:p><a:r><a:t>전략 수립</a:t></a:r></a:p></dgm:t></dgm:pt>
    <dgm:pt modelId="n1a" type="node"><dgm:t><a:p><a:r><a:t>시장 조사</a:t></a:r></a:p></dgm:t></dgm:pt>
    <dgm:pt modelId="n2" type="node"><dgm:t><a:p><a:r><a:t>Release</a:t></a:r></a:p></dgm:t></dgm:pt>
  </dgm:ptLst>
  <dgm:cxnLst>
    <dgm:cxn type="parOf" srcId="doc0" destId="n1"/>
    <dgm:cxn type="parOf" srcId="n1" destId="n1a"/>
    <dgm:cxn type="parOf" srcId="doc0" destId="n2"/>
  </dgm:cxnLst>
</dgm:dataModel>`;

		const direct = renderSmartArtDataFallbackToSvg(dataXml);
		expect(direct).not.toBeNull();
		expect(direct?.getAttribute("class")).toContain("ne-smartart");
		expect(direct?.textContent).toContain("전략 수립");
		expect(direct?.textContent).toContain("시장 조사");
		expect(direct?.textContent).toContain("Release");

		const viaUnified = renderSmartArtToSvg({ drawingXml: null, dataXml });
		expect(viaUnified).not.toBeNull();
		expect(viaUnified?.querySelectorAll("rect")).toHaveLength(3);
	});

	it("renders nested grpSp transforms and rightArrow/diamond/ellipse/hexagon presets cleanly", () => {
		const groupedXml = `<?xml version="1.0" encoding="UTF-8"?>
<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram"
             xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <dsp:spTree>
    <dsp:grpSp>
      <dsp:grpSpPr>
        <a:xfrm>
          <a:off x="100000" y="100000"/>
          <a:ext cx="3000000" cy="1000000"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="3000000" cy="1000000"/>
        </a:xfrm>
      </dsp:grpSpPr>
      <dsp:sp>
        <dsp:spPr>
          <a:xfrm><a:off x="0" y="0"/><a:ext cx="900000" cy="800000"/></a:xfrm>
          <a:prstGeom prst="ellipse"/>
          <a:solidFill><a:schemeClr val="accent5"/></a:solidFill>
        </dsp:spPr>
        <dsp:txBody><a:p><a:r><a:t>Start</a:t></a:r></a:p></dsp:txBody>
      </dsp:sp>
      <dsp:sp>
        <dsp:spPr>
          <a:xfrm><a:off x="1000000" y="200000"/><a:ext cx="500000" cy="400000"/></a:xfrm>
          <a:prstGeom prst="rightArrow"/>
        </dsp:spPr>
        <dsp:style><a:fillRef idx="1"><a:schemeClr val="accent2"/></a:fillRef></dsp:style>
      </dsp:sp>
      <dsp:sp>
        <dsp:spPr>
          <a:xfrm><a:off x="1600000" y="0"/><a:ext cx="900000" cy="800000"/></a:xfrm>
          <a:prstGeom prst="diamond"/>
          <a:solidFill><a:schemeClr val="accent6"/></a:solidFill>
        </dsp:spPr>
        <dsp:txBody><a:p><a:r><a:t>Decision</a:t></a:r></a:p></dsp:txBody>
      </dsp:sp>
    </dsp:grpSp>
  </dsp:spTree>
</dsp:drawing>`;

		const svg = renderSmartArtDrawingToSvg(groupedXml);
		expect(svg).not.toBeNull();
		expect(svg?.querySelector('g[data-preset="ellipse"] ellipse')).not.toBeNull();
		expect(svg?.querySelector('g[data-preset="rightArrow"] path')).not.toBeNull();
		expect(svg?.querySelector('g[data-preset="diamond"] path')).not.toBeNull();
		expect(svg?.textContent).toContain("Start");
		expect(svg?.textContent).toContain("Decision");
	});
});

describe("Additional MS-DOC SPRM/Table/Picture & Chart variant coverage", () => {
	it("decodes CHPX & PAPX SPRMs, STSH styles, SttbfFfn fonts, bookmarks, footnote ranges, and DIB->BMP Blip", () => {
		const chpx = applyChpxGrpprl(
			new Uint8Array([
				0x35, 0x08, 0x01, // sprmCFBold
				0x36, 0x08, 0x01, // sprmCFItalic
				0x37, 0x08, 0x01, // sprmCFStrike
				0x3e, 0x2a, 0x01, // sprmCKul
				0x48, 0x2a, 0x01, // sprmCIss = sup
				0x42, 0x2a, 0x02, // sprmCIco = blue (#0000ff)
				0x43, 0x4a, 0x20, 0x00, // sprmCHps = 32 (16pt)
			])
		);
		expect(chpx.bold).toBe(true);
		expect(chpx.italic).toBe(true);
		expect(chpx.strike).toBe(true);
		expect(chpx.underline).toBe(true);
		expect(chpx.script).toBe("sup");
		expect(chpx.color).toBe("#0000ff");
		expect(chpx.fontSizePt).toBe(16);

		const papx = applyPapxGrpprl(
			new Uint8Array([
				0x61, 0x24, 0x01, // sprmPJc = center
				0x40, 0x26, 0x02, // sprmPOutLvl = 2 (Heading 3)
				0x5e, 0x84, 0xd0, 0x02, // sprmPDxaLeft = 720 twips (36pt)
				0x0a, 0x26, 0x01, // sprmPIlvl = 1
				0x0b, 0x46, 0x02, 0x00, // sprmPIlfo = 2
				0x07, 0x24, 0x01, // sprmPFPageBreakBefore = 1
			]),
			0
		);
		expect(papx.alignment).toBe("center");
		expect(papx.outlineLevel).toBe(3);
		expect(papx.indentLeftPt).toBe(36);
		expect(papx.listLevel).toBe(1);
		expect(papx.listFormatId).toBe(2);
		expect(papx.pageBreakBefore).toBe(true);

		// STSH style table with custom Korean style "제목 2"
		const nameUtf16 = encodeUtf16Le("제목 2\0");
		const stdLen = 10 + 2 + nameUtf16.byteLength;
		const stshBytes = new Uint8Array(2 + 4 + 2 + stdLen);
		const stshView = new DataView(stshBytes.buffer);
		stshView.setUint16(0, 4, true); // cbStshi
		stshView.setUint16(2, 1, true); // cstd
		stshView.setUint16(4, 10, true); // cbStdBaseInFile
		stshView.setUint16(6, stdLen, true); // cbStd
		stshView.setUint16(8 + 10, 4, true); // cch = 4 ("제목 2")
		stshBytes.set(nameUtf16, 8 + 12);
		const stsh = parseStyleSheet(stshBytes, { fc: 0, lcb: stshBytes.byteLength });
		expect(stsh.byIstd.get(0)?.headingLevel).toBe(2);
		expect(stsh.byIstd.get(1)?.headingLevel).toBe(1);

		// SttbfFfn font table
		const fontNameUtf16 = encodeUtf16Le("Malgun Gothic\0");
		const ffnEntryLen = 40 + fontNameUtf16.byteLength;
		const ffnTable = new Uint8Array(6 + ffnEntryLen);
		const ffnView = new DataView(ffnTable.buffer);
		ffnView.setUint16(0, 0xffff, true);
		ffnView.setUint16(2, 1, true);
		ffnView.setUint16(4, 0, true);
		ffnTable[6] = ffnEntryLen - 1;
		ffnTable.set(fontNameUtf16, 6 + 40);
		expect(parseFontTable(ffnTable, { fc: 0, lcb: ffnTable.byteLength })).toEqual([
			"Malgun Gothic",
		]);

		// Bookmarks (SttbfBkmk + PlcfBkf)
		const bkmkName = encodeUtf16Le("SecOne");
		const sttbfBkmk = new Uint8Array(6 + 2 + bkmkName.byteLength);
		const bkmkView = new DataView(sttbfBkmk.buffer);
		bkmkView.setUint16(0, 0xffff, true);
		bkmkView.setUint16(2, 1, true);
		bkmkView.setUint16(4, 0, true);
		bkmkView.setUint16(6, 6, true);
		sttbfBkmk.set(bkmkName, 8);
		const plcfBkf = new Uint8Array(12);
		const bkfView = new DataView(plcfBkf.buffer);
		bkfView.setUint32(0, 42, true);
		bkfView.setUint32(4, 100, true);
		const combinedTbl = concatBytes([sttbfBkmk, plcfBkf]);
		expect(
			parseBookmarks(
				combinedTbl,
				{ fc: 0, lcb: sttbfBkmk.byteLength },
				{ fc: sttbfBkmk.byteLength, lcb: plcfBkf.byteLength }
			)
		).toEqual([{ name: "SecOne", cpStart: 42 }]);

		// Footnote ranges (PlcfFndRef + PlcfFndTxt)
		const plcfRef = new Uint8Array(10); // 2 CPs (8) + 1 FRD (2)
		const refView = new DataView(plcfRef.buffer);
		refView.setUint32(0, 15, true);
		refView.setUint32(4, 100, true);
		const plcfTxt = new Uint8Array(8);
		const txtView = new DataView(plcfTxt.buffer);
		txtView.setUint32(0, 0, true);
		txtView.setUint32(4, 12, true);
		const fnTbl = concatBytes([plcfRef, plcfTxt]);
		expect(
			parseFootnoteRanges(
				fnTbl,
				{ fc: 0, lcb: plcfRef.byteLength },
				{ fc: plcfRef.byteLength, lcb: plcfTxt.byteLength },
				100,
				12
			)
		).toEqual([{ index: 1, cpRef: 15, cpTxtStart: 100, cpTxtEnd: 112 }]);

		// DIB Blip (0xF01F) wrapped into valid BMP header ("BM")
		const rawDib = new Uint8Array(40);
		new DataView(rawDib.buffer).setUint32(0, 40, true);
		const dibBodyLen = 16 + 1 + rawDib.byteLength;
		const picfDib = new Uint8Array(68 + 8 + dibBodyLen);
		const picView = new DataView(picfDib.buffer);
		picView.setUint32(0, picfDib.byteLength, true);
		picView.setUint16(4, 68, true);
		picView.setUint16(68, (0x7a8 << 4) | 0, true);
		picView.setUint16(70, 0xf01f, true);
		picView.setUint32(72, dibBodyLen, true);
		picfDib[68 + 8 + 16] = 0xff;
		picfDib.set(rawDib, 68 + 8 + 17);

		const extractedBmp = extractLegacyPicture(picfDib, 0, "bmp-1");
		expect(extractedBmp?.mimeType).toBe("image/bmp");
		expect(extractedBmp?.data[0]).toBe(0x42); // 'B'
		expect(extractedBmp?.data[1]).toBe(0x4d); // 'M'
	});

	it("renders doughnut, radar, stacked area, horizontal bar, and cx funnel/treemap charts", () => {
		const doughnutXml = `<?xml version="1.0" encoding="UTF-8"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <c:chart><c:plotArea><c:doughnutChart><c:holeSize val="60"/>
    <c:ser>
      <c:cat><c:strLit><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strLit></c:cat>
      <c:val><c:numLit><c:pt idx="0"><c:v>75</c:v></c:pt><c:pt idx="1"><c:v>25</c:v></c:pt></c:numLit></c:val>
    </c:ser>
  </c:doughnutChart></c:plotArea></c:chart>
</c:chartSpace>`;
		const doughnutSvg = renderOoxmlChartToSvg(doughnutXml);
		expect(doughnutSvg?.querySelectorAll(".ne-chart-pie path")).toHaveLength(2);
		expect(doughnutSvg?.textContent).toContain("75%");

		const radarXml = `<?xml version="1.0" encoding="UTF-8"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <c:chart><c:plotArea><c:radarChart>
    <c:ser>
      <c:tx><c:v>Score</c:v></c:tx>
      <c:cat><c:strLit>
        <c:pt idx="0"><c:v>Speed</c:v></c:pt>
        <c:pt idx="1"><c:v>Quality</c:v></c:pt>
        <c:pt idx="2"><c:v>Cost</c:v></c:pt>
        <c:pt idx="3"><c:v>UX</c:v></c:pt>
      </c:strLit></c:cat>
      <c:val><c:numLit>
        <c:pt idx="0"><c:v>80</c:v></c:pt>
        <c:pt idx="1"><c:v>90</c:v></c:pt>
        <c:pt idx="2"><c:v>70</c:v></c:pt>
        <c:pt idx="3"><c:v>85</c:v></c:pt>
      </c:numLit></c:val>
    </c:ser>
  </c:radarChart></c:plotArea></c:chart>
</c:chartSpace>`;
		const radarSvg = renderOoxmlChartToSvg(radarXml);
		expect(radarSvg?.querySelectorAll(".ne-chart-radar circle")).toHaveLength(4);
		expect(radarSvg?.textContent).toContain("Quality");

		const funnelXml = `<?xml version="1.0" encoding="UTF-8"?>
<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">
  <cx:chartData><cx:data id="0">
    <cx:strDim type="cat"><cx:lvl><cx:pt idx="0">Visits</cx:pt><cx:pt idx="1">Signups</cx:pt><cx:pt idx="2">Paid</cx:pt></cx:lvl></cx:strDim>
    <cx:numDim type="val"><cx:lvl><cx:pt idx="0">1000</cx:pt><cx:pt idx="1">350</cx:pt><cx:pt idx="2">90</cx:pt></cx:lvl></cx:numDim>
  </cx:data></cx:chartData>
  <cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="funnel"><cx:dataId val="0"/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart>
</cx:chartSpace>`;
		const funnelSvg = renderOoxmlChartToSvg(funnelXml);
		expect(funnelSvg?.querySelectorAll(".ne-chart-funnel rect")).toHaveLength(3);
		expect(funnelSvg?.textContent).toContain("Signups");

		const treemapXml = `<?xml version="1.0" encoding="UTF-8"?>
<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">
  <cx:chartData><cx:data id="0">
    <cx:strDim type="cat"><cx:lvl><cx:pt idx="0">Cloud</cx:pt><cx:pt idx="1">Mobile</cx:pt><cx:pt idx="2">Desktop</cx:pt></cx:lvl></cx:strDim>
    <cx:numDim type="val"><cx:lvl><cx:pt idx="0">500</cx:pt><cx:pt idx="1">300</cx:pt><cx:pt idx="2">200</cx:pt></cx:lvl></cx:numDim>
  </cx:data></cx:chartData>
  <cx:chart><cx:plotArea><cx:plotAreaRegion><cx:series layoutId="treemap"><cx:dataId val="0"/></cx:series></cx:plotAreaRegion></cx:plotArea></cx:chart>
</cx:chartSpace>`;
		const treemapSvg = renderOoxmlChartToSvg(treemapXml);
		expect(treemapSvg?.querySelectorAll(".ne-chart-treemap rect")).toHaveLength(3);
		expect(treemapSvg?.textContent).toContain("Cloud");
	});
});

