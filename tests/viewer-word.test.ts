import { webcrypto } from "node:crypto";
import * as CFB from "cfb";
import { unzipSync, zipSync } from "fflate";
import UTIF from "utif2";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
	CorruptedDocumentError,
	createEmptySanitizationReport,
	parseEmbedSubpath,
	PasswordRequiredError,
	type FormatRenderContext,
	type SanitizationReport,
} from "../src/contracts/types";
import {
	deobfuscateOdttfFontBytes,
	hasValidSfntMagic,
} from "../src/core/ooxml";
import {
	extractDocxCommentsFromXml,
	parseOdtDocument,
	prepareDocxPackage,
	wordFormatAdapter,
	WordRenderSession,
} from "../src/formats/word";
import { extractDocxCommentAnchorsFromXml } from "../src/formats/word/docx-preprocessor";
import { NeOfficeCacheStore } from "../src/storage/indexeddb-cache";
import {
	clearAllSharedDocumentCaches,
	invalidateSharedDocumentCachesByPath,
	SharedDocumentCache,
	type CachedDocumentLease,
} from "../src/utils/document-cache";

const utf8Encoder = new TextEncoder();
const utf8Decoder = new TextDecoder("utf-8");

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	const copy = new ArrayBuffer(bytes.byteLength);
	new Uint8Array(copy).set(bytes);
	return copy;
}

function buildValidRgbaTiff(width: number, height: number): Uint8Array {
	const pixelOffset = 2048;
	const byteCount = width * height * 4;
	const rgba = new Uint8Array(byteCount);
	for (let i = 0; i < byteCount; i += 4) {
		rgba[i] = 34;
		rgba[i + 1] = 102;
		rgba[i + 2] = 204;
		rgba[i + 3] = 255;
	}
	const ifd: Record<string, unknown> = {
		t256: [width],
		t257: [height],
		t258: [8, 8, 8, 8],
		t259: [1],
		t262: [2],
		t273: [pixelOffset],
		t277: [4],
		t278: [height],
		t279: [byteCount],
		t282: [[150, 1]],
		t283: [[150, 1]],
		t284: [1],
		t296: [2],
		t338: [1],
	};
	const header = new Uint8Array(UTIF.encode([ifd]));
	const out = new Uint8Array(pixelOffset + byteCount);
	out.set(header, 0);
	out.set(rgba, pixelOffset);
	return out;
}

function buildRichWordPackage(options?: { withMacros?: boolean; withComments?: boolean }): Uint8Array {
	const withMacros = Boolean(options?.withMacros);
	const withComments = Boolean(options?.withComments);

	const mainDocContentType = withMacros
		? "application/vnd.ms-word.document.macroEnabled.main+xml"
		: "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";

	const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="svg" ContentType="image/svg+xml"/>
  <Default Extension="tiff" ContentType="image/tiff"/>
  ${withMacros ? '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>' : ""}
  <Override PartName="/word/document.xml" ContentType="${mainDocContentType}"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
  ${withComments ? '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>' : ""}
</Types>`;

	const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

	const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:pPr><w:outlineLvl w:val="1"/></w:pPr>
  </w:style>
</w:styles>`;

	const documentRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdSvg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/diagram.svg"/>
  <Relationship Id="rIdTiff" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/photo.tiff"/>
  <Relationship Id="rIdChart1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/>
  ${withComments ? '<Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>' : ""}
  ${withMacros ? '<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>' : ""}
</Relationships>`;

	const barChartXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart>
    <c:title>
      <c:tx>
        <c:rich>
          <a:bodyPr/>
          <a:p><a:r><a:t>Quarterly Revenue</a:t></a:r></a:p>
        </c:rich>
      </c:tx>
    </c:title>
    <c:plotArea>
      <c:barChart>
        <c:barDir val="col"/>
        <c:grouping val="clustered"/>
        <c:ser>
          <c:idx val="0"/>
          <c:order val="0"/>
          <c:tx><c:v>2026</c:v></c:tx>
          <c:cat>
            <c:strRef>
              <c:strCache>
                <c:ptCount val="3"/>
                <c:pt idx="0"><c:v>Q1</c:v></c:pt>
                <c:pt idx="1"><c:v>Q2</c:v></c:pt>
                <c:pt idx="2"><c:v>Q3</c:v></c:pt>
              </c:strCache>
            </c:strRef>
          </c:cat>
          <c:val>
            <c:numRef>
              <c:numCache>
                <c:ptCount val="3"/>
                <c:pt idx="0"><c:v>120</c:v></c:pt>
                <c:pt idx="1"><c:v>185</c:v></c:pt>
                <c:pt idx="2"><c:v>240</c:v></c:pt>
              </c:numCache>
            </c:numRef>
          </c:val>
        </c:ser>
      </c:barChart>
    </c:plotArea>
  </c:chart>
</c:chartSpace>`;

	const pandocSvg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 120 60" onload="alert('xss')">
  <script>window.pwned = true;</script>
  <rect x="8" y="8" width="104" height="44" fill="#2563eb" onclick="evil()"/>
  <image href="https://tracker.example/pixel.png" width="1" height="1"/>
</svg>`;

	const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document
  xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"
  xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
  xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
  <w:body>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>Overview</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t xml:space="preserve">Relativistic energy equation: </w:t></w:r>
      <m:oMath>
        <m:r><m:t>E=m</m:t></m:r>
        <m:sSup>
          <m:e><m:r><m:t>c</m:t></m:r></m:e>
          <m:sup><m:r><m:t>2</m:t></m:r></m:sup>
        </m:sSup>
      </m:oMath>
    </w:p>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading2"/></w:pPr>
      <w:r><w:t>Methods</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>Experimental benchmark protocol details.</w:t></w:r>
      <w:r><w:br w:type="page"/></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>Methods continued on the next page.</w:t></w:r>
    </w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Metric</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Value</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Accuracy</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>99.2%</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p>
      <w:r>
        <w:drawing>
          <wp:inline>
            <wp:extent cx="914400" cy="457200"/>
            <wp:docPr id="1" name="PandocDiagram"/>
            <a:graphic>
              <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <pic:pic>
                  <pic:nvPicPr>
                    <pic:cNvPr id="1" name="diagram.svg"/>
                    <pic:cNvPicPr/>
                  </pic:nvPicPr>
                  <pic:blipFill>
                    <a:blip r:embed="rIdSvg"/>
                    <a:stretch><a:fillRect/></a:stretch>
                  </pic:blipFill>
                  <pic:spPr>
                    <a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                  </pic:spPr>
                </pic:pic>
              </a:graphicData>
            </a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>
    <w:p>
      <w:r>
        <w:drawing>
          <wp:inline>
            <wp:extent cx="914400" cy="914400"/>
            <wp:docPr id="2" name="TiffPhoto"/>
            <a:graphic>
              <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <pic:pic>
                  <pic:nvPicPr>
                    <pic:cNvPr id="2" name="photo.tiff"/>
                    <pic:cNvPicPr/>
                  </pic:nvPicPr>
                  <pic:blipFill>
                    <a:blip r:embed="rIdTiff"/>
                    <a:stretch><a:fillRect/></a:stretch>
                  </pic:blipFill>
                  <pic:spPr>
                    <a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                  </pic:spPr>
                </pic:pic>
              </a:graphicData>
            </a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>
    <w:p>
      <w:r>
        <w:drawing>
          <wp:inline>
            <wp:extent cx="3657600" cy="2286000"/>
            <wp:docPr id="3" name="RevenueChart"/>
            <a:graphic>
              <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
                <c:chart r:id="rIdChart1"/>
              </a:graphicData>
            </a:graphic>
          </wp:inline>
        </w:drawing>
      </w:r>
    </w:p>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>Conclusion</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>Final summary paragraph for concluding remarks.</w:t></w:r>
    </w:p>
    <w:sectPr>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
    </w:sectPr>
  </w:body>
</w:document>`;

	const entries: Record<string, Uint8Array> = {
		"[Content_Types].xml": utf8Encoder.encode(contentTypesXml),
		"_rels/.rels": utf8Encoder.encode(rootRelsXml),
		"word/styles.xml": utf8Encoder.encode(stylesXml),
		"word/_rels/document.xml.rels": utf8Encoder.encode(documentRelsXml),
		"word/document.xml": utf8Encoder.encode(documentXml),
		"word/charts/chart1.xml": utf8Encoder.encode(barChartXml),
		"word/media/diagram.svg": utf8Encoder.encode(pandocSvg),
		"word/media/photo.tiff": buildValidRgbaTiff(4, 4),
	};

	if (withMacros) {
		entries["word/vbaProject.bin"] = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0x01, 0x02, 0x03]);
	}
	if (withComments) {
		entries["word/comments.xml"] = utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="0" w:author="Reviewer" w:date="2026-05-01T10:00:00Z">
    <w:p><w:r><w:t>Verify relativistic equation notation.</w:t></w:r></w:p>
  </w:comment>
</w:comments>`);
	}

	return zipSync(entries, { level: 6 });
}

function concatBytes(...chunks: readonly Uint8Array[]): Uint8Array {
	const out = new Uint8Array(chunks.reduce((sum, c) => sum + c.byteLength, 0));
	let offset = 0;
	for (const chunk of chunks) {
		out.set(chunk, offset);
		offset += chunk.byteLength;
	}
	return out;
}

function bytesToBase64(bytes: Uint8Array): string {
	let binary = "";
	for (let i = 0; i < bytes.byteLength; i += 1) {
		binary += String.fromCharCode(bytes[i] ?? 0);
	}
	return btoa(binary);
}

function encodeUtf16Le(text: string): Uint8Array {
	const out = new Uint8Array(text.length * 2);
	for (let i = 0; i < text.length; i += 1) {
		const code = text.charCodeAt(i);
		out[i * 2] = code & 0xff;
		out[i * 2 + 1] = (code >>> 8) & 0xff;
	}
	return out;
}

function resizeBytes(src: Uint8Array, size: number, padByte: number): Uint8Array {
	const out = new Uint8Array(size);
	if (src.byteLength >= size) {
		out.set(src.subarray(0, size), 0);
	} else {
		out.set(src, 0);
		out.fill(padByte, src.byteLength);
	}
	return out;
}

async function buildAgileEncryptedDocxCfb(zipBytes: Uint8Array, password: string): Promise<Uint8Array> {
	const subtle = crypto.subtle ?? webcrypto.subtle;
	const spinCount = 200;
	const hashAlg = "SHA-256";
	const keyBytesLen = 32;
	const blockSize = 16;

	const aesCbcNoPad = async (rawKey: Uint8Array, iv: Uint8Array, plain: Uint8Array): Promise<Uint8Array> => {
		const rem = plain.byteLength % 16;
		const padded = rem === 0 ? plain : concatBytes(plain, new Uint8Array(16 - rem));
		const key = await subtle.importKey("raw", toArrayBuffer(rawKey), { name: "AES-CBC" }, false, ["encrypt"]);
		const encrypted = new Uint8Array(
			await subtle.encrypt({ name: "AES-CBC", iv: toArrayBuffer(iv) }, key, toArrayBuffer(padded))
		);
		return encrypted.subarray(0, padded.byteLength);
	};

	const pkgSalt = Uint8Array.from({ length: 16 }, (_, i) => i + 1);
	const keyEncSalt = Uint8Array.from({ length: 16 }, (_, i) => i + 21);
	const secretKey = Uint8Array.from({ length: keyBytesLen }, (_, i) => (i * 7 + 13) & 0xff);
	const verifierInput = Uint8Array.from({ length: 16 }, (_, i) => i + 41);
	const verifierHash = new Uint8Array(await subtle.digest(hashAlg, toArrayBuffer(verifierInput)));

	let pwHash = new Uint8Array(
		await subtle.digest(hashAlg, toArrayBuffer(concatBytes(keyEncSalt, encodeUtf16Le(password))))
	);
	const iterBuf = new Uint8Array(4 + pwHash.byteLength);
	const iterView = new DataView(iterBuf.buffer);
	for (let i = 0; i < spinCount; i += 1) {
		iterView.setUint32(0, i, true);
		iterBuf.set(pwHash, 4);
		pwHash = new Uint8Array(await subtle.digest(hashAlg, toArrayBuffer(iterBuf)));
	}

	const deriveBlockKey = async (blk: Uint8Array): Promise<Uint8Array> =>
		resizeBytes(new Uint8Array(await subtle.digest(hashAlg, toArrayBuffer(concatBytes(pwHash, blk)))), keyBytesLen, 0x36);

	const encVerifierInput = await aesCbcNoPad(
		await deriveBlockKey(new Uint8Array([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79])),
		keyEncSalt,
		verifierInput
	);
	const encVerifierValue = await aesCbcNoPad(
		await deriveBlockKey(new Uint8Array([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e])),
		keyEncSalt,
		verifierHash
	);
	const encKeyValue = await aesCbcNoPad(
		await deriveBlockKey(new Uint8Array([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6])),
		keyEncSalt,
		secretKey
	);

	const encryptedSegments: Uint8Array[] = [];
	const ivInput = new Uint8Array(pkgSalt.byteLength + 4);
	ivInput.set(pkgSalt, 0);
	const ivView = new DataView(ivInput.buffer);
	for (let offset = 0, segIndex = 0; offset < zipBytes.byteLength; offset += 4096, segIndex += 1) {
		const slice = zipBytes.subarray(offset, Math.min(offset + 4096, zipBytes.byteLength));
		ivView.setUint32(pkgSalt.byteLength, segIndex, true);
		const segIv = resizeBytes(new Uint8Array(await subtle.digest(hashAlg, toArrayBuffer(ivInput))), blockSize, 0x36);
		encryptedSegments.push(await aesCbcNoPad(secretKey, segIv, slice));
	}

	const sizeHeader = new Uint8Array(8);
	new DataView(sizeHeader.buffer).setUint32(0, zipBytes.byteLength >>> 0, true);
	const encryptedPackage = concatBytes(sizeHeader, ...encryptedSegments);

	const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password">
  <keyData saltSize="16" blockSize="16" keyBits="256" hashSize="32" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA256" saltValue="${bytesToBase64(pkgSalt)}"/>
  <keyEncryptors>
    <keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">
      <p:encryptedKey spinCount="${spinCount}" saltSize="16" blockSize="16" keyBits="256" hashSize="32" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA256" saltValue="${bytesToBase64(keyEncSalt)}" encryptedVerifierHashInput="${bytesToBase64(encVerifierInput)}" encryptedVerifierHashValue="${bytesToBase64(encVerifierValue)}" encryptedKeyValue="${bytesToBase64(encKeyValue)}"/>
    </keyEncryptor>
  </keyEncryptors>
</encryption>`;

	const encInfoHeader = new Uint8Array(8);
	const hdrView = new DataView(encInfoHeader.buffer);
	hdrView.setUint16(0, 4, true);
	hdrView.setUint16(2, 4, true);
	hdrView.setUint32(4, 0x40, true);
	const encryptionInfo = concatBytes(encInfoHeader, utf8Encoder.encode(xml));

	const container = CFB.utils.cfb_new();
	CFB.utils.cfb_add(container, "/EncryptionInfo", encryptionInfo);
	CFB.utils.cfb_add(container, "/EncryptedPackage", encryptedPackage);
	return Uint8Array.from(CFB.write(container, { type: "array" }) as number[]);
}

function makeWordContext(
	containerEl: HTMLElement,
	bytes: Uint8Array,
	overrides?: Partial<FormatRenderContext>
): FormatRenderContext {
	return {
		containerEl,
		filePath: "docs/report.docx",
		fileName: "report.docx",
		extension: "docx",
		data: toArrayBuffer(bytes),
		themeMode: "original",
		wordLayout: "page",
		enableMathClickCopy: true,
		...overrides,
	};
}

describe("Word Viewer Suite (.docx / .docm)", () => {
	let hostEl: HTMLElement;
	let clipboardWriteText: ReturnType<typeof vi.fn>;

	beforeEach(() => {
		hostEl = document.createElement("div");
		document.body.appendChild(hostEl);
		clipboardWriteText = vi.fn().mockResolvedValue(undefined);
		Object.defineProperty(navigator, "clipboard", {
			value: { writeText: clipboardWriteText },
			configurable: true,
		});
	});

	afterEach(() => {
		hostEl.remove();
		clearAllSharedDocumentCaches();
		vi.restoreAllMocks();
	});

	it("renders headings, outline TOC, clickable LaTeX math, sanitized SVG, TIFF->PNG, vector chart, layout/theme toggles, #Heading embed, and Markdown export", async () => {
		const docxBytes = buildRichWordPackage();

		// 1. Verify preprocessed package sanitizes SVG and transcodes TIFF -> PNG
		const prepared = await prepareDocxPackage(docxBytes, {
			extension: "docx",
			fileName: "report.docx",
		});
		expect(prepared.sanitizationReport.svgsSanitized).toBe(1);
		expect(prepared.sanitizationReport.externalTrackingBlocked).toBeGreaterThanOrEqual(1);
		expect(prepared.transcodedMedia).toEqual(
			expect.arrayContaining([
				expect.objectContaining({
					originalPath: "word/media/photo.tiff",
					sourceFormat: "tiff",
					targetFormat: "png",
				}),
			])
		);

		const outEntries = unzipSync(prepared.zipBytes);
		const sanitizedSvg = utf8Decoder.decode(outEntries["word/media/diagram.svg"]);
		expect(sanitizedSvg).not.toContain("<script");
		expect(sanitizedSvg).not.toContain("onload");
		expect(sanitizedSvg).not.toContain("onclick");
		expect(sanitizedSvg).not.toContain("tracker.example");
		expect(sanitizedSvg).toContain("<rect");

		const transcodedPngEntry = prepared.transcodedMedia.find((m) => m.sourceFormat === "tiff");
		expect(transcodedPngEntry).toBeDefined();
		const pngBytes = transcodedPngEntry ? outEntries[transcodedPngEntry.newPath] : undefined;
		expect(pngBytes).toBeDefined();
		// Verify PNG magic signature: 89 50 4E 47
		expect(Array.from(pngBytes?.subarray(0, 4) ?? [])).toEqual([0x89, 0x50, 0x4e, 0x47]);

		// 2. Render full document through WordFormatAdapter
		let reportedSanitization: SanitizationReport | undefined;
		const session = await wordFormatAdapter.render(
			makeWordContext(hostEl, docxBytes, {
				onSanitizationReport: (report) => {
					reportedSanitization = report;
				},
			})
		);
		expect(session).toBeInstanceOf(WordRenderSession);
		expect(reportedSanitization?.svgsSanitized).toBe(1);

		// Headings & outline TOC
		const outline = session.getOutline();
		expect(outline.map((o) => o.title)).toEqual(["Overview", "Methods", "Conclusion"]);
		expect(outline.map((o) => o.level)).toEqual([1, 2, 1]);

		const headingAnchors = hostEl.querySelectorAll<HTMLElement>("[data-heading-id]");
		expect(headingAnchors.length).toBe(3);

		const tocItems = hostEl.querySelectorAll<HTMLButtonElement>(".ne-word-toc-item");
		expect(tocItems.length).toBe(3);
		tocItems[1]?.click();
		expect((session as WordRenderSession).getActiveHeadingId()).toBe("methods");

		const paragraph = document.createElement("p");
		paragraph.append("First line", document.createElement("br"), "Second line");
		headingAnchors[1]?.after(paragraph);
		expect((session as WordRenderSession).getQuoteExcerpt()?.text).toMatch(/^First line Second line/);
		paragraph.remove();

		// Table rendered
		const renderedTable = hostEl.querySelector("table");
		expect(renderedTable).not.toBeNull();
		expect(renderedTable?.textContent).toContain("Accuracy");
		expect(renderedTable?.textContent).toContain("99.2%");

		// Clickable LaTeX math widget
		const mathWidget = hostEl.querySelector<HTMLElement>(".ne-math-widget");
		expect(mathWidget).not.toBeNull();
		const latex = mathWidget?.getAttribute("data-latex") ?? "";
		expect(latex).toContain("E=m");
		expect(latex).toContain("c^{2}");
		mathWidget?.click();
		await Promise.resolve();
		expect(clipboardWriteText).toHaveBeenCalledWith(`$${latex}$`);

		// Embedded images (sanitized SVG + decoded PNG from TIFF) marked preserve-color
		const imgs = Array.from(hostEl.querySelectorAll<HTMLImageElement>("img"));
		expect(imgs.length).toBeGreaterThanOrEqual(2);
		for (const img of imgs) {
			expect(img.classList.contains("ne-preserve-color")).toBe(true);
			expect(img.getAttribute("src")).toBeTruthy();
		}
		const imgSrcs = imgs.map((img) => img.getAttribute("src") ?? "");
		expect(imgSrcs.some((src) => src.startsWith("data:image/svg+xml;base64,"))).toBe(true);
		expect(imgSrcs.some((src) => src.startsWith("data:image/png;base64,"))).toBe(true);

		// Vector <svg class="ne-chart"> rendered from <c:chart>
		const chartSvg = hostEl.querySelector<SVGSVGElement>("svg.ne-chart");
		expect(chartSvg).not.toBeNull();
		expect(chartSvg?.textContent).toContain("Quarterly Revenue");
		expect(chartSvg?.querySelectorAll("rect").length).toBeGreaterThanOrEqual(3);

		// Page <-> Continuous layout toggle
		const rootEl = hostEl.querySelector<HTMLElement>(".ne-word-root");
		expect(rootEl?.classList.contains("ne-word-layout-page")).toBe(true);
		session.setLayoutMode?.("continuous");
		expect(rootEl?.classList.contains("ne-word-layout-continuous")).toBe(true);
		expect(rootEl?.classList.contains("ne-word-layout-page")).toBe(false);
		expect(rootEl?.getAttribute("data-word-layout")).toBe("continuous");
		session.setLayoutMode?.("page");
		expect(rootEl?.classList.contains("ne-word-layout-page")).toBe(true);

		// Smart Dark Mode toggle
		expect(rootEl?.classList.contains("ne-office-smart-dark")).toBe(false);
		session.setThemeMode?.("smart-dark");
		expect(rootEl?.classList.contains("ne-office-smart-dark")).toBe(true);
		expect(rootEl?.getAttribute("data-theme-mode")).toBe("smart-dark");
		session.setThemeMode?.("original");
		expect(rootEl?.classList.contains("ne-office-smart-dark")).toBe(false);

		// Markdown export
		const markdown = await session.toMarkdown();
		expect(markdown).toContain("# Overview");
		expect(markdown).toContain("## Methods");
		expect(markdown).toContain("| Metric | Value |");
		expect(markdown).toContain("| Accuracy | 99.2% |");
		expect(markdown).toContain("$E=mc^{2}$");
		expect(markdown).toContain("[Chart: Quarterly Revenue]");

		// Search & highlight
		const matches = session.search("protocol");
		expect(matches.length).toBe(1);
		session.highlightMatch(0);
		expect(hostEl.querySelector(".ne-word-search-hit.is-active")?.textContent).toBe("protocol");
		session.clearSearch();
		expect(hostEl.querySelectorAll(".ne-word-search-hit").length).toBe(0);

		// Destroy detaches DOM cleanly
		session.destroy();
		expect(hostEl.querySelector(".ne-word-root")).toBeNull();

		// 3. #Heading embed (renderEmbed)
		const embedHost = document.createElement("div");
		document.body.appendChild(embedHost);
		const embedTarget = parseEmbedSubpath("#Methods", "word");
		expect(embedTarget).toEqual({ kind: "heading", heading: "Methods", raw: "#Methods" });

		const embedSession = await wordFormatAdapter.renderEmbed({
			...makeWordContext(embedHost, docxBytes),
			target: embedTarget,
		});
		const embedRoot = embedHost.querySelector<HTMLElement>(".ne-word-root");
		expect(embedRoot?.classList.contains("ne-word-embed")).toBe(true);
		expect(embedHost.querySelector(".ne-word-inline-toc-bar")).toBeNull();

		const embedText = embedHost.textContent ?? "";
		expect(embedText).toContain("Methods");
		expect(embedText).toContain("Experimental benchmark protocol details.");
		expect(embedText).toContain("Methods continued on the next page.");
		expect(embedText).not.toContain("Conclusion");
		expect(embedText).not.toContain("Final summary paragraph for concluding remarks.");
		embedSession.destroy();
		embedHost.remove();
	});

	it("opens macro-enabled .docm cleanly read-only with macrosStripped: true", async () => {
		const docmBytes = buildRichWordPackage({ withMacros: true });

		const prepared = await prepareDocxPackage(docmBytes, {
			extension: "docm",
			fileName: "macro-report.docm",
		});
		expect(prepared.sanitizationReport.macrosStripped).toBe(true);
		const outEntries = unzipSync(prepared.zipBytes);
		expect(outEntries["word/vbaProject.bin"]).toBeUndefined();

		let reported: SanitizationReport | undefined;
		const session = await wordFormatAdapter.render(
			makeWordContext(hostEl, docmBytes, {
				filePath: "docs/macro-report.docm",
				fileName: "macro-report.docm",
				extension: "docm",
				onSanitizationReport: (r) => {
					reported = r;
				},
			})
		);

		expect(session.sanitizationReport?.macrosStripped).toBe(true);
		expect(reported?.macrosStripped).toBe(true);
		expect(hostEl.textContent).toContain("Overview");
		expect(hostEl.textContent).toContain("Experimental benchmark protocol details.");

		// Verify extractIndexData works on .docm as well
		const indexRecord = await wordFormatAdapter.extractIndexData(
			toArrayBuffer(docmBytes),
			"docs/macro-report.docm",
			"docm",
			1000,
			docmBytes.byteLength
		);
		expect(indexRecord).not.toBeNull();
		expect(indexRecord?.title).toBe("Overview");
		expect(indexRecord?.sections.length).toBeGreaterThanOrEqual(3);

		session.destroy();
	});

	it("revokes generated Blob URLs in destroy() when URL.createObjectURL is available", async () => {
		const origCreateDesc = Object.getOwnPropertyDescriptor(URL, "createObjectURL");
		const origRevokeDesc = Object.getOwnPropertyDescriptor(URL, "revokeObjectURL");
		let seq = 0;
		const createdUrls: string[] = [];
		const revokedUrls: string[] = [];

		Object.defineProperty(URL, "createObjectURL", {
			configurable: true,
			writable: true,
			value: vi.fn(() => {
				seq += 1;
				const url = `blob:ne-office-word-${seq}`;
				createdUrls.push(url);
				return url;
			}),
		});
		Object.defineProperty(URL, "revokeObjectURL", {
			configurable: true,
			writable: true,
			value: vi.fn((url: string) => {
				revokedUrls.push(url);
			}),
		});

		try {
			const docxBytes = buildRichWordPackage();
			const session = await wordFormatAdapter.render(makeWordContext(hostEl, docxBytes));
			expect(createdUrls.length).toBeGreaterThanOrEqual(2);
			session.destroy();
			for (const url of createdUrls) {
				expect(revokedUrls).toContain(url);
			}
		} finally {
			if (origCreateDesc) {
				Object.defineProperty(URL, "createObjectURL", origCreateDesc);
			} else {
				delete (URL as unknown as Record<string, unknown>)["createObjectURL"];
			}
			if (origRevokeDesc) {
				Object.defineProperty(URL, "revokeObjectURL", origRevokeDesc);
			} else {
				delete (URL as unknown as Record<string, unknown>)["revokeObjectURL"];
			}
		}
	});

	it("collects full #Heading embed content across a <w:br w:type=\"page\"/> page break until the next equal-or-higher heading", async () => {
		const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;
		const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;
		const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;
		const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:pPr><w:outlineLvl w:val="1"/></w:pPr>
  </w:style>
</w:styles>`;
		const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>Architecture</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>Page one architecture overview paragraph.</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:br w:type="page"/></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>Page two continuation after explicit page break.</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading2"/></w:pPr>
      <w:r><w:t>Storage Details</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>Subheading details on page two remain included.</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>Appendix</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>Appendix content must be excluded from Architecture embed.</w:t></w:r>
    </w:p>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
  </w:body>
</w:document>`;

		const multiPageDocx = zipSync(
			{
				"[Content_Types].xml": utf8Encoder.encode(contentTypesXml),
				"_rels/.rels": utf8Encoder.encode(rootRelsXml),
				"word/_rels/document.xml.rels": utf8Encoder.encode(docRelsXml),
				"word/styles.xml": utf8Encoder.encode(stylesXml),
				"word/document.xml": utf8Encoder.encode(documentXml),
			},
			{ level: 1 }
		);

		// Confirm full render actually creates multiple <section><article> pages.
		const fullSession = await wordFormatAdapter.render(makeWordContext(hostEl, multiPageDocx));
		expect(hostEl.querySelectorAll("section.ne-docx > article").length).toBeGreaterThanOrEqual(2);
		fullSession.destroy();

		// Confirm #Architecture embed traverses across the page break and stops at #Appendix.
		const embedHost = document.createElement("div");
		document.body.appendChild(embedHost);
		const embedSession = await wordFormatAdapter.renderEmbed({
			...makeWordContext(embedHost, multiPageDocx),
			target: parseEmbedSubpath("#Architecture", "word"),
		});
		const embedText = embedHost.textContent ?? "";
		expect(embedText).toContain("Architecture");
		expect(embedText).toContain("Page one architecture overview paragraph.");
		expect(embedText).toContain("Page two continuation after explicit page break.");
		expect(embedText).toContain("Storage Details");
		expect(embedText).toContain("Subheading details on page two remain included.");
		expect(embedText).not.toContain("Appendix");
		expect(embedText).not.toContain("Appendix content must be excluded");

		embedSession.destroy();
		embedHost.remove();
	});

	it("de-obfuscates Word .odttf/.ttf fonts, rejects corrupt payloads, and registers/cleans up FontFace entries", async () => {
		const makeSyntheticFont = (magic: readonly [number, number, number, number], size = 64): Uint8Array => {
			const buf = new Uint8Array(size);
			buf[0] = magic[0];
			buf[1] = magic[1];
			buf[2] = magic[2];
			buf[3] = magic[3];
			for (let i = 4; i < size; i += 1) buf[i] = (i * 17 + 3) & 0xff;
			return buf;
		};
		const obfuscateOdttf = (clear: Uint8Array, guidHex32: string, reversed = true): Uint8Array => {
			const key = new Uint8Array(16);
			for (let i = 0; i < 16; i += 1) key[i] = Number.parseInt(guidHex32.slice(i * 2, i * 2 + 2), 16);
			const out = clear.slice();
			for (let i = 0; i < 32; i += 1) {
				out[i] = (clear[i] ?? 0) ^ (key[reversed ? 15 - (i & 15) : (i & 15)] ?? 0);
			}
			return out;
		};

		// Direct unit checks for SFNT/WOFF magic and GUID XOR de-obfuscation
		const ttfClear = makeSyntheticFont([0x00, 0x01, 0x00, 0x00]);
		const otfClear = makeSyntheticFont([0x4f, 0x54, 0x54, 0x4f]); // OTTO
		const appleClear = makeSyntheticFont([0x74, 0x72, 0x75, 0x65]); // true
		const ttcClear = makeSyntheticFont([0x74, 0x74, 0x63, 0x66]); // ttcf
		const woffClear = makeSyntheticFont([0x77, 0x4f, 0x46, 0x46]); // wOFF
		const woff2Clear = makeSyntheticFont([0x77, 0x4f, 0x46, 0x32]); // wOF2
		for (const valid of [ttfClear, otfClear, appleClear, ttcClear, woffClear, woff2Clear]) {
			expect(hasValidSfntMagic(valid)).toBe(true);
		}
		expect(hasValidSfntMagic(utf8Encoder.encode("CORRUPT_FONT_DATA_1234"))).toBe(false);
		expect(hasValidSfntMagic(new Uint8Array([0x00, 0x01, 0x00, 0x00]))).toBe(false);

		const guid1Hex = "0123456789ABCDEF1032547698BADCFE";
		const guid1Braced = "{01234567-89AB-CDEF-1032-547698BADCFE}";
		const guid2Hex = "FEDCBA9876543210FEDCBA9876543210";
		const guid2Dashed = "FEDCBA98-7654-3210-FEDC-BA9876543210";

		const odttfReversed = obfuscateOdttf(ttfClear, guid1Hex, true);
		const odttfForward = obfuscateOdttf(otfClear, guid2Hex, false);
		expect(Array.from(deobfuscateOdttfFontBytes(odttfReversed, guid1Braced) ?? [])).toEqual(Array.from(ttfClear));
		expect(Array.from(deobfuscateOdttfFontBytes(odttfForward, `word/fonts/${guid2Hex}.odttf`) ?? [])).toEqual(Array.from(otfClear));
		expect(deobfuscateOdttfFontBytes(odttfReversed.subarray(0, 16), guid1Braced)).toBeNull();
		expect(deobfuscateOdttfFontBytes(odttfReversed, "word/fonts/no-guid-here.odttf")).toBeNull();
		expect(deobfuscateOdttfFontBytes(utf8Encoder.encode("0123456789abcdef0123456789abcdef0123456789"), guid1Braced)).toBeNull();

		const plainItalicTtf = makeSyntheticFont([0x00, 0x01, 0x00, 0x00], 48);
		const corruptBytes = utf8Encoder.encode("NOT_A_VALID_FONT_PAYLOAD_0123456789ABCDEF");

		const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="odttf" ContentType="application/vnd.openxmlformats-officedocument.obfuscatedFont"/>
  <Default Extension="ttf" ContentType="font/ttf"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>
</Types>`;
		const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;
		const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdFonts" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>
</Relationships>`;
		const fontTableXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:font w:name="Custom Sans">
    <w:embedRegular r:id="rIdReg" w:fontKey="${guid1Braced}"/>
    <w:embedBold r:id="rIdBold"/>
  </w:font>
  <w:font w:name="Plain Serif">
    <w:embedItalic r:id="rIdPlainItalic"/>
  </w:font>
  <w:font w:name="Broken Font">
    <w:embedRegular r:id="rIdCorruptOdttf" w:fontKey="{AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE}"/>
    <w:embedBold r:id="rIdCorruptTtf"/>
  </w:font>
</w:fonts>`;
		const fontTableRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdReg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/font1.odttf"/>
  <Relationship Id="rIdBold" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/%7B${guid2Dashed}%7D.odttf"/>
  <Relationship Id="rIdPlainItalic" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/plain-italic.ttf"/>
  <Relationship Id="rIdCorruptOdttf" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/corrupt.odttf"/>
  <Relationship Id="rIdCorruptTtf" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/corrupt.ttf"/>
</Relationships>`;
		const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>Embedded font rendering sample.</w:t></w:r></w:p>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
  </w:body>
</w:document>`;

		const fontDocx = zipSync(
			{
				"[Content_Types].xml": utf8Encoder.encode(contentTypesXml),
				"_rels/.rels": utf8Encoder.encode(rootRelsXml),
				"word/_rels/document.xml.rels": utf8Encoder.encode(docRelsXml),
				"word/fontTable.xml": utf8Encoder.encode(fontTableXml),
				"word/_rels/fontTable.xml.rels": utf8Encoder.encode(fontTableRelsXml),
				"word/document.xml": utf8Encoder.encode(documentXml),
				"word/fonts/font1.odttf": odttfReversed,
				[`word/fonts/{${guid2Dashed}}.odttf`]: odttfForward,
				"word/fonts/plain-italic.ttf": plainItalicTtf,
				"word/fonts/corrupt.odttf": corruptBytes,
				"word/fonts/corrupt.ttf": corruptBytes,
			},
			{ level: 1 }
		);

		const prepared = await prepareDocxPackage(fontDocx, { extension: "docx", fileName: "fonts.docx" });
		expect(prepared.embeddedFontFaces).toHaveLength(3);
		expect(prepared.embeddedFontFaces.map((f) => ({ family: f.family, weight: f.weight, style: f.style }))).toEqual([
			{ family: "Custom Sans", weight: "400", style: "normal" },
			{ family: "Custom Sans", weight: "700", style: "normal" },
			{ family: "Plain Serif", weight: "400", style: "italic" },
		]);
		expect(Array.from(prepared.embeddedFontFaces[0]?.data ?? [])).toEqual(Array.from(ttfClear));
		expect(Array.from(prepared.embeddedFontFaces[1]?.data ?? [])).toEqual(Array.from(otfClear));
		expect(Array.from(prepared.embeddedFontFaces[2]?.data ?? [])).toEqual(Array.from(plainItalicTtf));

		// Verify WordRenderSession registers FontFace instances in document.fonts and removes them on destroy()
		const origFontFaceDesc = Object.getOwnPropertyDescriptor(globalThis, "FontFace");
		const origDocumentFontsDesc = Object.getOwnPropertyDescriptor(document, "fonts");
		const createdFaces: Array<{
			family: string;
			source: unknown;
			descriptors?: FontFaceDescriptors;
			load: ReturnType<typeof vi.fn>;
		}> = [];
		const addedFonts = new Set<unknown>();
		const mockFontSet = {
			add: vi.fn((ff: unknown) => {
				addedFonts.add(ff);
				return mockFontSet;
			}),
			delete: vi.fn((ff: unknown) => addedFonts.delete(ff)),
		};

		class MockFontFace {
			readonly family: string;
			readonly source: unknown;
			readonly descriptors?: FontFaceDescriptors;
			readonly load: ReturnType<typeof vi.fn>;

			constructor(family: string, source: unknown, descriptors?: FontFaceDescriptors) {
				this.family = family;
				this.source = source;
				this.descriptors = descriptors;
				this.load = vi.fn().mockResolvedValue(this);
				createdFaces.push(this);
			}
		}

		Object.defineProperty(globalThis, "FontFace", {
			configurable: true,
			writable: true,
			value: MockFontFace,
		});
		Object.defineProperty(document, "fonts", {
			configurable: true,
			value: mockFontSet,
		});

		try {
			const session = await wordFormatAdapter.render(
				makeWordContext(hostEl, fontDocx, { filePath: "docs/fonts.docx", fileName: "fonts.docx" })
			);
			expect(createdFaces).toHaveLength(3);
			expect(mockFontSet.add).toHaveBeenCalledTimes(3);
			expect(addedFonts.size).toBe(3);
			expect(createdFaces.map((f) => ({ family: f.family, descriptors: f.descriptors }))).toEqual([
				{ family: "Custom Sans", descriptors: { weight: "400", style: "normal" } },
				{ family: "Custom Sans", descriptors: { weight: "700", style: "normal" } },
				{ family: "Plain Serif", descriptors: { weight: "400", style: "italic" } },
			]);
			for (const ff of createdFaces) {
				expect(ff.load).toHaveBeenCalledTimes(1);
			}

			session.destroy();
			expect(mockFontSet.delete).toHaveBeenCalledTimes(3);
			expect(addedFonts.size).toBe(0);
		} finally {
			if (origFontFaceDesc) Object.defineProperty(globalThis, "FontFace", origFontFaceDesc);
			else delete (globalThis as unknown as Record<string, unknown>)["FontFace"];
			if (origDocumentFontsDesc) Object.defineProperty(document, "fonts", origDocumentFontsDesc);
			else delete (document as unknown as Record<string, unknown>)["fonts"];
		}
	});

	it("excludes tracked-change deletions (<w:del>, <w:moveFrom>) from Markdown, headings, and search sections while preserving <w:ins>", async () => {
		const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;
		const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;
		const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;
		const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
  </w:style>
</w:styles>`;
		const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:del w:id="1" w:author="Reviewer"><w:r><w:delText>OBSOLETE HEADING </w:delText></w:r></w:del>
      <w:ins w:id="2" w:author="Reviewer"><w:r><w:t>Approved Heading</w:t></w:r></w:ins>
    </w:p>
    <w:p>
      <w:r><w:t xml:space="preserve">Status: </w:t></w:r>
      <w:del w:id="3" w:author="Reviewer"><w:r><w:delText>OLD DELETED</w:delText></w:r></w:del>
      <w:moveFrom w:id="4" w:author="Reviewer"><w:r><w:t>MOVED AWAY TEXT</w:t></w:r></w:moveFrom>
      <w:ins w:id="5" w:author="Reviewer"><w:r><w:t>ACTIVE INSERTED</w:t></w:r></w:ins>
      <w:moveTo w:id="6" w:author="Reviewer"><w:r><w:t xml:space="preserve"> RELOCATED HERE</w:t></w:r></w:moveTo>
    </w:p>
    <w:tbl>
      <w:tr>
        <w:tc>
          <w:p>
            <w:del w:id="7" w:author="Reviewer"><w:r><w:delText>DELETED CELL</w:delText></w:r></w:del>
            <w:ins w:id="8" w:author="Reviewer"><w:r><w:t>LIVE CELL</w:t></w:r></w:ins>
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
  </w:body>
</w:document>`;

		const trackedDocx = zipSync(
			{
				"[Content_Types].xml": utf8Encoder.encode(contentTypesXml),
				"_rels/.rels": utf8Encoder.encode(rootRelsXml),
				"word/_rels/document.xml.rels": utf8Encoder.encode(docRelsXml),
				"word/styles.xml": utf8Encoder.encode(stylesXml),
				"word/document.xml": utf8Encoder.encode(documentXml),
			},
			{ level: 1 }
		);

		const prepared = await prepareDocxPackage(trackedDocx, { extension: "docx", fileName: "tracked.docx" });
		expect(prepared.headings.map((h) => h.title)).toEqual(["Approved Heading"]);
		expect(prepared.outline.map((o) => o.title)).toEqual(["Approved Heading"]);

		expect(prepared.markdown).toContain("# Approved Heading");
		expect(prepared.markdown).toContain("ACTIVE INSERTED");
		expect(prepared.markdown).toContain("RELOCATED HERE");
		expect(prepared.markdown).toContain("LIVE CELL");
		expect(prepared.markdown).not.toContain("OBSOLETE HEADING");
		expect(prepared.markdown).not.toContain("OLD DELETED");
		expect(prepared.markdown).not.toContain("MOVED AWAY TEXT");
		expect(prepared.markdown).not.toContain("DELETED CELL");

		const allSectionText = prepared.sections.map((s) => `${s.locationLabel}\n${s.text}`).join("\n");
		expect(allSectionText).toContain("Approved Heading");
		expect(allSectionText).toContain("ACTIVE INSERTED");
		expect(allSectionText).toContain("RELOCATED HERE");
		expect(allSectionText).toContain("LIVE CELL");
		expect(allSectionText).not.toContain("OBSOLETE HEADING");
		expect(allSectionText).not.toContain("OLD DELETED");
		expect(allSectionText).not.toContain("MOVED AWAY TEXT");
		expect(allSectionText).not.toContain("DELETED CELL");

		const indexed = await wordFormatAdapter.extractIndexData(
			toArrayBuffer(trackedDocx),
			"docs/tracked.docx",
			"docx",
			2000,
			trackedDocx.byteLength
		);
		expect(indexed?.title).toBe("Approved Heading");
		const indexedText = (indexed?.sections ?? []).map((s) => s.text).join("\n");
		expect(indexedText).toContain("ACTIVE INSERTED");
		expect(indexedText).not.toContain("OLD DELETED");
		expect(indexedText).not.toContain("MOVED AWAY TEXT");
	});

	it("reuses cached PreparedDocxPackage across multiple embeds (#Intro and #Results) and releases leases on destroy()", async () => {
		const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;
		const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;
		const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;
		const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
  </w:style>
</w:styles>`;
		const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>Intro</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>Introductory overview section body.</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>Results</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>Measured benchmark results section body.</w:t></w:r>
    </w:p>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
  </w:body>
</w:document>`;

		const multiSectionDocx = zipSync(
			{
				"[Content_Types].xml": utf8Encoder.encode(contentTypesXml),
				"_rels/.rels": utf8Encoder.encode(rootRelsXml),
				"word/_rels/document.xml.rels": utf8Encoder.encode(docRelsXml),
				"word/styles.xml": utf8Encoder.encode(stylesXml),
				"word/document.xml": utf8Encoder.encode(documentXml),
			},
			{ level: 1 }
		);

		clearAllSharedDocumentCaches();
		let loaderRuns = 0;
		const observedLeases: Array<{
			value: unknown;
			cacheHit: boolean;
			releaseCalls: number;
		}> = [];

		type AcquireFn = (
			this: SharedDocumentCache<unknown>,
			key: string,
			filePath: string,
			loader: () => Promise<unknown>,
			cacheable?: boolean
		) => Promise<CachedDocumentLease<unknown>>;
		const origAcquire = Object.getOwnPropertyDescriptor(SharedDocumentCache.prototype, "acquire")?.value as AcquireFn;
		vi.spyOn(SharedDocumentCache.prototype, "acquire").mockImplementation(async function (
			this: SharedDocumentCache<unknown>,
			key: string,
			filePath: string,
			loader: () => Promise<unknown>,
			cacheable?: boolean
		): Promise<CachedDocumentLease<unknown>> {
			const lease = await origAcquire.call(
				this,
				key,
				filePath,
				() => {
					loaderRuns += 1;
					return loader();
				},
				cacheable
			);
			const rec = { value: lease.value, cacheHit: lease.cacheHit, releaseCalls: 0 };
			observedLeases.push(rec);
			const origRelease = lease.release;
			return {
				value: lease.value,
				cacheHit: lease.cacheHit,
				release: () => {
					rec.releaseCalls += 1;
					origRelease();
				},
			};
		});

		const introHost = document.createElement("div");
		const resultsHost = document.createElement("div");
		document.body.append(introHost, resultsHost);

		try {
			const [introSession, resultsSession] = await Promise.all([
				wordFormatAdapter.renderEmbed({
					...makeWordContext(introHost, multiSectionDocx, { filePath: "docs/cached.docx", fileName: "cached.docx" }),
					target: parseEmbedSubpath("#Intro", "word"),
				}),
				wordFormatAdapter.renderEmbed({
					...makeWordContext(resultsHost, multiSectionDocx, { filePath: "docs/cached.docx", fileName: "cached.docx" }),
					target: parseEmbedSubpath("#Results", "word"),
				}),
			]);

			expect(loaderRuns).toBe(1);
			expect(observedLeases).toHaveLength(2);
			expect(observedLeases[0]?.value).toBe(observedLeases[1]?.value);
			expect(observedLeases.some((l) => l.cacheHit)).toBe(true);

			expect(introHost.textContent).toContain("Introductory overview section body.");
			expect(introHost.textContent).not.toContain("Measured benchmark results section body.");
			expect(resultsHost.textContent).toContain("Measured benchmark results section body.");
			expect(resultsHost.textContent).not.toContain("Introductory overview section body.");

			expect(observedLeases[0]?.releaseCalls).toBe(0);
			expect(observedLeases[1]?.releaseCalls).toBe(0);

			introSession.destroy();
			introSession.destroy(); // idempotent second call
			expect(observedLeases[0]?.releaseCalls).toBe(1);
			expect(observedLeases[1]?.releaseCalls).toBe(0);

			resultsSession.destroy();
			expect(observedLeases[1]?.releaseCalls).toBe(1);

			// Invalidating the path after both leases are released forces a fresh load on next render
			invalidateSharedDocumentCachesByPath("docs/cached.docx");
			const reloadHost = document.createElement("div");
			document.body.appendChild(reloadHost);
			try {
				const reloadedSession = await wordFormatAdapter.renderEmbed({
					...makeWordContext(reloadHost, multiSectionDocx, { filePath: "docs/cached.docx", fileName: "cached.docx" }),
					target: parseEmbedSubpath("#Intro", "word"),
				});
				expect(loaderRuns).toBe(2);
				expect(observedLeases[2]?.cacheHit).toBe(false);
				reloadedSession.destroy();
				expect(observedLeases[2]?.releaseCalls).toBe(1);
			} finally {
				reloadHost.remove();
			}
		} finally {
			introHost.remove();
			resultsHost.remove();
		}
	});

	it("parses word/comments.xml excluding tracked deletions and renders collapsible Comments (2) panel in WordRenderSession", async () => {
		expect(extractDocxCommentsFromXml("")).toEqual([]);
		expect(extractDocxCommentsFromXml("<not-xml")).toEqual([]);

		const commentsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:comment w:id="0" w:author="Alice" w:date="2026-04-15T09:30:00Z">
    <w:p>
      <w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:annotationRef/></w:r>
      <w:r><w:t xml:space="preserve">Please verify </w:t></w:r>
      <w:del w:id="10" w:author="Alice"><w:r><w:delText>OBSOLETE METRIC </w:delText></w:r></w:del>
      <w:moveFrom w:id="11" w:author="Alice"><w:r><w:t>MOVED DRAFT </w:t></w:r></w:moveFrom>
      <w:ins w:id="12" w:author="Alice"><w:r><w:t>final benchmark numbers</w:t></w:r></w:ins>
      <w:r><w:t>.</w:t></w:r>
    </w:p>
  </w:comment>
  <w:comment w:id="1" w:author="Bob" w:date="2026-04-16T18:45:00+09:00">
    <w:p><w:r><w:t>Looks good overall.</w:t></w:r></w:p>
    <w:p><w:r><w:t>Add unit labels to table 1.</w:t></w:r></w:p>
  </w:comment>
  <w:comment w:id="2" w:author="Ghost" w:date="2026-04-17T00:00:00Z">
    <w:p>
      <w:del w:id="13" w:author="Ghost"><w:r><w:delText>ENTIRELY REMOVED COMMENT</w:delText></w:r></w:del>
    </w:p>
  </w:comment>
</w:comments>`;

		const parsedComments = extractDocxCommentsFromXml(commentsXml);
		expect(parsedComments).toEqual([
			{
				id: "0",
				author: "Alice",
				date: "2026-04-15T09:30:00Z",
				text: "Please verify final benchmark numbers.",
			},
			{
				id: "1",
				author: "Bob",
				date: "2026-04-16T18:45:00+09:00",
				text: "Looks good overall.\nAdd unit labels to table 1.",
			},
		]);

		const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>
</Types>`;
		const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;
		const docRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>
</Relationships>`;
		const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
  </w:style>
</w:styles>`;
		const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:t>Review Draft</w:t></w:r>
    </w:p>
    <w:p>
      <w:commentRangeStart w:id="0"/>
      <w:r><w:t>Benchmark results table ready for sign-off.</w:t></w:r>
      <w:commentRangeEnd w:id="0"/>
      <w:r><w:commentReference w:id="0"/></w:r>
    </w:p>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
  </w:body>
</w:document>`;

		const commentedDocx = zipSync(
			{
				"[Content_Types].xml": utf8Encoder.encode(contentTypesXml),
				"_rels/.rels": utf8Encoder.encode(rootRelsXml),
				"word/_rels/document.xml.rels": utf8Encoder.encode(docRelsXml),
				"word/styles.xml": utf8Encoder.encode(stylesXml),
				"word/comments.xml": utf8Encoder.encode(commentsXml),
				"word/document.xml": utf8Encoder.encode(documentXml),
			},
			{ level: 1 }
		);

		const prepared = await prepareDocxPackage(commentedDocx, { extension: "docx", fileName: "reviewed.docx" });
		expect(prepared.comments).toEqual([
			{
				...parsedComments[0],
				anchorText: "Benchmark results table ready for sign-off.",
			},
			parsedComments[1],
		]);

		const session = await wordFormatAdapter.render(
			makeWordContext(hostEl, commentedDocx, { filePath: "docs/reviewed.docx", fileName: "reviewed.docx" })
		);
		expect(session).toBeInstanceOf(WordRenderSession);

		const metaBar = hostEl.querySelector<HTMLElement>(".ne-word-meta-bar");
		expect(metaBar).not.toBeNull();
		expect(metaBar?.querySelector(".ne-word-inline-toc-bar")).not.toBeNull();

		const toggleBtn = metaBar?.querySelector<HTMLButtonElement>(".ne-word-comments-toggle");
		const panelEl = metaBar?.querySelector<HTMLElement>(".ne-word-comments-panel");
		expect(toggleBtn).not.toBeNull();
		expect(panelEl).not.toBeNull();
		expect(toggleBtn?.textContent).toBe("Comments (2)");
		expect(toggleBtn?.getAttribute("aria-expanded")).toBe("false");
		expect(panelEl?.classList.contains("ne-word-comments-collapsed")).toBe(true);

		toggleBtn?.click();
		expect(toggleBtn?.getAttribute("aria-expanded")).toBe("true");
		expect(panelEl?.classList.contains("ne-word-comments-collapsed")).toBe(false);

		const items = Array.from(panelEl?.querySelectorAll<HTMLElement>(".ne-word-comment-item") ?? []);
		expect(items).toHaveLength(2);
		expect(items[0]?.querySelector(".ne-word-comment-author")?.textContent).toBe("Alice");
		expect(items[0]?.querySelector(".ne-word-comment-date")?.textContent).toBe("2026-04-15");
		expect(items[0]?.querySelector(".ne-word-comment-text")?.textContent).toBe("Please verify final benchmark numbers.");
		expect(items[0]?.textContent).not.toContain("OBSOLETE METRIC");
		expect(items[0]?.textContent).not.toContain("MOVED DRAFT");
		const jumpBtn0 = items[0]?.querySelector<HTMLButtonElement>(".ne-word-comment-jump");
		expect(jumpBtn0).not.toBeNull();
		expect(jumpBtn0?.getAttribute("aria-label")).toBe("Jump to commented text");
		jumpBtn0?.click();
		const highlighted = hostEl.querySelector<HTMLElement>(".ne-word-comment-anchor-highlight");
		expect(highlighted).not.toBeNull();
		expect(highlighted?.textContent).toContain("Benchmark results table ready for sign-off.");

		expect(items[1]?.querySelector(".ne-word-comment-author")?.textContent).toBe("Bob");
		expect(items[1]?.querySelector(".ne-word-comment-date")?.textContent).toBe("2026-04-16");
		expect(items[1]?.querySelector(".ne-word-comment-text")?.textContent).toBe("Looks good overall.\nAdd unit labels to table 1.");
		expect(items[1]?.querySelector(".ne-word-comment-jump")).toBeNull();
		expect(panelEl?.textContent).not.toContain("ENTIRELY REMOVED COMMENT");

		toggleBtn?.click();
		expect(toggleBtn?.getAttribute("aria-expanded")).toBe("false");
		expect(panelEl?.classList.contains("ne-word-comments-collapsed")).toBe(true);

		session.destroy();
		expect(hostEl.querySelector(".ne-word-meta-bar")).toBeNull();
		expect(hostEl.querySelector(".ne-word-comments-panel")).toBeNull();

		// Embeds hide the meta bar (both TOC and comments)
		const embedHost = document.createElement("div");
		document.body.appendChild(embedHost);
		try {
			const embedSession = await wordFormatAdapter.renderEmbed({
				...makeWordContext(embedHost, commentedDocx, { filePath: "docs/reviewed.docx", fileName: "reviewed.docx" }),
				target: parseEmbedSubpath("#Review Draft", "word"),
			});
			expect(embedHost.querySelector(".ne-word-meta-bar")).toBeNull();
			expect(embedHost.querySelector(".ne-word-comments-toggle")).toBeNull();
			embedSession.destroy();
		} finally {
			embedHost.remove();
		}
	});

	it("persists word-prepared-v1 into persistentCache and accelerates cold renders after clearing in-memory caches", async () => {
		const docxBytes = buildRichWordPackage({ withComments: true });
		const cache = new NeOfficeCacheStore({ forceMemory: true });
		const getParsedSpy = vi.spyOn(cache, "getParsed");
		const setParsedSpy = vi.spyOn(cache, "setParsed");
		const filePath = "docs/persistent-report.docx";
		const fileMtime = 1_700_000_001;
		const fileSize = docxBytes.byteLength;

		// 1. First open populates persistentCache with word-prepared-v1
		const session1 = await wordFormatAdapter.render(
			makeWordContext(hostEl, docxBytes, {
				filePath,
				fileName: "persistent-report.docx",
				fileMtime,
				fileSize,
				persistentCache: cache,
			})
		);
		expect(getParsedSpy).toHaveBeenCalledTimes(1);
		expect(setParsedSpy).toHaveBeenCalledTimes(1);
		expect(setParsedSpy).toHaveBeenCalledWith(
			filePath,
			fileMtime,
			fileSize,
			expect.objectContaining({
				kind: "word-prepared-v1",
				version: 1,
			}),
			expect.any(Number)
		);
		session1.destroy();

		// 2. Simulate cold start by clearing all in-memory document caches
		clearAllSharedDocumentCaches();

		const coldHost = document.createElement("div");
		document.body.appendChild(coldHost);
		try {
			const session2 = await wordFormatAdapter.render(
				makeWordContext(coldHost, docxBytes, {
					filePath,
					fileName: "persistent-report.docx",
					fileMtime,
					fileSize,
					persistentCache: cache,
				})
			);
			expect(getParsedSpy).toHaveBeenCalledTimes(2);
			// Cache hit returns deserialized package without re-running prepareDocxPackage / setParsed
			expect(setParsedSpy).toHaveBeenCalledTimes(1);

			// Headings & outline rendered accurately
			expect(session2.getOutline().map((item) => item.title)).toEqual(["Overview", "Methods", "Conclusion"]);
			expect(coldHost.querySelectorAll("[data-heading-id]")).toHaveLength(3);

			// Math widget hydrated accurately
			const mathWidget = coldHost.querySelector<HTMLElement>(".ne-math-widget");
			expect(mathWidget).not.toBeNull();
			expect(mathWidget?.getAttribute("data-latex")).toContain("c^{2}");

			// Comments panel hydrated accurately
			const commentsToggle = coldHost.querySelector<HTMLButtonElement>(".ne-word-comments-toggle");
			expect(commentsToggle?.textContent).toBe("Comments (1)");
			expect(coldHost.querySelector(".ne-word-comment-author")?.textContent).toBe("Reviewer");
			expect(coldHost.querySelector(".ne-word-comment-text")?.textContent).toBe(
				"Verify relativistic equation notation."
			);

			session2.destroy();
		} finally {
			coldHost.remove();
		}
	});

	it("never persists password-protected/encrypted .docx packages to persistentCache", async () => {
		if (typeof crypto !== "undefined" && !crypto.subtle) {
			Object.defineProperty(crypto, "subtle", {
				value: webcrypto.subtle,
				configurable: true,
			});
		}
		const plainDocx = buildRichWordPackage({ withComments: true });
		const encryptedDocx = await buildAgileEncryptedDocxCfb(plainDocx, "docx-secret-42");
		const cache = new NeOfficeCacheStore({ forceMemory: true });
		const getParsedSpy = vi.spyOn(cache, "getParsed");
		const setParsedSpy = vi.spyOn(cache, "setParsed");

		// Case 1: direct password passed on context
		const session1 = await wordFormatAdapter.render(
			makeWordContext(hostEl, encryptedDocx, {
				filePath: "docs/secret.docx",
				fileName: "secret.docx",
				fileMtime: 1_700_000_002,
				fileSize: encryptedDocx.byteLength,
				password: "docx-secret-42",
				persistentCache: cache,
			})
		);
		expect(hostEl.textContent).toContain("Overview");
		expect(getParsedSpy).not.toHaveBeenCalled();
		expect(setParsedSpy).not.toHaveBeenCalled();
		expect((await cache.getParsedStats()).count).toBe(0);
		session1.destroy();

		// Case 2: password provided interactively via requestPassword callback (context.password undefined)
		const promptHost = document.createElement("div");
		document.body.appendChild(promptHost);
		try {
			const session2 = await wordFormatAdapter.render(
				makeWordContext(promptHost, encryptedDocx, {
					filePath: "docs/secret.docx",
					fileName: "secret.docx",
					fileMtime: 1_700_000_002,
					fileSize: encryptedDocx.byteLength,
					requestPassword: () => Promise.resolve("docx-secret-42"),
					persistentCache: cache,
				})
			);
			expect(promptHost.textContent).toContain("Overview");
			expect(getParsedSpy).not.toHaveBeenCalled();
			expect(setParsedSpy).not.toHaveBeenCalled();
			expect((await cache.getParsedStats()).count).toBe(0);
			session2.destroy();
		} finally {
			promptHost.remove();
		}
	});

	it("extracts comment anchors from word/document.xml for range starts and point references while skipping deleted text", () => {
		expect(extractDocxCommentAnchorsFromXml("").size).toBe(0);
		expect(extractDocxCommentAnchorsFromXml("<not-xml").size).toBe(0);

		const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:commentRangeStart w:id="0"/>
      <w:r><w:t xml:space="preserve">Quarterly revenue </w:t></w:r>
      <w:del w:id="10" w:author="Editor"><w:r><w:delText>OLD DRAFT </w:delText></w:r></w:del>
      <w:moveFrom w:id="11" w:author="Editor"><w:r><w:t>MOVED AWAY </w:t></w:r></w:moveFrom>
      <w:ins w:id="12" w:author="Editor"><w:r><w:t>exceeded forecast</w:t></w:r></w:ins>
      <w:commentRangeEnd w:id="0"/>
      <w:r><w:commentReference w:id="0"/></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>Point comment paragraph without range tags.</w:t></w:r>
      <w:r><w:commentReference w:id="1"/></w:r>
    </w:p>
    <w:p>
      <w:commentRangeStart w:id="2"/>
      <w:del w:id="13" w:author="Editor"><w:r><w:delText>DELETED FIRST PARAGRAPH</w:delText></w:r></w:del>
    </w:p>
    <w:p>
      <w:r><w:t>First non-empty paragraph in multi-paragraph range.</w:t></w:r>
      <w:commentRangeEnd w:id="2"/>
    </w:p>
    <w:tbl>
      <w:tr>
        <w:tc>
          <w:p>
            <w:commentRangeStart w:id="3"/>
            <w:r><w:t>Table cell anchored note.</w:t></w:r>
            <w:commentRangeEnd w:id="3"/>
          </w:p>
        </w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>`;

		const anchors = extractDocxCommentAnchorsFromXml(documentXml);
		expect(anchors.get("0")).toBe("Quarterly revenue exceeded forecast");
		expect(anchors.get("1")).toBe("Point comment paragraph without range tags.");
		expect(anchors.get("2")).toBe("First non-empty paragraph in multi-paragraph range.");
		expect(anchors.get("3")).toBe("Table cell anchored note.");
		expect(anchors.size).toBe(4);
	});

	it("scrolls to and highlights anchored paragraphs when clicking comment jump buttons in WordRenderSession", () => {
		const rootEl = document.createElement("div");
		rootEl.className = "ne-word-root";
		const stageEl = document.createElement("div");
		stageEl.className = "ne-word-stage";
		const contentEl = document.createElement("div");
		contentEl.className = "ne-word-content";

		const p1 = document.createElement("p");
		p1.append("Quarterly revenue ");
		const delEl = document.createElement("del");
		delEl.append("OLD DRAFT ");
		const insEl = document.createElement("ins");
		insEl.append("exceeded forecast");
		p1.append(delEl, insEl);

		const p2 = document.createElement("p");
		p2.textContent = "Point comment paragraph without range tags.";

		const scrollSpy1 = vi.fn();
		const scrollSpy2 = vi.fn();
		p1.scrollIntoView = scrollSpy1;
		p2.scrollIntoView = scrollSpy2;

		contentEl.append(p1, p2);
		stageEl.appendChild(contentEl);
		rootEl.appendChild(stageEl);
		hostEl.appendChild(rootEl);

		const session = new WordRenderSession({
			rootEl,
			stageEl,
			contentEl,
			fileName: "anchors.docx",
			outline: [],
			comments: [
				{
					id: "0",
					author: "Alice",
					date: "2026-05-01T10:00:00Z",
					text: "Confirm final number.",
					anchorText: "Quarterly revenue exceeded forecast",
				},
				{
					id: "1",
					author: "Bob",
					date: "2026-05-02T10:00:00Z",
					text: "Clarify wording.",
					anchorText: "Point comment paragraph without range tags.",
				},
				{
					id: "2",
					author: "Carol",
					date: "2026-05-03T10:00:00Z",
					text: "General note without anchor.",
				},
			],
			markdown: "",
			sanitizationReport: createEmptySanitizationReport(),
			layoutMode: "page",
			themeMode: "original",
			blobUrls: [],
		});

		const jumpButtons = Array.from(rootEl.querySelectorAll<HTMLButtonElement>(".ne-word-comment-jump"));
		expect(jumpButtons).toHaveLength(2);
		expect(jumpButtons[0]?.getAttribute("aria-label")).toBe("Jump to commented text");
		expect(jumpButtons[1]?.getAttribute("aria-label")).toBe("Jump to commented text");

		// Clicking first comment jump button scrolls & highlights p1 (skipping <del> text when matching)
		jumpButtons[0]?.click();
		expect(scrollSpy1).toHaveBeenCalledTimes(1);
		expect(p1.classList.contains("ne-word-comment-anchor-highlight")).toBe(true);
		expect(p2.classList.contains("ne-word-comment-anchor-highlight")).toBe(false);

		// Clicking second comment jump button moves highlight cleanly from p1 to p2
		jumpButtons[1]?.click();
		expect(scrollSpy2).toHaveBeenCalledTimes(1);
		expect(p1.classList.contains("ne-word-comment-anchor-highlight")).toBe(false);
		expect(p2.classList.contains("ne-word-comment-anchor-highlight")).toBe(true);
		expect(contentEl.querySelectorAll(".ne-word-comment-anchor-highlight")).toHaveLength(1);

		// Unknown or unanchored comment IDs return false cleanly
		expect(session.jumpToComment("2")).toBe(false);
		expect(session.jumpToComment("missing")).toBe(false);

		session.destroy();
		expect(p2.classList.contains("ne-word-comment-anchor-highlight")).toBe(false);
	});

	it("shows tracked changes toggle only when <ins>/<del> exist and toggles .ne-word-final-view and aria-pressed", () => {
		const createSessionWithMarkup = (withTrackedChanges: boolean) => {
			const rootEl = document.createElement("div");
			rootEl.className = "ne-word-root";
			const stageEl = document.createElement("div");
			stageEl.className = "ne-word-stage";
			const contentEl = document.createElement("div");
			contentEl.className = "ne-word-content";

			const p = document.createElement("p");
			p.textContent = "Status: ";
			if (withTrackedChanges) {
				const delEl = document.createElement("del");
				delEl.textContent = "Draft";
				const insEl = document.createElement("ins");
				insEl.textContent = "Approved";
				p.append(delEl, insEl);
			} else {
				p.append("Approved");
			}
			contentEl.appendChild(p);
			stageEl.appendChild(contentEl);
			rootEl.appendChild(stageEl);
			hostEl.appendChild(rootEl);

			const session = new WordRenderSession({
				rootEl,
				stageEl,
				contentEl,
				fileName: "changes.docx",
				outline: [],
				comments: [],
				markdown: "",
				sanitizationReport: createEmptySanitizationReport(),
				layoutMode: "page",
				themeMode: "original",
				blobUrls: [],
			});
			return { rootEl, session };
		};

		// 1. With tracked changes (even with empty outline & comments), meta bar and toggle button appear
		const withChanges = createSessionWithMarkup(true);
		const metaBar = withChanges.rootEl.querySelector(".ne-word-meta-bar");
		expect(metaBar).not.toBeNull();
		const toggleBtn = withChanges.rootEl.querySelector<HTMLButtonElement>(".ne-word-changes-toggle");
		expect(toggleBtn).not.toBeNull();
		expect(toggleBtn?.textContent).toBe("Tracked changes");
		expect(toggleBtn?.getAttribute("aria-label")).toBe("Toggle tracked changes markup");
		expect(toggleBtn?.getAttribute("aria-pressed")).toBe("true");
		expect(withChanges.session.isShowingTrackedChanges()).toBe(true);
		expect(withChanges.rootEl.classList.contains("ne-word-final-view")).toBe(false);

		// Clicking toggles to Final View (hides markup via .ne-word-final-view)
		toggleBtn?.click();
		expect(withChanges.session.isShowingTrackedChanges()).toBe(false);
		expect(withChanges.rootEl.classList.contains("ne-word-final-view")).toBe(true);
		expect(toggleBtn?.getAttribute("aria-pressed")).toBe("false");

		// Clicking again restores tracked changes markup
		toggleBtn?.click();
		expect(withChanges.session.isShowingTrackedChanges()).toBe(true);
		expect(withChanges.rootEl.classList.contains("ne-word-final-view")).toBe(false);
		expect(toggleBtn?.getAttribute("aria-pressed")).toBe("true");

		// Programmatic API updates state and button attribute
		withChanges.session.setShowTrackedChanges(false);
		expect(withChanges.session.isShowingTrackedChanges()).toBe(false);
		expect(withChanges.rootEl.classList.contains("ne-word-final-view")).toBe(true);
		expect(toggleBtn?.getAttribute("aria-pressed")).toBe("false");
		withChanges.session.destroy();

		// 2. Without tracked changes (and empty outline/comments), button and meta bar stay hidden
		const withoutChanges = createSessionWithMarkup(false);
		expect(withoutChanges.rootEl.querySelector(".ne-word-changes-toggle")).toBeNull();
		expect(withoutChanges.rootEl.querySelector(".ne-word-meta-bar")).toBeNull();
		withoutChanges.session.destroy();
	});
});

const VALID_1X1_PNG_BASE64 =
	"iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

function decodeBase64Bytes(base64: string): Uint8Array {
	const binary = atob(base64);
	const out = new Uint8Array(binary.length);
	for (let i = 0; i < binary.length; i += 1) {
		out[i] = binary.charCodeAt(i);
	}
	return out;
}

function buildSyntheticRtf(options?: { withBomAndWhitespace?: boolean }): Uint8Array {
	const rtfBody = [
		"{\\rtf1\\ansi\\ansicpg949\\deff0",
		"{\\fonttbl{\\f0 Malgun Gothic;}}",
		"\\pard\\s1\\fs36\\b Quarterly Summary\\par",
		"\\pard\\plain Normal \\b bold phrase\\b0  and \\i italic phrase\\i0  with Korean \\u54620?\\u44544? token.\\par",
		"\\pard\\s2\\fs28\\b Action Items\\par",
		"\\pard\\plain \\u8226? First bullet token item\\par",
		"\\pard\\plain \\u8226? Second bullet item\\par",
		"\\trowd\\intbl Metric\\cell Score\\cell\\row",
		"\\trowd\\intbl Recall\\cell 98.4%\\cell\\row",
		"\\pard\\plain Final note with token.\\par",
		"}",
	].join("\r\n");
	const bodyBytes = utf8Encoder.encode(rtfBody);
	if (options?.withBomAndWhitespace === false) {
		return bodyBytes;
	}
	const preamble = new Uint8Array([0xef, 0xbb, 0xbf, 0x20, 0x09, 0x0d, 0x0a]);
	return concatBytes(preamble, bodyBytes);
}

function buildSyntheticOdt(options?: {
	withMacros?: "python" | "basic";
	encrypted?: boolean;
	omitContentXml?: boolean;
	invalidBody?: boolean;
}): Uint8Array {
	const encryptionXml = options?.encrypted
		? `
    <manifest:encryption-data manifest:checksum-type="SHA1/1K" manifest:checksum="abc=">
      <manifest:algorithm manifest:algorithm-name="http://www.w3.org/2001/04/xmlenc#aes256-cbc" manifest:initialisation-vector="def="/>
    </manifest:encryption-data>`
		: "";

	const manifestXml = `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0">
  <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/>
  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml">${encryptionXml}
  </manifest:file-entry>
  <manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>
  <manifest:file-entry manifest:full-path="Pictures/diagram.png" manifest:media-type="image/png"/>
</manifest:manifest>`;

	const stylesXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-styles
  xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
  xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
  xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">
  <office:font-face-decls>
    <style:font-face style:name="BodySerif" svg:font-family="'Liberation Serif'"/>
    <style:font-face style:name="AccentSans" svg:font-family="'Noto Sans KR'"/>
  </office:font-face-decls>
  <office:styles>
    <style:style style:name="BaseBody" style:family="paragraph">
      <style:paragraph-properties fo:text-align="justify" fo:margin-left="0.5in" fo:margin-top="6pt" fo:margin-bottom="8pt"/>
      <style:text-properties style:font-name="BodySerif" fo:font-size="11pt" fo:color="#1a2b3c" fo:font-weight="bold"/>
    </style:style>
    <style:style style:name="LeadParagraph" style:family="paragraph" style:parent-style-name="BaseBody">
      <style:paragraph-properties fo:text-align="center"/>
      <style:text-properties fo:font-weight="normal" fo:font-style="italic"/>
    </style:style>
    <style:style style:name="PlainBody" style:family="paragraph">
      <style:paragraph-properties fo:text-align="justify"/>
      <style:text-properties style:font-name="BodySerif" fo:font-size="11pt" fo:color="#1a2b3c"/>
    </style:style>
    <style:style style:name="BaseHighlight" style:family="text">
      <style:text-properties fo:font-weight="bold" fo:color="#cc2244" style:font-name="AccentSans"/>
    </style:style>
    <style:style style:name="ChildHighlight" style:family="text" style:parent-style-name="BaseHighlight">
      <style:text-properties fo:font-style="italic" style:text-underline-style="solid" style:text-line-through-style="solid"/>
    </style:style>
    <style:style style:name="SuperText" style:family="text">
      <style:text-properties style:text-position="super 58%"/>
    </style:style>
    <style:style style:name="SubText" style:family="text">
      <style:text-properties style:text-position="sub 58%"/>
    </style:style>
    <style:style style:name="LinkStyle" style:family="text">
      <style:text-properties style:text-underline-style="solid" fo:color="#0055cc"/>
    </style:style>
    <text:list-style style:name="NumberedList">
      <text:list-level-style-number text:level="1" style:num-format="1"/>
      <text:list-level-style-bullet text:level="2" text:bullet-char="•"/>
    </text:list-style>
    <text:list-style style:name="BulletList">
      <text:list-level-style-bullet text:level="1" text:bullet-char="◦"/>
    </text:list-style>
  </office:styles>
</office:document-styles>`;

	const contentBodyXml = options?.invalidBody
		? `<office:spreadsheet/>`
		: `<office:text>
      <text:h text:outline-level="1">Architecture Overview</text:h>
      <text:p text:style-name="LeadParagraph">Centered inherited lead paragraph with keyword alpha.</text:p>
      <text:p text:style-name="PlainBody">Rich inline: <text:span text:style-name="ChildHighlight">styled combo</text:span>, E=mc<text:span text:style-name="SuperText">2</text:span> and H<text:span text:style-name="SubText">2</text:span>O.<text:s text:c="3"/>Spaced<text:tab/>Tabbed<text:line-break/>Next line with <text:a xlink:type="simple" xlink:href="https://docs.example.org/spec" text:style-name="LinkStyle">spec link</text:a>.</text:p>
      <text:h text:outline-level="2">Implementation Details</text:h>
      <text:list text:style-name="NumberedList">
        <text:list-item>
          <text:p>First ordered step with keyword alpha</text:p>
          <text:list>
            <text:list-item><text:p>Nested bullet one</text:p></text:list-item>
            <text:list-item><text:p>Nested bullet two</text:p></text:list-item>
          </text:list>
        </text:list-item>
        <text:list-item>
          <text:p>Second ordered step</text:p>
          <text:list text:style-name="BulletList">
            <text:list-item><text:p>Custom bullet child</text:p></text:list-item>
          </text:list>
        </text:list-item>
      </text:list>
      <table:table table:name="MetricsTable">
        <table:table-header-rows>
          <table:table-row>
            <table:table-cell><text:p>Component</text:p></table:table-cell>
            <table:table-cell table:number-columns-repeated="2"><text:p>Score</text:p></table:table-cell>
            <table:table-cell table:number-columns-repeated="32"/>
          </table:table-row>
        </table:table-header-rows>
        <table:table-row>
          <table:table-cell><text:p>Parser</text:p></table:table-cell>
          <table:table-cell><text:p>99%</text:p></table:table-cell>
          <table:table-cell><text:p>Pass</text:p></table:table-cell>
        </table:table-row>
        <table:table-row>
          <table:table-cell><text:p>Sparse</text:p></table:table-cell>
          <table:table-cell table:number-columns-repeated="2"/>
          <table:table-cell><text:p>Tail</text:p></table:table-cell>
        </table:table-row>
      </table:table>
      <text:p>
        <draw:frame draw:name="DiagramFrame" svg:width="3in" svg:height="1.5in">
          <draw:image xlink:href="Pictures/diagram.png" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>
          <svg:title>System Diagram</svg:title>
        </draw:frame>
      </text:p>
      <text:p>
        <draw:frame draw:name="TrackerFrame" svg:width="1pt" svg:height="1pt">
          <draw:image xlink:href="https://evil.example/tracker.png" xlink:type="simple"/>
        </draw:frame>
      </text:p>
      <text:h text:outline-level="1">Conclusion</text:h>
      <text:p>Final concluding paragraph excluded from earlier heading embeds.</text:p>
    </office:text>`;

	const contentXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content
  xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
  xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
  xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
  xmlns:xlink="http://www.w3.org/1999/xlink"
  xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0">
  <office:body>
    ${contentBodyXml}
  </office:body>
</office:document-content>`;

	const entries: Record<string, Uint8Array> = {
		mimetype: utf8Encoder.encode("application/vnd.oasis.opendocument.text"),
		"META-INF/manifest.xml": utf8Encoder.encode(manifestXml),
		"styles.xml": utf8Encoder.encode(stylesXml),
		"Pictures/diagram.png": decodeBase64Bytes(VALID_1X1_PNG_BASE64),
	};
	if (!options?.omitContentXml) {
		entries["content.xml"] = utf8Encoder.encode(contentXml);
	}
	if (options?.withMacros === "python") {
		entries["Scripts/python/evil.py"] = utf8Encoder.encode("print('macro')\n");
	} else if (options?.withMacros === "basic") {
		entries["Basic/Standard/Module1.xba"] = utf8Encoder.encode("<script:module/>");
	}
	return zipSync(entries, { level: 6 });
}

describe("Word Viewer Suite (.rtf)", () => {
	let hostEl: HTMLElement;

	beforeEach(() => {
		hostEl = document.createElement("div");
		document.body.appendChild(hostEl);
	});

	afterEach(() => {
		hostEl.remove();
		clearAllSharedDocumentCaches();
		vi.restoreAllMocks();
	});

	it("renders RTF with UTF-8 BOM, leading whitespace, title styling, bold/italic, Korean Unicode escapes, bullets, table, search, Markdown, and index data", async () => {
		expect(wordFormatAdapter.extensions).toContain("rtf");
		const rtfBytes = buildSyntheticRtf({ withBomAndWhitespace: true });

		const session = await wordFormatAdapter.render(
			makeWordContext(hostEl, rtfBytes, {
				filePath: "notes/summary.rtf",
				fileName: "summary.rtf",
				extension: "rtf",
			})
		);
		expect(session).toBeInstanceOf(WordRenderSession);

		const article = hostEl.querySelector<HTMLElement>("article.ne-legacy-doc");
		expect(article).not.toBeNull();
		expect(article?.getAttribute("data-source-kind")).toBe("rtf");

		// No stray BOM mojibake rendered into DOM
		const renderedText = article?.textContent ?? "";
		expect(renderedText).not.toContain("ï»¿");
		expect(renderedText).toContain("Quarterly Summary");
		expect(renderedText).toContain("한글");
		expect(renderedText).not.toContain("한?글?");

		// Heading/title styling (\s1\fs36\b -> h1 with 18pt sized strong run)
		const h1 = hostEl.querySelector<HTMLElement>("h1[data-heading-id='quarterly-summary']");
		expect(h1).not.toBeNull();
		expect(h1?.querySelector("strong")?.textContent).toBe("Quarterly Summary");
		const sizedHeadingRun = h1?.querySelector<HTMLElement>(".ne-legacy-run--sized");
		expect(sizedHeadingRun?.style.getPropertyValue("--ne-run-size")).toBe("18pt");

		// Bold and italic runs rendered cleanly
		const strongTexts = Array.from(hostEl.querySelectorAll("strong")).map((el) => el.textContent);
		const emTexts = Array.from(hostEl.querySelectorAll("em")).map((el) => el.textContent);
		expect(strongTexts).toContain("bold phrase");
		expect(emTexts).toContain("italic phrase");

		// Bullet items and table rendered
		expect(renderedText).toContain("• First bullet token item");
		expect(renderedText).toContain("• Second bullet item");
		const table = hostEl.querySelector("table.ne-legacy-table");
		expect(table).not.toBeNull();
		expect(Array.from(table?.querySelectorAll("th") ?? []).map((el) => el.textContent)).toEqual([
			"Metric",
			"Score",
		]);
		expect(Array.from(table?.querySelectorAll("td") ?? []).map((el) => el.textContent)).toEqual([
			"Recall",
			"98.4%",
		]);

		// Outline & TOC navigation
		const outline = session.getOutline();
		expect(outline.map((o) => ({ title: o.title, level: o.level }))).toEqual([
			{ title: "Quarterly Summary", level: 1 },
			{ title: "Action Items", level: 2 },
		]);
		expect(session.navigateTo({ kind: "heading", heading: "action-items" })).toBe(true);
		expect((session as WordRenderSession).getActiveHeadingId()).toBe("action-items");

		// Search hit highlighting and match navigation
		const matches = session.search("token");
		expect(matches).toHaveLength(3);
		session.highlightMatch(0);
		let hits = Array.from(hostEl.querySelectorAll<HTMLElement>(".ne-word-search-hit"));
		expect(hits).toHaveLength(3);
		expect(hits[0]?.classList.contains("is-active")).toBe(true);
		expect(hits[1]?.classList.contains("is-active")).toBe(false);

		session.highlightMatch(2);
		hits = Array.from(hostEl.querySelectorAll<HTMLElement>(".ne-word-search-hit"));
		expect(hits[0]?.classList.contains("is-active")).toBe(false);
		expect(hits[2]?.classList.contains("is-active")).toBe(true);

		session.clearSearch();
		expect(hostEl.querySelectorAll(".ne-word-search-hit")).toHaveLength(0);

		// Markdown export
		const markdown = await session.toMarkdown();
		expect(markdown).toContain("# Quarterly Summary");
		expect(markdown).toContain("**bold phrase**");
		expect(markdown).toContain("*italic phrase*");
		expect(markdown).toContain("한글");
		expect(markdown).toContain("## Action Items");
		expect(markdown).toContain("• First bullet token item");
		expect(markdown).toContain("| Metric | Score |");
		expect(markdown).toContain("| Recall | 98.4% |");

		// Index data extraction
		const indexed = await wordFormatAdapter.extractIndexData(
			toArrayBuffer(rtfBytes),
			"notes/summary.rtf",
			"rtf",
			5000,
			rtfBytes.byteLength
		);
		expect(indexed).not.toBeNull();
		expect(indexed?.family).toBe("word");
		expect(indexed?.title).toBe("Quarterly Summary");
		expect(indexed?.sections).toHaveLength(2);
		expect(indexed?.sections[0]?.locationLabel).toBe("Quarterly Summary");
		expect(indexed?.sections[0]?.subpath).toBe("#quarterly-summary");
		expect(indexed?.sections[0]?.text).toContain("한글");
		expect(indexed?.sections[1]?.locationLabel).toBe("Action Items");
		expect(indexed?.sections[1]?.subpath).toBe("#action-items");
		expect(indexed?.sections[1]?.text).toContain("Recall\t98.4%");

		session.destroy();
		expect(hostEl.querySelector(".ne-word-root")).toBeNull();
	});

	it("throws CorruptedDocumentError for empty or non-RTF inputs when extension is 'rtf'", async () => {
		const invalidSamples: Uint8Array[] = [
			new Uint8Array(0),
			new Uint8Array([0xef, 0xbb, 0xbf, 0x20, 0x0d, 0x0a]),
			utf8Encoder.encode("Plain text that is definitely not an RTF file."),
			new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0x00, 0x01, 0x02, 0x03]),
		];

		for (const sample of invalidSamples) {
			let caught: unknown;
			try {
				await wordFormatAdapter.render(
					makeWordContext(hostEl, sample, {
						filePath: "notes/broken.rtf",
						fileName: "broken.rtf",
						extension: "rtf",
					})
				);
			} catch (err) {
				caught = err;
			}
			expect(caught).toBeInstanceOf(CorruptedDocumentError);
			expect((caught as CorruptedDocumentError).format).toBe("rtf");

			const indexed = await wordFormatAdapter.extractIndexData(
				toArrayBuffer(sample),
				"notes/broken.rtf",
				"rtf",
				1000,
				sample.byteLength
			);
			expect(indexed).toBeNull();
		}
	});
});

describe("Word Viewer Suite (.odt)", () => {
	let hostEl: HTMLElement;

	beforeEach(() => {
		hostEl = document.createElement("div");
		document.body.appendChild(hostEl);
	});

	afterEach(() => {
		hostEl.remove();
		clearAllSharedDocumentCaches();
		vi.restoreAllMocks();
	});

	it("parses ODT style inheritance, inline controls, nested lists, repeated table columns, embedded PNG, external tracker blocking, and macro flagging", () => {
		expect(wordFormatAdapter.extensions).toContain("odt");

		const cleanOdt = buildSyntheticOdt();
		const parsed = parseOdtDocument(cleanOdt);
		expect(parsed.document.sourceKind).toBe("odt");
		expect(parsed.sanitizationReport.macrosStripped).toBe(false);
		expect(parsed.sanitizationReport.externalTrackingBlocked).toBeGreaterThanOrEqual(1);

		// Outline extracted from <text:h text:outline-level="...">
		expect(parsed.document.outline.map((o) => ({ title: o.title, level: o.level, id: o.id }))).toEqual([
			{ title: "Architecture Overview", level: 1, id: "architecture-overview" },
			{ title: "Implementation Details", level: 2, id: "implementation-details" },
			{ title: "Conclusion", level: 1, id: "conclusion" },
		]);

		// Font declarations resolved and collected
		expect(parsed.document.fonts).toContain("Liberation Serif");
		expect(parsed.document.fonts).toContain("Noto Sans KR");

		// Parent/child paragraph style inheritance: LeadParagraph overrides alignment & bold, inherits font/color/size/indent
		const leadPara = parsed.document.blocks.find(
			(b) => b.kind === "paragraph" && b.runs.some((r) => r.text.includes("Centered inherited lead"))
		);
		expect(leadPara?.kind).toBe("paragraph");
		if (leadPara?.kind === "paragraph") {
			expect(leadPara.alignment).toBe("center");
			expect(leadPara.indentLeftPt).toBe(36);
			expect(leadPara.spaceBeforePt).toBe(6);
			expect(leadPara.spaceAfterPt).toBe(8);
			expect(leadPara.runs[0]?.style).toMatchObject({
				italic: true,
				color: "#1A2B3C",
				fontSizePt: 11,
				fontName: "Liberation Serif",
			});
			expect(leadPara.runs[0]?.style.bold).toBeUndefined();
		}

		// Inline spans (bold+italic+underline+strike+color+font, sup, sub), <text:s text:c="3"/>, <text:tab/>, <text:line-break/>, <text:a>
		const richPara = parsed.document.blocks.find(
			(b) => b.kind === "paragraph" && b.runs.some((r) => r.text.includes("styled combo"))
		);
		expect(richPara?.kind).toBe("paragraph");
		if (richPara?.kind === "paragraph") {
			expect(richPara.alignment).toBe("justify");
			const prefixRun = richPara.runs.find((r) => r.text.includes("Rich inline:"));
			expect(prefixRun?.style.bold).toBeUndefined();
			const comboRun = richPara.runs.find((r) => r.text === "styled combo");
			expect(comboRun?.style).toMatchObject({
				bold: true,
				italic: true,
				underline: true,
				strike: true,
				color: "#CC2244",
				fontName: "Noto Sans KR",
				fontSizePt: 11,
			});
			const supRun = richPara.runs.find((r) => r.style.script === "sup");
			const subRun = richPara.runs.find((r) => r.style.script === "sub");
			expect(supRun?.text).toBe("2");
			expect(subRun?.text).toBe("2");

			const linkRun = richPara.runs.find((r) => r.text === "spec link");
			expect(linkRun?.style).toMatchObject({
				underline: true,
				color: "#0055CC",
			});

			const fullText = richPara.runs.map((r) => r.text).join("");
			expect(fullText).toContain("O.   Spaced\tTabbed\nNext line with spec link.");
		}

		// Nested ordered + unordered lists
		const listBlock = parsed.document.blocks.find((b) => b.kind === "list");
		expect(listBlock?.kind).toBe("list");
		if (listBlock?.kind === "list") {
			expect(listBlock.ordered).toBe(true);
			expect(
				listBlock.items.map((item) => ({
					level: item.level,
					ordered: item.ordered,
					marker: item.marker,
					text: item.runs.map((r) => r.text).join(""),
				}))
			).toEqual([
				{ level: 0, ordered: true, marker: undefined, text: "First ordered step with keyword alpha" },
				{ level: 1, ordered: false, marker: "•", text: "Nested bullet one" },
				{ level: 1, ordered: false, marker: "•", text: "Nested bullet two" },
				{ level: 0, ordered: true, marker: undefined, text: "Second ordered step" },
				{ level: 1, ordered: false, marker: "◦", text: "Custom bullet child" },
			]);
		}

		// Table header rows and table:number-columns-repeated expansion + trailing empty trim
		const tableBlock = parsed.document.blocks.find((b) => b.kind === "table");
		expect(tableBlock?.kind).toBe("table");
		if (tableBlock?.kind === "table") {
			expect(tableBlock.rows).toHaveLength(3);
			expect(tableBlock.rows[0]?.isHeader).toBe(true);
			expect(
				tableBlock.rows[0]?.cells.map((c) => c.paragraphs.map((p) => p.runs.map((r) => r.text).join("")).join(" "))
			).toEqual(["Component", "Score", "Score"]);
			expect(tableBlock.rows[1]?.isHeader).toBeUndefined();
			expect(
				tableBlock.rows[1]?.cells.map((c) => c.paragraphs.map((p) => p.runs.map((r) => r.text).join("")).join(" "))
			).toEqual(["Parser", "99%", "Pass"]);
			expect(
				tableBlock.rows[2]?.cells.map((c) => c.paragraphs.map((p) => p.runs.map((r) => r.text).join("")).join(" "))
			).toEqual(["Sparse", "", "", "Tail"]);
		}

		// Embedded 1x1 PNG extracted; external tracker blocked (not added to images)
		expect(parsed.document.images).toHaveLength(1);
		expect(parsed.document.images[0]?.mimeType).toBe("image/png");
		expect(parsed.document.images[0]?.ext).toBe("png");
		expect(Array.from(parsed.document.images[0]?.data.subarray(0, 4) ?? [])).toEqual([0x89, 0x50, 0x4e, 0x47]);

		// Macro entries flag macrosStripped === true
		const pythonMacroOdt = buildSyntheticOdt({ withMacros: "python" });
		expect(parseOdtDocument(pythonMacroOdt).sanitizationReport.macrosStripped).toBe(true);
		const basicMacroOdt = buildSyntheticOdt({ withMacros: "basic" });
		expect(parseOdtDocument(basicMacroOdt).sanitizationReport.macrosStripped).toBe(true);
	});

	it("renders ODT with outline, layout toggle, search, Markdown, blob URL lifecycle, #Heading embed, sanitization, and index data", async () => {
		const origCreateDesc = Object.getOwnPropertyDescriptor(URL, "createObjectURL");
		const origRevokeDesc = Object.getOwnPropertyDescriptor(URL, "revokeObjectURL");
		let seq = 0;
		const createdUrls: string[] = [];
		const revokedUrls: string[] = [];

		Object.defineProperty(URL, "createObjectURL", {
			configurable: true,
			writable: true,
			value: vi.fn(() => {
				seq += 1;
				const url = `blob:ne-office-odt-${seq}`;
				createdUrls.push(url);
				return url;
			}),
		});
		Object.defineProperty(URL, "revokeObjectURL", {
			configurable: true,
			writable: true,
			value: vi.fn((url: string) => {
				revokedUrls.push(url);
			}),
		});

		try {
			const odtBytes = buildSyntheticOdt({ withMacros: "python" });
			let reportedSanitization: SanitizationReport | undefined;

			const session = await wordFormatAdapter.render(
				makeWordContext(hostEl, odtBytes, {
					filePath: "docs/architecture.odt",
					fileName: "architecture.odt",
					extension: "odt",
					onSanitizationReport: (report) => {
						reportedSanitization = report;
					},
				})
			);
			expect(session).toBeInstanceOf(WordRenderSession);
			expect(reportedSanitization?.externalTrackingBlocked).toBeGreaterThanOrEqual(1);
			expect(reportedSanitization?.macrosStripped).toBe(true);
			expect(session.sanitizationReport?.externalTrackingBlocked).toBeGreaterThanOrEqual(1);
			expect(session.sanitizationReport?.macrosStripped).toBe(true);

			// DOM structure & inline styles
			const article = hostEl.querySelector<HTMLElement>("article.ne-legacy-doc");
			expect(article?.getAttribute("data-source-kind")).toBe("odt");
			expect(hostEl.querySelector("p.ne-legacy-align-center")).not.toBeNull();
			expect(hostEl.querySelector("strong em u s")?.textContent).toBe("styled combo");
			expect(hostEl.querySelector("sup")?.textContent).toBe("2");
			expect(hostEl.querySelector("sub")?.textContent).toBe("2");
			expect(hostEl.querySelector("br")).not.toBeNull();

			// Nested list rendered with data-list-level
			expect(hostEl.querySelector("ol.ne-legacy-list")).not.toBeNull();
			expect(hostEl.querySelectorAll("li.ne-legacy-list-item[data-list-level='1']")).toHaveLength(3);

			// Table rendered with header cells and expanded columns
			const headerCells = Array.from(hostEl.querySelectorAll("table.ne-legacy-table th")).map((el) => el.textContent);
			expect(headerCells).toEqual(["Component", "Score", "Score"]);

			// Embedded PNG uses blob URL and zero external https:// images exist in DOM
			const imgs = Array.from(hostEl.querySelectorAll<HTMLImageElement>("img"));
			expect(imgs).toHaveLength(1);
			expect(imgs[0]?.getAttribute("src")).toBe("blob:ne-office-odt-1");
			expect(imgs[0]?.getAttribute("alt")).toBe("System Diagram");
			expect(imgs[0]?.classList.contains("ne-preserve-color")).toBe(true);
			expect(hostEl.querySelectorAll("img[src^='https://'], img[src^='http://']")).toHaveLength(0);
			expect(createdUrls).toEqual(["blob:ne-office-odt-1"]);

			// Outline & TOC interaction
			const outline = session.getOutline();
			expect(outline.map((o) => o.title)).toEqual([
				"Architecture Overview",
				"Implementation Details",
				"Conclusion",
			]);
			const tocButtons = hostEl.querySelectorAll<HTMLButtonElement>(".ne-word-toc-item");
			expect(tocButtons).toHaveLength(3);
			tocButtons[1]?.click();
			expect((session as WordRenderSession).getActiveHeadingId()).toBe("implementation-details");

			// Layout toggle (page <-> continuous)
			const rootEl = hostEl.querySelector<HTMLElement>(".ne-word-root");
			expect(rootEl?.classList.contains("ne-word-layout-page")).toBe(true);
			session.setLayoutMode?.("continuous");
			expect(rootEl?.classList.contains("ne-word-layout-continuous")).toBe(true);
			expect(rootEl?.classList.contains("ne-word-layout-page")).toBe(false);
			expect(rootEl?.getAttribute("data-word-layout")).toBe("continuous");
			session.setLayoutMode?.("page");
			expect(rootEl?.classList.contains("ne-word-layout-page")).toBe(true);

			// Search highlighting & match navigation
			const matches = session.search("keyword alpha");
			expect(matches).toHaveLength(2);
			session.highlightMatch(0);
			let hits = Array.from(hostEl.querySelectorAll<HTMLElement>(".ne-word-search-hit"));
			expect(hits[0]?.classList.contains("is-active")).toBe(true);
			expect(hits[1]?.classList.contains("is-active")).toBe(false);
			session.highlightMatch(1);
			hits = Array.from(hostEl.querySelectorAll<HTMLElement>(".ne-word-search-hit"));
			expect(hits[0]?.classList.contains("is-active")).toBe(false);
			expect(hits[1]?.classList.contains("is-active")).toBe(true);
			session.clearSearch();
			expect(hostEl.querySelectorAll(".ne-word-search-hit")).toHaveLength(0);

			// Markdown export
			const markdown = await session.toMarkdown();
			expect(markdown).toContain("# Architecture Overview");
			expect(markdown).toContain("## Implementation Details");
			expect(markdown).toContain("***styled combo***");
			expect(markdown).toContain("<sup>2</sup>");
			expect(markdown).toContain("<sub>2</sub>");
			expect(markdown).toContain("1. First ordered step with keyword alpha");
			expect(markdown).toContain("  - Nested bullet one");
			expect(markdown).toContain("| Component | Score | Score |");
			expect(markdown).toContain("![System Diagram](odt-img-1.png)");
			expect(markdown).not.toContain("evil.example");

			// Destroy revokes all created Blob URLs and detaches DOM
			session.destroy();
			expect(revokedUrls).toEqual(["blob:ne-office-odt-1"]);
			expect(hostEl.querySelector(".ne-word-root")).toBeNull();

			// Heading embed slices requested heading section and excludes later peer headings
			const embedHost = document.createElement("div");
			document.body.appendChild(embedHost);
			try {
				const embedSession = await wordFormatAdapter.renderEmbed({
					...makeWordContext(embedHost, odtBytes, {
						filePath: "docs/architecture.odt",
						fileName: "architecture.odt",
						extension: "odt",
					}),
					target: { kind: "heading", heading: "Implementation Details" },
				});
				expect(embedHost.querySelector(".ne-word-root")?.classList.contains("ne-word-embed")).toBe(true);
				expect(embedHost.querySelector(".ne-word-meta-bar")).toBeNull();
				const embedText = embedHost.textContent ?? "";
				expect(embedText).toContain("Implementation Details");
				expect(embedText).toContain("First ordered step with keyword alpha");
				expect(embedText).toContain("Parser");
				expect(embedText).not.toContain("Architecture Overview");
				expect(embedText).not.toContain("Conclusion");
				expect(embedText).not.toContain("Final concluding paragraph");
				expect(embedHost.querySelectorAll("img[src^='https://']")).toHaveLength(0);
				embedSession.destroy();
				expect(revokedUrls).toContain("blob:ne-office-odt-2");

				// Top-level heading embed includes nested H2 subsections and stops at the next H1
				const topEmbedSession = await wordFormatAdapter.renderEmbed({
					...makeWordContext(embedHost, odtBytes, {
						filePath: "docs/architecture.odt",
						fileName: "architecture.odt",
						extension: "odt",
					}),
					target: { kind: "heading", heading: "Architecture Overview" },
				});
				const topEmbedText = embedHost.textContent ?? "";
				expect(topEmbedText).toContain("Architecture Overview");
				expect(topEmbedText).toContain("Implementation Details");
				expect(topEmbedText).not.toContain("Conclusion");
				topEmbedSession.destroy();
				expect(revokedUrls).toContain("blob:ne-office-odt-3");
			} finally {
				embedHost.remove();
			}

			// Index data extraction
			const indexed = await wordFormatAdapter.extractIndexData(
				toArrayBuffer(odtBytes),
				"docs/architecture.odt",
				"odt",
				9000,
				odtBytes.byteLength
			);
			expect(indexed).not.toBeNull();
			expect(indexed?.family).toBe("word");
			expect(indexed?.title).toBe("Architecture Overview");
			expect(indexed?.sections).toHaveLength(3);
			expect(indexed?.sections[0]?.locationLabel).toBe("Architecture Overview");
			expect(indexed?.sections[0]?.subpath).toBe("#architecture-overview");
			expect(indexed?.sections[0]?.text).toContain("styled combo");
			expect(indexed?.sections[1]?.locationLabel).toBe("Implementation Details");
			expect(indexed?.sections[1]?.subpath).toBe("#implementation-details");
			expect(indexed?.sections[1]?.text).toContain("Nested bullet one");
			expect(indexed?.sections[1]?.text).toContain("Parser\t99%\tPass");
			expect(indexed?.sections[2]?.locationLabel).toBe("Conclusion");
			expect(indexed?.sections[2]?.subpath).toBe("#conclusion");
		} finally {
			if (origCreateDesc) {
				Object.defineProperty(URL, "createObjectURL", origCreateDesc);
			} else {
				delete (URL as unknown as Record<string, unknown>)["createObjectURL"];
			}
			if (origRevokeDesc) {
				Object.defineProperty(URL, "revokeObjectURL", origRevokeDesc);
			} else {
				delete (URL as unknown as Record<string, unknown>)["revokeObjectURL"];
			}
		}
	});

	it("throws PasswordRequiredError for encrypted .odt packages", async () => {
		const encryptedOdt = buildSyntheticOdt({ encrypted: true });

		let parseErr: unknown;
		try {
			parseOdtDocument(encryptedOdt);
		} catch (err) {
			parseErr = err;
		}
		expect(parseErr).toBeInstanceOf(PasswordRequiredError);
		expect((parseErr as PasswordRequiredError).format).toBe("odt");
		expect((parseErr as PasswordRequiredError).reason).toBe("unsupported-encryption");

		await expect(
			wordFormatAdapter.render(
				makeWordContext(hostEl, encryptedOdt, {
					filePath: "docs/locked.odt",
					fileName: "locked.odt",
					extension: "odt",
				})
			)
		).rejects.toThrow(PasswordRequiredError);

		const indexed = await wordFormatAdapter.extractIndexData(
			toArrayBuffer(encryptedOdt),
			"docs/locked.odt",
			"odt",
			1000,
			encryptedOdt.byteLength
		);
		expect(indexed).toBeNull();
	});

	it("throws CorruptedDocumentError for non-ZIP bytes, ZIP missing content.xml, or missing office:text", async () => {
		const corruptedCases: Uint8Array[] = [
			utf8Encoder.encode("Not a ZIP archive at all"),
			new Uint8Array(0),
			buildSyntheticOdt({ omitContentXml: true }),
			buildSyntheticOdt({ invalidBody: true }),
		];

		for (const sample of corruptedCases) {
			let parseErr: unknown;
			try {
				parseOdtDocument(sample);
			} catch (err) {
				parseErr = err;
			}
			expect(parseErr).toBeInstanceOf(CorruptedDocumentError);
			expect((parseErr as CorruptedDocumentError).format).toBe("odt");

			await expect(
				wordFormatAdapter.render(
					makeWordContext(hostEl, sample, {
						filePath: "docs/corrupt.odt",
						fileName: "corrupt.odt",
						extension: "odt",
					})
				)
			).rejects.toThrow(CorruptedDocumentError);

			const indexed = await wordFormatAdapter.extractIndexData(
				toArrayBuffer(sample),
				"docs/corrupt.odt",
				"odt",
				1000,
				sample.byteLength
			);
			expect(indexed).toBeNull();
		}
	});

	it("decodes URI-escaped internal ODF image hrefs, tolerates malformed escapes, and blocks encoded external/traversal hrefs", () => {
		const buildOdtFromBody = (
			bodyXml: string,
			extraEntries: Record<string, Uint8Array> = {}
		): Uint8Array => {
			const contentXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content
  xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
  xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
  xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
  xmlns:xlink="http://www.w3.org/1999/xlink"
  xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0">
  <office:body>
    <office:text>
      ${bodyXml}
    </office:text>
  </office:body>
</office:document-content>`;
			return zipSync(
				{
					mimetype: utf8Encoder.encode("application/vnd.oasis.opendocument.text"),
					"content.xml": utf8Encoder.encode(contentXml),
					...extraEntries,
				},
				{ level: 6 }
			);
		};

		const pngBytes = decodeBase64Bytes(VALID_1X1_PNG_BASE64);
		const escapedOdt = buildOdtFromBody(
			`<text:p>
        <draw:frame draw:name="ChartImage" svg:width="2in" svg:height="1in">
          <draw:image xlink:href="Pictures/my%20chart%20%281%29.png" xlink:type="simple"/>
          <svg:title>Escaped Chart</svg:title>
        </draw:frame>
      </text:p>
      <text:p>
        <draw:frame draw:name="BadEscape" svg:width="1in" svg:height="1in">
          <draw:image xlink:href="Pictures/broken%ZZ.png" xlink:type="simple"/>
        </draw:frame>
      </text:p>
      <text:p>
        <draw:frame draw:name="EncodedExternal" svg:width="1in" svg:height="1in">
          <draw:image xlink:href="http%3A%2F%2Fevil.example%2Ftracker.png" xlink:type="simple"/>
        </draw:frame>
      </text:p>
      <text:p>
        <draw:frame draw:name="Traversal" svg:width="1in" svg:height="1in">
          <draw:image xlink:href="../outside.png" xlink:type="simple"/>
        </draw:frame>
      </text:p>`,
			{
				"Pictures/my chart (1).png": pngBytes,
				"outside.png": pngBytes,
			}
		);

		const parsed = parseOdtDocument(escapedOdt);
		expect(parsed.document.images).toHaveLength(1);
		expect(parsed.document.images[0]?.mimeType).toBe("image/png");
		expect(parsed.sanitizationReport.externalTrackingBlocked).toBeGreaterThanOrEqual(1);

		parsed.document.renderToDom(hostEl);
		const imgs = hostEl.querySelectorAll<HTMLImageElement>("img");
		expect(imgs).toHaveLength(1);
		expect(imgs[0]?.getAttribute("alt")).toBe("Escaped Chart");
		expect(imgs[0]?.getAttribute("src")).toMatch(/^data:image\/png;base64,/);

		// Also verify relative ./ + query/fragment stripping and literal %20 ZIP entry fallback
		const fallbackOdt = buildOdtFromBody(
			`<text:p>
        <draw:frame draw:name="DotSlash">
          <draw:image xlink:href="./Pictures/my%20chart%20%281%29.png?v=2#frag"/>
        </draw:frame>
      </text:p>
      <text:p>
        <draw:frame draw:name="LiteralPercent">
          <draw:image xlink:href="Pictures/literal%20entry.png"/>
        </draw:frame>
      </text:p>`,
			{
				"Pictures/my chart (1).png": pngBytes,
				"Pictures/literal%20entry.png": pngBytes,
			}
		);
		const fallbackParsed = parseOdtDocument(fallbackOdt);
		expect(fallbackParsed.document.images).toHaveLength(2);
	});

	it("preserves merged-cell colSpan and rowSpan in ODT tables across DOM and Markdown rendering", () => {
		const contentXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content
  xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
  xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0">
  <office:body>
    <office:text>
      <table:table table:name="MergedTable">
        <table:table-header-rows>
          <table:table-row>
            <table:table-cell><text:p>Col A</text:p></table:table-cell>
            <table:table-cell><text:p>Col B</text:p></table:table-cell>
            <table:table-cell><text:p>Col C</text:p></table:table-cell>
          </table:table-row>
        </table:table-header-rows>
        <table:table-row>
          <table:table-cell table:number-columns-spanned="2"><text:p>Merged AB</text:p></table:table-cell>
          <table:covered-table-cell/>
          <table:table-cell><text:p>Val C</text:p></table:table-cell>
        </table:table-row>
        <table:table-row>
          <table:table-cell table:number-rows-spanned="2"><text:p>Tall A</text:p></table:table-cell>
          <table:table-cell><text:p>B3</text:p></table:table-cell>
          <table:table-cell><text:p>C3</text:p></table:table-cell>
        </table:table-row>
        <table:table-row>
          <table:covered-table-cell/>
          <table:table-cell><text:p>B4</text:p></table:table-cell>
          <table:table-cell><text:p>C4</text:p></table:table-cell>
        </table:table-row>
      </table:table>
      <table:table table:name="FullyCoveredRowTable">
        <table:table-row>
          <table:table-cell table:number-rows-spanned="2"><text:p>Span L</text:p></table:table-cell>
          <table:table-cell table:number-rows-spanned="2"><text:p>Span R</text:p></table:table-cell>
        </table:table-row>
        <table:table-row>
          <table:covered-table-cell table:number-columns-repeated="2"/>
        </table:table-row>
        <table:table-row>
          <table:table-cell><text:p>After L</text:p></table:table-cell>
          <table:table-cell><text:p>After R</text:p></table:table-cell>
        </table:table-row>
      </table:table>
    </office:text>
  </office:body>
</office:document-content>`;

		const odtBytes = zipSync(
			{
				mimetype: utf8Encoder.encode("application/vnd.oasis.opendocument.text"),
				"content.xml": utf8Encoder.encode(contentXml),
			},
			{ level: 6 }
		);

		const parsed = parseOdtDocument(odtBytes);
		parsed.document.renderToDom(hostEl);

		const tables = hostEl.querySelectorAll<HTMLTableElement>("table.ne-legacy-table");
		expect(tables).toHaveLength(2);

		const rows = Array.from(tables[0]?.querySelectorAll("tr") ?? []);
		expect(rows).toHaveLength(4);

		// Header row: Col A | Col B | Col C
		const headerCells = Array.from(rows[0]?.querySelectorAll("th") ?? []);
		expect(headerCells.map((el) => el.textContent)).toEqual(["Col A", "Col B", "Col C"]);

		// Row 2: Merged AB (colSpan=2) | Val C
		const row2Cells = Array.from(rows[1]?.querySelectorAll("td") ?? []);
		expect(row2Cells).toHaveLength(2);
		expect(row2Cells[0]?.textContent).toBe("Merged AB");
		expect(row2Cells[0]?.colSpan).toBe(2);
		expect(row2Cells[1]?.textContent).toBe("Val C");
		expect(row2Cells[1]?.colSpan).toBe(1);

		// Row 3: Tall A (rowSpan=2) | B3 | C3
		const row3Cells = Array.from(rows[2]?.querySelectorAll("td") ?? []);
		expect(row3Cells).toHaveLength(3);
		expect(row3Cells[0]?.textContent).toBe("Tall A");
		expect(row3Cells[0]?.rowSpan).toBe(2);
		expect(row3Cells[1]?.textContent).toBe("B3");
		expect(row3Cells[2]?.textContent).toBe("C3");

		// Row 4: B4 | C4 (under Col B & Col C, skipping covered Col A)
		const row4Cells = Array.from(rows[3]?.querySelectorAll("td") ?? []);
		expect(row4Cells).toHaveLength(2);
		expect(row4Cells.map((el) => el.textContent)).toEqual(["B4", "C4"]);

		// Markdown preserves exact column alignment for colSpan and rowSpan
		const markdown = parsed.document.toMarkdown();
		expect(markdown).toContain(
			[
				"| Col A | Col B | Col C |",
				"| --- | --- | --- |",
				"| Merged AB |  | Val C |",
				"| Tall A | B3 | C3 |",
				"|  | B4 | C4 |",
			].join("\n")
		);

		// Plain text also keeps column alignment
		const plainText = parsed.document.toPlainText();
		expect(plainText).toContain("Merged AB\t\tVal C");
		expect(plainText).toContain("\tB4\tC4");

		// Second table preserves an empty <tr> for the all-covered row so rowSpan=2 doesn't shift Row 3
		const coveredRows = Array.from(tables[1]?.querySelectorAll("tr") ?? []);
		expect(coveredRows).toHaveLength(3);
		expect(coveredRows[1]?.querySelectorAll("td, th")).toHaveLength(0);
		expect(Array.from(coveredRows[2]?.querySelectorAll("td") ?? []).map((el) => el.textContent)).toEqual([
			"After L",
			"After R",
		]);
		expect(markdown).toContain(
			[
				"| Span L | Span R |",
				"| --- | --- |",
				"|  |  |",
				"| After L | After R |",
			].join("\n")
		);
	});
});
