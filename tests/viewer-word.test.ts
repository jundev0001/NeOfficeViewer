import { unzipSync, zipSync } from "fflate";
import UTIF from "utif2";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
	parseEmbedSubpath,
	type FormatRenderContext,
	type SanitizationReport,
} from "../src/contracts/types";
import {
	prepareDocxPackage,
	wordFormatAdapter,
	WordRenderSession,
} from "../src/formats/word";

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

function buildRichWordPackage(options?: { withMacros?: boolean }): Uint8Array {
	const withMacros = Boolean(options?.withMacros);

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

	return zipSync(entries, { level: 6 });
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
});
