import * as pptxLoader from "../src/formats/ppt/pptx-loader";
import {
	deobfuscateOdttfFont,
	loadPptxDeck,
	PPTX_EMBEDDED_FONT_LIMITS,
	type LoadedPptDeck,
} from "../src/formats/ppt/pptx-loader";
import { unzipSync, zipSync } from "fflate";
import UTIF from "utif2";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
	CorruptedDocumentError,
	parseEmbedSubpath,
	PasswordRequiredError,
	type FormatRenderContext,
	type SanitizationReport,
} from "../src/contracts/types";
import {
	loadOdpDeck,
	patchUnsupportedPptxMathInSlideXml,
	pptFormatAdapter,
	PptRenderSession,
} from "../src/formats/ppt";
import { buildSlideForeignObjectSvg, buildSlidePngSvg, classifyPptTouchSwipe } from "../src/formats/ppt/ppt-session";
import { createSafeMediaUrl, revokeBlobUrls } from "../src/utils/dom";
import { clearAllSharedDocumentCaches } from "../src/utils/document-cache";

const utf8Encoder = new TextEncoder();

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
	const copy = new ArrayBuffer(bytes.byteLength);
	new Uint8Array(copy).set(bytes);
	return copy;
}

interface SyntheticSlideSpec {
	title: string;
	bodyShapesXml?: string;
	speakerNotes?: string;
}

function buildSlideXml(spec: SyntheticSlideSpec): string {
	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
  xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr>
        <p:cNvPr id="1" name=""/>
        <p:cNvGrpSpPr/>
        <p:nvPr/>
      </p:nvGrpSpPr>
      <p:grpSpPr>
        <a:xfrm>
          <a:off x="0" y="0"/>
          <a:ext cx="0" cy="0"/>
          <a:chOff x="0" y="0"/>
          <a:chExt cx="0" cy="0"/>
        </a:xfrm>
      </p:grpSpPr>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Title 1"/>
          <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
          <p:nvPr><p:ph type="title"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm>
            <a:off x="457200" y="274638"/>
            <a:ext cx="8229600" cy="1143000"/>
          </a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p>
            <a:r><a:rPr lang="en-US" sz="3200" b="1"/><a:t>${spec.title}</a:t></a:r>
          </a:p>
        </p:txBody>
      </p:sp>
      ${spec.bodyShapesXml ?? ""}
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sld>`;
}

function buildNotesSlideXml(notesText: string, slideNum: number): string {
	const paragraphs = notesText
		.split("\n")
		.map(
			(line) => `<a:p><a:r><a:rPr lang="en-US"/><a:t>${line}</a:t></a:r></a:p>`
		)
		.join("");

	return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="2" name="Notes Placeholder"/>
          <p:cNvSpPr/>
          <p:nvPr><p:ph type="body" idx="1"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          ${paragraphs}
        </p:txBody>
      </p:sp>
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="3" name="Slide Number Placeholder"/>
          <p:cNvSpPr/>
          <p:nvPr><p:ph type="sldNum" idx="10"/></p:nvPr>
        </p:nvSpPr>
        <p:spPr/>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:t>${slideNum}</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>
    </p:spTree>
  </p:cSld>
</p:notes>`;
}

function buildSyntheticPptx(
	slides: readonly SyntheticSlideSpec[],
	options?: { withMacros?: boolean }
): Uint8Array {
	const withMacros = Boolean(options?.withMacros);
	const presContentType = withMacros
		? "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml"
		: "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml";

	const slideOverrides = slides
		.map((_, i) => {
			const n = i + 1;
			const parts = [
				`<Override PartName="/ppt/slides/slide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
			];
			if (slides[i]?.speakerNotes) {
				parts.push(
					`<Override PartName="/ppt/notesSlides/notesSlide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`
				);
			}
			return parts.join("\n  ");
		})
		.join("\n  ");

	const contentTypesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  ${withMacros ? '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>' : ""}
  <Override PartName="/ppt/presentation.xml" ContentType="${presContentType}"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  ${slideOverrides}
</Types>`;

	const rootRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`;

	const sldIdsXml = slides
		.map((_, i) => `<p:sldId id="${256 + i}" r:id="rIdSlide${i + 1}"/>`)
		.join("\n    ");

	const presentationXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:sldMasterIdLst>
    <p:sldMasterId id="2147483648" r:id="rIdMaster1"/>
  </p:sldMasterIdLst>
  <p:sldIdLst>
    ${sldIdsXml}
  </p:sldIdLst>
  <p:sldSz cx="9144000" cy="5143500" type="screen16x9"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>`;

	const presRelsList = [
		`<Relationship Id="rIdMaster1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>`,
		...slides.map(
			(_, i) =>
				`<Relationship Id="rIdSlide${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`
		),
	];
	if (withMacros) {
		presRelsList.push(
			`<Relationship Id="rIdVba" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>`
		);
	}
	const presRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${presRelsList.join("\n  ")}
</Relationships>`;

	const themeXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">
  <a:themeElements>
    <a:clrScheme name="Office">
      <a:dk1><a:srgbClr val="000000"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="1F2937"/></a:dk2>
      <a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>
      <a:accent1><a:srgbClr val="2563EB"/></a:accent1>
      <a:accent2><a:srgbClr val="EA580C"/></a:accent2>
      <a:accent3><a:srgbClr val="16A34A"/></a:accent3>
      <a:accent4><a:srgbClr val="9333EA"/></a:accent4>
      <a:accent5><a:srgbClr val="0891B2"/></a:accent5>
      <a:accent6><a:srgbClr val="DC2626"/></a:accent6>
      <a:hlink><a:srgbClr val="2563EB"/></a:hlink>
      <a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="Office">
      <a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`;

	const slideMasterXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rIdLayout1"/></p:sldLayoutIdLst>
</p:sldMaster>`;

	const slideMasterRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdLayout1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rIdTheme1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>`;

	const slideLayoutXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout
  xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
  type="title">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>`;

	const slideLayoutRelsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdMaster1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`;

	const entries: Record<string, Uint8Array> = {
		"[Content_Types].xml": utf8Encoder.encode(contentTypesXml),
		"_rels/.rels": utf8Encoder.encode(rootRelsXml),
		"ppt/presentation.xml": utf8Encoder.encode(presentationXml),
		"ppt/_rels/presentation.xml.rels": utf8Encoder.encode(presRelsXml),
		"ppt/theme/theme1.xml": utf8Encoder.encode(themeXml),
		"ppt/slideMasters/slideMaster1.xml": utf8Encoder.encode(slideMasterXml),
		"ppt/slideMasters/_rels/slideMaster1.xml.rels": utf8Encoder.encode(slideMasterRelsXml),
		"ppt/slideLayouts/slideLayout1.xml": utf8Encoder.encode(slideLayoutXml),
		"ppt/slideLayouts/_rels/slideLayout1.xml.rels": utf8Encoder.encode(slideLayoutRelsXml),
	};

	for (let i = 0; i < slides.length; i += 1) {
		const spec = slides[i];
		if (!spec) {
			continue;
		}
		const n = i + 1;
		entries[`ppt/slides/slide${n}.xml`] = utf8Encoder.encode(buildSlideXml(spec));

		const slideRels = [
			`<Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>`,
		];
		if (spec.speakerNotes) {
			slideRels.push(
				`<Relationship Id="rIdNotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide${n}.xml"/>`
			);
			entries[`ppt/notesSlides/notesSlide${n}.xml`] = utf8Encoder.encode(
				buildNotesSlideXml(spec.speakerNotes, n)
			);
		}
		entries[`ppt/slides/_rels/slide${n}.xml.rels`] = utf8Encoder.encode(
			`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${slideRels.join("\n  ")}
</Relationships>`
		);
	}

	if (withMacros) {
		entries["ppt/vbaProject.bin"] = new Uint8Array([0xd0, 0xcf, 0x11, 0xe0, 0x0a, 0x0b]);
	}

	return zipSync(entries, { level: 6 });
}

function buildIssue76EquationShapeXml(): string {
	return `
      <mc:AlternateContent xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">
        <mc:Choice Requires="a14">
          <p:sp>
            <p:nvSpPr>
              <p:cNvPr id="3" name="Equation TextBox"/>
              <p:cNvSpPr txBox="1"/>
              <p:nvPr/>
            </p:nvSpPr>
            <p:spPr>
              <a:xfrm>
                <a:off x="457200" y="1600200"/>
                <a:ext cx="8229600" cy="2286000"/>
              </a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            </p:spPr>
            <p:txBody>
              <a:bodyPr wrap="square"/>
              <a:lstStyle/>
              <a:p>
                <a:r><a:rPr lang="en-US" sz="2000"/><a:t>Einstein mass-energy relation: </a:t></a:r>
                <a14:m>
                  <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
                    <m:r><m:t>E=m</m:t></m:r>
                    <m:sSup>
                      <m:e><m:r><m:t>c</m:t></m:r></m:e>
                      <m:sup><m:r><m:t>2</m:t></m:r></m:sup>
                    </m:sSup>
                  </m:oMath>
                </a14:m>
              </a:p>
              <a:p>
                <a:r><a:rPr lang="en-US" sz="1800"/><a:t>Ratio form: </a:t></a:r>
                <a14:m>
                  <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
                    <m:f>
                      <m:num><m:r><m:t>a+b</m:t></m:r></m:num>
                      <m:den><m:r><m:t>2</m:t></m:r></m:den>
                    </m:f>
                  </m:oMath>
                </a14:m>
              </a:p>
            </p:txBody>
          </p:sp>
        </mc:Choice>
        <mc:Fallback>
          <p:sp>
            <p:nvSpPr>
              <p:cNvPr id="3" name="Fallback Box"/>
              <p:cNvSpPr txBox="1"/>
              <p:nvPr/>
            </p:nvSpPr>
            <p:spPr>
              <a:xfrm>
                <a:off x="457200" y="1600200"/>
                <a:ext cx="8229600" cy="2286000"/>
              </a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            </p:spPr>
            <p:txBody>
              <a:bodyPr/>
              <a:lstStyle/>
              <a:p><a:r><a:t>FALLBACK_SHOULD_NOT_WIN</a:t></a:r></a:p>
            </p:txBody>
          </p:sp>
        </mc:Fallback>
      </mc:AlternateContent>`;
}

function buildUnsupportedOmmlFallbackShapeXml(): string {
	return `
      <mc:AlternateContent xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">
        <mc:Choice Requires="a14">
          <p:sp>
            <p:nvSpPr>
              <p:cNvPr id="4" name="Accent Math Box"/>
              <p:cNvSpPr txBox="1"/>
              <p:nvPr/>
            </p:nvSpPr>
            <p:spPr>
              <a:xfrm>
                <a:off x="457200" y="1600200"/>
                <a:ext cx="8229600" cy="1800000"/>
              </a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            </p:spPr>
            <p:txBody>
              <a:bodyPr wrap="square"/>
              <a:lstStyle/>
              <a:p>
                <a:r><a:rPr lang="en-US" sz="2000"/><a:t>Unit vector accent: </a:t></a:r>
                <a14:m>
                  <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
                    <m:acc>
                      <m:accPr><m:chr m:val="^"/></m:accPr>
                      <m:e><m:r><m:t>x</m:t></m:r></m:e>
                    </m:acc>
                  </m:oMath>
                </a14:m>
              </a:p>
            </p:txBody>
          </p:sp>
        </mc:Choice>
        <mc:Fallback>
          <p:sp>
            <p:nvSpPr><p:cNvPr id="4" name="Fallback"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
            <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="500000"/></a:xfrm></p:spPr>
            <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>OLD_FALLBACK</a:t></a:r></a:p></p:txBody>
          </p:sp>
        </mc:Fallback>
      </mc:AlternateContent>`;
}

function buildSimpleBodyShapeXml(bodyText: string): string {
	return `
      <p:sp>
        <p:nvSpPr>
          <p:cNvPr id="5" name="Body Box"/>
          <p:cNvSpPr txBox="1"/>
          <p:nvPr/>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm>
            <a:off x="457200" y="1600200"/>
            <a:ext cx="8229600" cy="2000000"/>
          </a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </p:spPr>
        <p:txBody>
          <a:bodyPr/>
          <a:lstStyle/>
          <a:p><a:r><a:rPr lang="en-US" sz="2000"/><a:t>${bodyText}</a:t></a:r></a:p>
        </p:txBody>
      </p:sp>`;
}

function makePptContext(
	containerEl: HTMLElement,
	bytes: Uint8Array,
	overrides?: Partial<FormatRenderContext>
): FormatRenderContext {
	return {
		containerEl,
		filePath: "slides/physics.pptx",
		fileName: "physics.pptx",
		extension: "pptx",
		data: toArrayBuffer(bytes),
		themeMode: "original",
		wordLayout: "page",
		enableMathClickCopy: true,
		...overrides,
	};
}

describe("PowerPoint Viewer Suite (.pptx / .pptm)", () => {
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
		clearAllSharedDocumentCaches();
		hostEl.remove();
		vi.restoreAllMocks();
	});

	it.each(["#slide=1", "#slide=1-2"])("fits auto-height embeds by width for %s", async (subpath) => {
		const deckBytes = buildSyntheticPptx([{ title: "First" }, { title: "Second" }]);
		vi.spyOn(Element.prototype, "clientWidth", "get").mockReturnValue(500);
		vi.spyOn(Element.prototype, "clientHeight", "get").mockReturnValue(100);
		const session = await pptFormatAdapter.renderEmbed({
			...makePptContext(hostEl, deckBytes),
			target: parseEmbedSubpath(subpath),
		});
		const frame = hostEl.querySelector<HTMLElement>(".ne-ppt-slide-frame")!;
		const deckWidth = parseFloat(frame.style.getPropertyValue("--ne-ppt-width"));
		const scale = Number(frame.style.getPropertyValue("--ne-ppt-effective-scale"));
		expect(scale).toBeCloseTo(Math.min(1, 480 / deckWidth), 4);
		session.destroy();
	});

	it("Issue #76 regression: renders BOTH normal text AND <a14:m><m:oMath> equations from mc:AlternateContent Choice and exposes clickable LaTeX copy chips", async () => {
		const deckBytes = buildSyntheticPptx([
			{
				title: "Relativity Fundamentals",
				bodyShapesXml: buildIssue76EquationShapeXml(),
				speakerNotes: "Explain mass-energy equivalence and quadratic ratios carefully.",
			},
			{
				title: "Vector Calculus Notation",
				bodyShapesXml: buildUnsupportedOmmlFallbackShapeXml(),
				speakerNotes: "Discuss unit vector hat notation on slide two.",
			},
		]);

		const session = await pptFormatAdapter.render(makePptContext(hostEl, deckBytes));
		expect(session).toBeInstanceOf(PptRenderSession);

		// Slide 1: rendered canvas MUST contain BOTH normal text AND native MathML equation (never blank!)
		const slideCanvas = hostEl.querySelector<HTMLElement>(".ne-ppt-slide-canvas");
		expect(slideCanvas).not.toBeNull();
		const slide1Text = slideCanvas?.textContent ?? "";
		expect(slide1Text).toContain("Relativity Fundamentals");
		expect(slide1Text).toContain("Einstein mass-energy relation:");
		expect(slide1Text).toContain("Ratio form:");
		expect(slide1Text).not.toContain("FALLBACK_SHOULD_NOT_WIN");

		const mathMlElements = slideCanvas?.querySelectorAll("math") ?? [];
		expect(mathMlElements.length).toBeGreaterThanOrEqual(2);
		expect(slide1Text).toContain("E=m");
		expect(slide1Text).toContain("a+b");

		// Slide 2 thumbnail shell mounts immediately and hydrates fallback math markers on flush (no raw marker text)
		const thumb2El = hostEl.querySelector<HTMLElement>('.ne-ppt-thumb-item[data-slide-index="1"]');
		expect(thumb2El).not.toBeNull();
		(session as PptRenderSession).flushPendingThumbnails();
		expect(thumb2El?.textContent ?? "").not.toContain("NEOFFICE_PPT_MATH");
		expect(thumb2El?.querySelector(".ne-math-widget")).not.toBeNull();

		// Slide LaTeX equation chips bar is visible and copies valid LaTeX on click
		const eqBar = hostEl.querySelector<HTMLElement>(".ne-ppt-equations-bar");
		expect(eqBar?.classList.contains("ne-ppt-hidden")).toBe(false);

		const eqChips = Array.from(
			hostEl.querySelectorAll<HTMLElement>(".ne-ppt-equation-chip .ne-math-widget")
		);
		expect(eqChips.length).toBe(2);

		const firstLatex = eqChips[0]?.getAttribute("data-latex") ?? "";
		expect(firstLatex).toContain("E=m");
		expect(firstLatex).toContain("c^{2}");

		const secondLatex = eqChips[1]?.getAttribute("data-latex") ?? "";
		expect(secondLatex).toBe("\\frac{a+b}{2}");

		eqChips[1]?.click();
		await Promise.resolve();
		expect(clipboardWriteText).toHaveBeenCalledWith("$\\frac{a+b}{2}$");

		// Slide 2: unsupported OMML (<m:acc>) falls back to marker hydration while keeping normal text intact!
		await session.navigateTo({ kind: "slide", slide: 2 });
		const slide2Text = slideCanvas?.textContent ?? "";
		expect(slide2Text).toContain("Vector Calculus Notation");
		expect(slide2Text).toContain("Unit vector accent:");
		expect(slide2Text).not.toContain("OLD_FALLBACK");

		const hydratedMathInSlide = slideCanvas?.querySelector<HTMLElement>(".ne-math-widget");
		expect(hydratedMathInSlide).not.toBeNull();
		expect(hydratedMathInSlide?.getAttribute("data-latex")).toContain("\\hat{x}");

		session.destroy();
	});

	it("reads slide and notes paragraphs with a locally rebound DrawingML prefix", async () => {
		const entries = unzipSync(buildSyntheticPptx([{
			title: "Agenda",
			bodyShapesXml: buildSimpleBodyShapeXml("Slide body"),
			speakerNotes: "Speaker note",
		}]));
		for (const path of ["ppt/slides/slide1.xml", "ppt/notesSlides/notesSlide1.xml"]) {
			const xml = new TextDecoder().decode(entries[path]);
			entries[path] = utf8Encoder.encode(xml
				.replace(/<a:p>/g, '<p:p xmlns:p="http://schemas.openxmlformats.org/drawingml/2006/main">')
				.replace(/<\/a:p>/g, "</p:p>"));
		}
		const deck = await loadPptxDeck(zipSync(entries), { extension: "pptx" });
		try {
			expect(deck.slides[0]?.bodyText).toContain("Slide body");
			expect(deck.slides[0]?.speakerNotes).toBe("Speaker note");
		} finally {
			deck.disposeDeck();
		}
	});

	it("passes raised CJK embedded-font limits to pptx-renderer without validation error", async () => {
		expect(PPTX_EMBEDDED_FONT_LIMITS.maxFaces).toBeGreaterThanOrEqual(32);
		expect(PPTX_EMBEDDED_FONT_LIMITS.maxInputBytesPerFace).toBeGreaterThanOrEqual(32 * 1024 * 1024);
		expect(PPTX_EMBEDDED_FONT_LIMITS.maxDecompressedBytesPerFace).toBeGreaterThanOrEqual(48 * 1024 * 1024);
		expect(PPTX_EMBEDDED_FONT_LIMITS.maxTotalDecompressedBytes).toBeGreaterThanOrEqual(128 * 1024 * 1024);
		expect(PPTX_EMBEDDED_FONT_LIMITS.maxProcessingMs).toBeGreaterThanOrEqual(2000);

		const deck = await loadPptxDeck(
			buildSyntheticPptx([{ title: "CJK Font Limits", bodyShapesXml: buildSimpleBodyShapeXml("한글 폰트 테스트") }]),
			{ extension: "pptx" }
		);
		try {
			const rendered = deck.renderSlideElement(0, document);
			await rendered.ready;
			expect(rendered.element.textContent).toContain("한글 폰트 테스트");
			rendered.dispose();
		} finally {
			deck.disposeDeck();
		}
	});

	it("extracts speaker notes, searches across slide body + speaker notes, and supports #slide=2 navigation & renderEmbed", async () => {
		const deckBytes = buildSyntheticPptx([
			{
				title: "Agenda Overview",
				bodyShapesXml: buildSimpleBodyShapeXml("Quarterly architecture milestone summary."),
				speakerNotes: "Remind stakeholders about the photonics timeline.",
			},
			{
				title: "Deep Dive Results",
				bodyShapesXml: buildSimpleBodyShapeXml("Photonics throughput increased by 42%."),
				speakerNotes: "Highlight thermal headroom details from lab validation.",
			},
			{
				title: "Next Steps",
				bodyShapesXml: buildSimpleBodyShapeXml("Production rollout schedule."),
				speakerNotes: "Confirm Q4 deployment milestones.",
			},
		]);

		// Initial target #slide=2 navigates immediately to slide 2
		const targetSlide2 = parseEmbedSubpath("#slide=2", "ppt");
		expect(targetSlide2).toEqual({ kind: "slide", slide: 2, raw: "#slide=2" });

		const session = (await pptFormatAdapter.render(
			makePptContext(hostEl, deckBytes, { initialTarget: targetSlide2 })
		)) as PptRenderSession;

		expect(session.getCurrentSlideIndex()).toBe(1);
		expect(hostEl.querySelector(".ne-ppt-slide-canvas")?.getAttribute("data-active-slide")).toBe(
			"2"
		);

		// Speaker notes drawer toggle & slide number exclusion
		const notesDrawer = hostEl.querySelector<HTMLElement>(".ne-ppt-notes-drawer");
		expect(notesDrawer?.classList.contains("ne-ppt-hidden")).toBe(true);
		session.toggleSpeakerNotes(true);
		expect(notesDrawer?.classList.contains("ne-ppt-hidden")).toBe(false);
		expect(notesDrawer?.textContent).toContain("Highlight thermal headroom details");
		expect(notesDrawer?.querySelector(".ne-ppt-notes-body")?.textContent?.trim()).toBe(
			"Highlight thermal headroom details from lab validation."
		);

		// Search across BOTH slide body AND speaker notes
		const hits = session.search("photonics");
		expect(hits.length).toBe(2);
		expect(hits.some((h) => h.locationLabel === "Slide 1 (notes)")).toBe(true);
		expect(hits.some((h) => h.locationLabel === "Slide 2")).toBe(true);

		// Highlighting a speaker-notes match navigates to Slide 1, opens notes, and wraps <mark>
		const notesHitIdx = hits.findIndex((h) => h.locationLabel === "Slide 1 (notes)");
		session.toggleSpeakerNotes(false);
		session.highlightMatch(notesHitIdx);
		expect(session.getCurrentSlideIndex()).toBe(0);
		expect(notesDrawer?.classList.contains("ne-ppt-hidden")).toBe(false);
		expect(
			hostEl.querySelector(".ne-ppt-notes-body mark.ne-ppt-search-hit")?.textContent?.toLowerCase()
		).toBe("photonics");

		// Markdown export includes speaker notes blockquote
		const md = session.toMarkdown();
		expect(md).toContain("## Slide 1: Agenda Overview");
		expect(md).toContain("> Remind stakeholders about the photonics timeline.");

		// Index data extraction covers all slides + notes
		const indexed = await pptFormatAdapter.extractIndexData(
			toArrayBuffer(deckBytes),
			"slides/physics.pptx",
			"pptx",
			1234,
			deckBytes.byteLength
		);
		expect(indexed?.sections.length).toBe(3);
		expect(indexed?.sections[0]?.subpath).toBe("#slide=1");
		expect(indexed?.sections[0]?.text).toContain("photonics timeline");

		session.destroy();

		// renderEmbed with #slide=2 renders single slide without thumbnail rail or nav chrome
		const embedHost = document.createElement("div");
		document.body.appendChild(embedHost);
		const embedSession = await pptFormatAdapter.renderEmbed({
			...makePptContext(embedHost, deckBytes),
			target: targetSlide2,
		});
		expect(embedHost.querySelector(".ne-ppt-root")?.classList.contains("ne-ppt-embed-single")).toBe(
			true
		);
		expect(embedHost.querySelector(".ne-ppt-rail")).toBeNull();
		expect(embedHost.querySelector(".ne-ppt-nav-bar")).toBeNull();
		expect(embedHost.querySelector(".ne-ppt-slide-canvas")?.getAttribute("data-active-slide")).toBe(
			"2"
		);
		expect(embedHost.textContent).toContain("Photonics throughput increased by 42%.");
		embedSession.destroy();
		embedHost.remove();
	});

	it("strips VBA macros from .pptm cleanly and keeps rapid next/prev navigation free of thumbnail oscillation", async () => {
		const slideSpecs: SyntheticSlideSpec[] = Array.from({ length: 15 }, (_, idx) => ({
			title: `Deck Slide ${idx + 1}`,
			bodyShapesXml: buildSimpleBodyShapeXml(`Body content for slide ${idx + 1}.`),
		}));

		const pptmBytes = buildSyntheticPptx(slideSpecs, { withMacros: true });
		let reported: SanitizationReport | undefined;

		const session = (await pptFormatAdapter.render(
			makePptContext(hostEl, pptmBytes, {
				filePath: "slides/macro-deck.pptm",
				fileName: "macro-deck.pptm",
				extension: "pptm",
				onSanitizationReport: (report) => {
					reported = report;
				},
			})
		)) as PptRenderSession;

		expect(session.sanitizationReport.macrosStripped).toBe(true);
		expect(reported?.macrosStripped).toBe(true);

		const railEl = hostEl.querySelector<HTMLElement>(".ne-ppt-rail");
		expect(railEl).not.toBeNull();

		// Simulate rapid next/prev navigation interspersed with thumbnail rail scroll events
		for (let step = 0; step < 12; step += 1) {
			session.stepSlide(1);
			if (railEl) {
				railEl.scrollTop = 0;
				railEl.dispatchEvent(new Event("scroll"));
			}
			expect(session.getCurrentSlideIndex()).toBe(step + 1);
			expect(session.isProgrammaticScrollLocked()).toBe(true);
		}

		// Step back rapidly 5 slides while scrolling thumbnail rail to bottom
		for (let step = 0; step < 5; step += 1) {
			session.stepSlide(-1);
			if (railEl) {
				railEl.scrollTop = 1200;
				railEl.dispatchEvent(new Event("scroll"));
			}
			expect(session.getCurrentSlideIndex()).toBe(11 - step);
		}

		// Final settled slide MUST be index 7 (Slide 8), with deterministic canvas & single active thumbnail
		expect(session.getCurrentSlideIndex()).toBe(7);
		expect(hostEl.querySelector(".ne-ppt-slide-canvas")?.getAttribute("data-active-slide")).toBe(
			"8"
		);
		expect(hostEl.querySelector(".ne-ppt-slide-canvas")?.textContent).toContain(
			"Body content for slide 8."
		);

		// Scroll rail back to show slide 8 and verify exactly one active thumbnail
		if (railEl) {
			railEl.scrollTop = 7 * 104;
			railEl.dispatchEvent(new Event("scroll"));
		}
		const activeThumbs = hostEl.querySelectorAll<HTMLElement>(".ne-ppt-thumb-item.is-active");
		expect(activeThumbs.length).toBe(1);
		expect(activeThumbs[0]?.getAttribute("data-slide-index")).toBe("7");

		session.destroy();
		expect(hostEl.querySelector(".ne-ppt-root")).toBeNull();
	});

	it("supports direct slide number jump input with Enter, blur, Escape, clamping, range bounds, and 'g' shortcut", async () => {
		const slideSpecs: SyntheticSlideSpec[] = Array.from({ length: 6 }, (_, idx) => ({
			title: `Jump Slide ${idx + 1}`,
			bodyShapesXml: buildSimpleBodyShapeXml(`Content on jump slide ${idx + 1}.`),
		}));
		const deckBytes = buildSyntheticPptx(slideSpecs);
		const session = (await pptFormatAdapter.render(
			makePptContext(hostEl, deckBytes)
		)) as PptRenderSession;

		const counter = hostEl.querySelector<HTMLElement>(".ne-ppt-counter");
		const input = hostEl.querySelector<HTMLInputElement>(".ne-ppt-slide-input");
		const totalEl = hostEl.querySelector<HTMLElement>(".ne-ppt-counter-total");
		const rootEl = hostEl.querySelector<HTMLElement>(".ne-ppt-root");
		expect(counter).not.toBeNull();
		expect(input).not.toBeNull();
		expect(totalEl?.textContent).toBe("/ 6");
		expect(input?.min).toBe("1");
		expect(input?.max).toBe("6");
		expect(input?.getAttribute("inputmode")).toBe("numeric");
		expect(input?.getAttribute("aria-label")).toBe("Jump to slide number");
		expect(input?.value).toBe("1");

		// Keyboard shortcut 'g' focuses and selects the input
		rootEl?.focus();
		const selectSpy = vi.spyOn(input!, "select");
		rootEl?.dispatchEvent(new KeyboardEvent("keydown", { key: "g", bubbles: true }));
		expect(document.activeElement).toBe(input);
		expect(selectSpy).toHaveBeenCalled();

		// Typing a valid slide number and pressing Enter jumps & blurs
		input!.value = "4";
		input!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
		expect(session.getCurrentSlideIndex()).toBe(3);
		expect(input!.value).toBe("4");
		expect(document.activeElement).not.toBe(input);

		// Out-of-range high value clamps to max slide on blur
		input!.value = "999";
		input!.dispatchEvent(new Event("blur"));
		expect(session.getCurrentSlideIndex()).toBe(5);
		expect(input!.value).toBe("6");

		// Out-of-range low value clamps to min slide on change
		input!.value = "0";
		input!.dispatchEvent(new Event("change"));
		expect(session.getCurrentSlideIndex()).toBe(0);
		expect(input!.value).toBe("1");

		// Navigate to slide 3 then test empty / invalid revert on blur
		session.goToSlide(2, true);
		expect(input!.value).toBe("3");

		input!.value = "";
		input!.dispatchEvent(new Event("blur"));
		expect(session.getCurrentSlideIndex()).toBe(2);
		expect(input!.value).toBe("3");

		// Escape reverts input to current slide number without navigating
		input!.focus();
		input!.value = "5";
		input!.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
		expect(session.getCurrentSlideIndex()).toBe(2);
		expect(input!.value).toBe("3");
		expect(document.activeElement).not.toBe(input);

		session.destroy();

		// Range embed keeps min..max bounds on the jump input
		const rangeHost = document.createElement("div");
		document.body.appendChild(rangeHost);
		const rangeSession = (await pptFormatAdapter.renderEmbed({
			...makePptContext(rangeHost, deckBytes),
			target: { kind: "slide-range", startSlide: 2, endSlide: 4, raw: "#slide=2-4" },
		})) as PptRenderSession;

		const rangeInput = rangeHost.querySelector<HTMLInputElement>(".ne-ppt-slide-input");
		expect(rangeInput?.min).toBe("2");
		expect(rangeInput?.max).toBe("4");
		expect(rangeInput?.value).toBe("2");

		rangeInput!.value = "1";
		rangeInput!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
		expect(rangeSession.getCurrentSlideIndex()).toBe(1);
		expect(rangeInput!.value).toBe("2");

		rangeInput!.value = "6";
		rangeInput!.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
		expect(rangeSession.getCurrentSlideIndex()).toBe(3);
		expect(rangeInput!.value).toBe("4");

		rangeSession.destroy();
		rangeHost.remove();
	});

	it("toggles thumbnails rail, equations bar across slide navigation, and Focus mode with ancestor cleanup on destroy", async () => {
		const deckBytes = buildSyntheticPptx([
			{
				title: "Equations Slide 1",
				bodyShapesXml: buildIssue76EquationShapeXml(),
			},
			{
				title: "Equations Slide 2",
				bodyShapesXml: buildUnsupportedOmmlFallbackShapeXml(),
			},
			{
				title: "Plain Slide 3",
				bodyShapesXml: buildSimpleBodyShapeXml("No equations here."),
			},
		]);

		const viewerAncestor = document.createElement("div");
		viewerAncestor.classList.add("ne-office-viewer");
		const toolbarEl = document.createElement("div");
		toolbarEl.classList.add("ne-office-toolbar");
		const innerHost = document.createElement("div");
		viewerAncestor.appendChild(toolbarEl);
		viewerAncestor.appendChild(innerHost);
		hostEl.appendChild(viewerAncestor);

		const session = (await pptFormatAdapter.render(
			makePptContext(innerHost, deckBytes)
		)) as PptRenderSession;

		const rootEl = innerHost.querySelector<HTMLElement>(".ne-ppt-root");
		const railEl = innerHost.querySelector<HTMLElement>(".ne-ppt-rail");
		const railToggleBtn = innerHost.querySelector<HTMLButtonElement>(".ne-ppt-rail-toggle-btn");
		const eqBarEl = innerHost.querySelector<HTMLElement>(".ne-ppt-equations-bar");
		const eqToggleBtn = innerHost.querySelector<HTMLButtonElement>(".ne-ppt-equations-toggle-btn");
		const focusToggleBtn = innerHost.querySelector<HTMLButtonElement>(".ne-ppt-focus-toggle-btn");
		const floatingBarEl = innerHost.querySelector<HTMLElement>(".ne-ppt-focus-floating-bar");
		const focusCounterEl = innerHost.querySelector<HTMLElement>(".ne-ppt-focus-counter");
		const focusNextBtn = innerHost.querySelector<HTMLButtonElement>(".ne-ppt-focus-next-btn");
		const focusExitBtn = innerHost.querySelector<HTMLButtonElement>(".ne-ppt-focus-exit-btn");

		expect(railToggleBtn?.getAttribute("aria-pressed")).toBe("true");
		expect(eqToggleBtn?.getAttribute("aria-pressed")).toBe("true");
		expect(focusToggleBtn?.getAttribute("aria-pressed")).toBe("false");
		expect(railEl?.classList.contains("ne-ppt-hidden")).toBe(false);
		expect(eqBarEl?.classList.contains("ne-ppt-hidden")).toBe(false);
		expect(floatingBarEl?.classList.contains("ne-ppt-hidden")).toBe(true);

		// 1. Thumbnails toggle via button and 't' shortcut
		railToggleBtn?.click();
		expect(railEl?.classList.contains("ne-ppt-hidden")).toBe(true);
		expect(railToggleBtn?.getAttribute("aria-pressed")).toBe("false");
		expect(railToggleBtn?.classList.contains("is-active")).toBe(false);

		rootEl?.dispatchEvent(new KeyboardEvent("keydown", { key: "t", bubbles: true }));
		expect(railEl?.classList.contains("ne-ppt-hidden")).toBe(false);
		expect(railToggleBtn?.getAttribute("aria-pressed")).toBe("true");
		expect(railToggleBtn?.classList.contains("is-active")).toBe(true);

		// 2. Equations bar toggle persists hidden state across slide navigation
		eqToggleBtn?.click();
		expect(eqBarEl?.classList.contains("ne-ppt-hidden")).toBe(true);
		expect(eqToggleBtn?.getAttribute("aria-pressed")).toBe("false");

		// Navigate to Slide 2 which also has an equation: bar MUST stay hidden
		session.goToSlide(1, true);
		expect(eqBarEl?.classList.contains("ne-ppt-hidden")).toBe(true);

		// Toggle equations bar back on: immediately displays Slide 2's equation chip
		eqToggleBtn?.click();
		expect(eqBarEl?.classList.contains("ne-ppt-hidden")).toBe(false);
		expect(eqToggleBtn?.getAttribute("aria-pressed")).toBe("true");
		expect(innerHost.querySelectorAll(".ne-ppt-equation-chip").length).toBe(1);

		// 3. Focus mode enter/exit via button, floating bar, 'f', Escape, and cleanup on destroy()
		focusToggleBtn?.click();
		expect(rootEl?.classList.contains("ne-ppt-focus-mode")).toBe(true);
		expect(viewerAncestor.classList.contains("ne-ppt-focus-mode")).toBe(true);
		expect(focusToggleBtn?.getAttribute("aria-pressed")).toBe("true");
		expect(floatingBarEl?.classList.contains("ne-ppt-hidden")).toBe(false);
		expect(focusCounterEl?.textContent).toBe("2 / 3");

		// Floating bar Next advances slide and updates floating counter
		focusNextBtn?.click();
		expect(session.getCurrentSlideIndex()).toBe(2);
		expect(focusCounterEl?.textContent).toBe("3 / 3");

		// Exit focus via floating bar button
		focusExitBtn?.click();
		expect(rootEl?.classList.contains("ne-ppt-focus-mode")).toBe(false);
		expect(viewerAncestor.classList.contains("ne-ppt-focus-mode")).toBe(false);
		expect(floatingBarEl?.classList.contains("ne-ppt-hidden")).toBe(true);

		// Re-enter via 'f' shortcut, exit via Escape
		rootEl?.dispatchEvent(new KeyboardEvent("keydown", { key: "f", bubbles: true }));
		expect(viewerAncestor.classList.contains("ne-ppt-focus-mode")).toBe(true);
		rootEl?.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
		expect(viewerAncestor.classList.contains("ne-ppt-focus-mode")).toBe(false);

		// Enter focus mode again and verify destroy() cleans up ancestor class
		session.toggleFocusMode(true);
		expect(viewerAncestor.classList.contains("ne-ppt-focus-mode")).toBe(true);
		session.destroy();
		expect(viewerAncestor.classList.contains("ne-ppt-focus-mode")).toBe(false);
	});

	it("preserves DrawingML <a:rPr> (sz, b, solidFill) while stripping italic when patching unsupported <a14:m> math", async () => {
		const styledUnsupportedMathShapeXml = `
      <mc:AlternateContent xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">
        <mc:Choice Requires="a14">
          <p:sp>
            <p:nvSpPr>
              <p:cNvPr id="7" name="Styled Vector Box"/>
              <p:cNvSpPr txBox="1"/>
              <p:nvPr/>
            </p:nvSpPr>
            <p:spPr>
              <a:xfrm>
                <a:off x="457200" y="1600200"/>
                <a:ext cx="8229600" cy="1800000"/>
              </a:xfrm>
              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            </p:spPr>
            <p:txBody>
              <a:bodyPr wrap="square"/>
              <a:lstStyle/>
              <a:p>
                <a14:m>
                  <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
                    <m:acc>
                      <m:accPr>
                        <m:chr m:val="\u0304"/>
                        <m:ctrlPr>
                          <a:rPr lang="en-US" smtClean="0"/>
                        </m:ctrlPr>
                      </m:accPr>
                      <m:e>
                        <m:r>
                          <m:rPr><m:sty m:val="p"/></m:rPr>
                          <a:rPr lang="en-US" sz="3800" b="1" i="1">
                            <a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill>
                          </a:rPr>
                          <m:t>u</m:t>
                        </m:r>
                      </m:e>
                    </m:acc>
                  </m:oMath>
                </a14:m>
              </a:p>
            </p:txBody>
          </p:sp>
        </mc:Choice>
        <mc:Fallback>
          <p:sp>
            <p:nvSpPr><p:cNvPr id="7" name="Fallback"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
            <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="500000"/></a:xfrm></p:spPr>
            <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>OLD_FALLBACK</a:t></a:r></a:p></p:txBody>
          </p:sp>
        </mc:Fallback>
      </mc:AlternateContent>`;

		const slideXml = buildSlideXml({
			title: "Styled Overbar Vector",
			bodyShapesXml: styledUnsupportedMathShapeXml,
		});

		const patched = patchUnsupportedPptxMathInSlideXml(slideXml);
		expect(patched.changed).toBe(true);
		expect(patched.placeholders.size).toBe(1);

		const patchedDoc = new DOMParser().parseFromString(patched.xml, "application/xml");
		const runs = Array.from(patchedDoc.getElementsByTagName("*")).filter(
			(el) => (el.localName || el.tagName.split(":").pop()) === "r"
		);
		const markerRun = runs.find((run) =>
			(run.textContent ?? "").includes("NEOFFICE_PPT_MATH_0")
		);
		expect(markerRun).toBeDefined();

		const childEls = Array.from(markerRun!.childNodes).filter(
			(node): node is Element => node.nodeType === 1
		);
		expect(childEls.length).toBe(2);
		expect(childEls[0]?.localName || childEls[0]?.tagName.split(":").pop()).toBe("rPr");
		expect(childEls[1]?.localName || childEls[1]?.tagName.split(":").pop()).toBe("t");

		const preservedRPr = childEls[0]!;
		expect(preservedRPr.getAttribute("sz")).toBe("3800");
		expect(preservedRPr.getAttribute("b")).toBe("1");
		expect(preservedRPr.getAttribute("i")).toBeNull();
		const srgbClr = Array.from(preservedRPr.getElementsByTagName("*")).find(
			(el) => (el.localName || el.tagName.split(":").pop()) === "srgbClr"
		);
		expect(srgbClr?.getAttribute("val")).toBe("1F4E79");

		// Also verify end-to-end rendering passes the preserved font-size & color to the hydrated widget's span
		const deckBytes = buildSyntheticPptx([
			{
				title: "Styled Overbar Vector",
				bodyShapesXml: styledUnsupportedMathShapeXml,
			},
		]);
		const session = await pptFormatAdapter.render(makePptContext(hostEl, deckBytes));
		const widget = hostEl.querySelector<HTMLElement>(".ne-ppt-slide-canvas .ne-math-widget");
		expect(widget).not.toBeNull();
		const runSpan = widget?.parentElement;
		expect(runSpan).not.toBeNull();
		// sz="3800" => 38pt (pptx-renderer renders pt or px equivalent), color #1F4E79 => rgb(31, 78, 121)
		expect(runSpan?.style.fontSize).toMatch(/^(38pt|50\.6\d*px)$/);
		expect(runSpan?.style.color).toMatch(/(#1f4e79|rgb\(31,\s*78,\s*121\))/i);
		expect(runSpan?.style.fontStyle).not.toBe("italic");
		session.destroy();

		// Also verify fallback to <m:ctrlPr><a:rPr> when <m:r> has no DrawingML <a:rPr>
		const ctrlPrOnlyXml = buildSlideXml({
			title: "CtrlPr Styled Math",
			bodyShapesXml: `
      <p:sp>
        <p:nvSpPr><p:cNvPr id="8" name="CtrlPr Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="500000"/></a:xfrm></p:spPr>
        <p:txBody>
          <a:bodyPr/><a:lstStyle/>
          <a:p>
            <a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">
              <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
                <m:acc>
                  <m:accPr>
                    <m:chr m:val="^"/>
                    <m:ctrlPr>
                      <a:rPr lang="en-US" sz="2800" i="1">
                        <a:solidFill><a:srgbClr val="C00000"/></a:solidFill>
                      </a:rPr>
                    </m:ctrlPr>
                  </m:accPr>
                  <m:e><m:r><m:t>v</m:t></m:r></m:e>
                </m:acc>
              </m:oMath>
            </a14:m>
          </a:p>
        </p:txBody>
      </p:sp>`,
		});
		const patchedCtrlPr = patchUnsupportedPptxMathInSlideXml(ctrlPrOnlyXml);
		expect(patchedCtrlPr.changed).toBe(true);
		expect(patchedCtrlPr.xml).toContain('sz="2800"');
		expect(patchedCtrlPr.xml).toContain('val="C00000"');
		expect(patchedCtrlPr.xml).not.toContain('i="1"');
	});

	it("resolves DrawingML paragraphs by XML namespace even when DrawingML is bound to prefix p", async () => {
		const slideXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pml:sld
  xmlns:p="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
  xmlns:pml="http://schemas.openxmlformats.org/presentationml/2006/main">
  <pml:cSld>
    <pml:spTree>
      <pml:nvGrpSpPr><pml:cNvPr id="1" name=""/><pml:cNvGrpSpPr/><pml:nvPr/></pml:nvGrpSpPr>
      <pml:grpSpPr/>
      <pml:sp>
        <pml:nvSpPr><pml:cNvPr id="2" name="Title 1"/><pml:cNvSpPr/><pml:nvPr><pml:ph type="title"/></pml:nvPr></pml:nvSpPr>
        <pml:spPr><p:xfrm><p:off x="0" y="0"/><p:ext cx="6000000" cy="800000"/></p:xfrm></pml:spPr>
        <pml:txBody><p:bodyPr/><p:lstStyle/><p:p><p:r><p:t>Namespace Prefix Title</p:t></p:r></p:p></pml:txBody>
      </pml:sp>
      <pml:sp>
        <pml:nvSpPr><pml:cNvPr id="3" name="Body 1"/><pml:cNvSpPr txBox="1"/><pml:nvPr/></pml:nvSpPr>
        <pml:spPr><p:xfrm><p:off x="0" y="900000"/><p:ext cx="6000000" cy="1200000"/></p:xfrm></pml:spPr>
        <pml:txBody><p:bodyPr/><p:lstStyle/><p:p><p:r><p:t>DrawingML body under prefix p.</p:t></p:r></p:p></pml:txBody>
      </pml:sp>
    </pml:spTree>
  </pml:cSld>
</pml:sld>`;

		const notesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pml:notes
  xmlns:p="http://schemas.openxmlformats.org/drawingml/2006/main"
  xmlns:pml="http://schemas.openxmlformats.org/presentationml/2006/main">
  <pml:cSld>
    <pml:spTree>
      <pml:nvGrpSpPr><pml:cNvPr id="1" name=""/><pml:cNvGrpSpPr/><pml:nvPr/></pml:nvGrpSpPr>
      <pml:grpSpPr/>
      <pml:sp>
        <pml:nvSpPr><pml:cNvPr id="2" name="Notes"/><pml:cNvSpPr/><pml:nvPr><pml:ph type="body"/></pml:nvPr></pml:nvSpPr>
        <pml:txBody><p:bodyPr/><p:lstStyle/><p:p><p:r><p:t>Speaker note under prefix p.</p:t></p:r></p:p></pml:txBody>
      </pml:sp>
      <pml:sp>
        <pml:nvSpPr><pml:cNvPr id="3" name="SlideNum"/><pml:cNvSpPr/><pml:nvPr><pml:ph type="sldNum"/></pml:nvPr></pml:nvSpPr>
        <pml:txBody><p:bodyPr/><p:lstStyle/><p:p><p:r><p:t>1</p:t></p:r></p:p></pml:txBody>
      </pml:sp>
    </pml:spTree>
  </pml:cSld>
</pml:notes>`;

		const deckBytes = zipSync({
			"[Content_Types].xml": utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>
</Types>`),
			"_rels/.rels": utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`),
			"ppt/presentation.xml": utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>
  <p:sldSz cx="9144000" cy="6858000"/>
</p:presentation>`),
			"ppt/_rels/presentation.xml.rels": utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
</Relationships>`),
			"ppt/slides/slide1.xml": utf8Encoder.encode(slideXml),
			"ppt/slides/_rels/slide1.xml.rels": utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/>
</Relationships>`),
			"ppt/notesSlides/notesSlide1.xml": utf8Encoder.encode(notesXml),
		});

		const session = await pptFormatAdapter.render(makePptContext(hostEl, deckBytes));
		expect(session).toBeInstanceOf(PptRenderSession);

		const bodyHits = session.search("DrawingML body under prefix p");
		expect(bodyHits.length).toBeGreaterThanOrEqual(1);

		const noteHits = session.search("Speaker note under prefix p");
		expect(noteHits.some((h) => h.locationLabel === "Slide 1 (notes)")).toBe(true);

		const markdown = session.toMarkdown();
		expect(markdown).toContain("Namespace Prefix Title");
		expect(markdown).toContain("DrawingML body under prefix p.");
		expect(markdown).toContain("Speaker note under prefix p.");
		expect(markdown).not.toContain("> 1");

		session.destroy();
	});

	it("lazily transcodes PPTX TIFF/EMF media on slide render and caches results per deck", async () => {
		const rgba = new Uint8Array([
			255, 0, 0, 255, 0, 255, 0, 255,
			0, 0, 255, 255, 255, 255, 0, 255,
		]);
		const tiffBytes = new Uint8Array(UTIF.encodeImage(rgba, 2, 2));

		const emfHeaderSize = 88;
		const emfRectSize = 24;
		const emfEofSize = 20;
		const emfBytes = new Uint8Array(emfHeaderSize + emfRectSize + emfEofSize);
		const ev = new DataView(emfBytes.buffer);
		ev.setUint32(0, 1, true);
		ev.setUint32(4, emfHeaderSize, true);
		ev.setInt32(16, 120, true);
		ev.setInt32(20, 80, true);
		ev.setInt32(32, 3200, true);
		ev.setInt32(36, 2100, true);
		ev.setUint32(40, 0x464d4520, true);
		ev.setUint32(44, 0x00010000, true);
		ev.setUint32(48, emfBytes.byteLength, true);
		ev.setUint32(52, 3, true);
		ev.setUint16(56, 1, true);
		ev.setInt32(72, 1024, true);
		ev.setInt32(76, 768, true);
		ev.setInt32(80, 320, true);
		ev.setInt32(84, 240, true);
		ev.setUint32(emfHeaderSize, 43, true);
		ev.setUint32(emfHeaderSize + 4, emfRectSize, true);
		ev.setInt32(emfHeaderSize + 8, 5, true);
		ev.setInt32(emfHeaderSize + 12, 5, true);
		ev.setInt32(emfHeaderSize + 16, 110, true);
		ev.setInt32(emfHeaderSize + 20, 70, true);
		const eofOff = emfHeaderSize + emfRectSize;
		ev.setUint32(eofOff, 14, true);
		ev.setUint32(eofOff + 4, emfEofSize, true);
		ev.setUint32(eofOff + 12, 16, true);
		ev.setUint32(eofOff + 16, emfEofSize, true);

		const makePicXml = (id: number, relId: string): string => `
      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="${id}" name="Pic ${id}"/>
          <p:cNvPicPr/>
          <p:nvPr/>
        </p:nvPicPr>
        <p:blipFill>
          <a:blip r:embed="${relId}"/>
          <a:stretch><a:fillRect/></a:stretch>
        </p:blipFill>
        <p:spPr>
          <a:xfrm><a:off x="457200" y="1600200"/><a:ext cx="2286000" cy="1524000"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </p:spPr>
      </p:pic>`;

		const entries = unzipSync(
			buildSyntheticPptx([
				{ title: "Slide One TIFF", bodyShapesXml: makePicXml(10, "rIdImg1") },
				{ title: "Slide Two EMF", bodyShapesXml: makePicXml(11, "rIdImg2") },
			])
		);
		entries["ppt/media/image1.tif"] = tiffBytes;
		entries["ppt/media/image2.emf"] = emfBytes;
		entries["ppt/slides/_rels/slide1.xml.rels"] = utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.tif"/>
</Relationships>`);
		entries["ppt/slides/_rels/slide2.xml.rels"] = utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rIdImg2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image2.emf"/>
</Relationships>`);

		const createdBlobs: Blob[] = [];
		const revokedUrls: string[] = [];
		const origCreateObjectURLDesc = Object.getOwnPropertyDescriptor(URL, "createObjectURL");
		const origRevokeObjectURLDesc = Object.getOwnPropertyDescriptor(URL, "revokeObjectURL");
		let blobSeq = 0;
		Object.defineProperty(URL, "createObjectURL", {
			value: vi.fn((obj: Blob | MediaSource) => {
				if (obj instanceof Blob) createdBlobs.push(obj);
				blobSeq += 1;
				return `blob:mock-${blobSeq}`;
			}),
			configurable: true,
			writable: true,
		});
		Object.defineProperty(URL, "revokeObjectURL", {
			value: vi.fn((url: string) => {
				revokedUrls.push(url);
			}),
			configurable: true,
			writable: true,
		});

		try {
			const deck = await loadPptxDeck(zipSync(entries), { extension: "pptx" });
			try {
				expect(deck.mediaResolver?.totalCount).toBe(2);
				expect(deck.mediaResolver?.totalBytes).toBe(tiffBytes.byteLength + emfBytes.byteLength);
				expect(deck.mediaResolver?.loadedCount).toBe(0);
				expect(deck.mediaResolver?.loadedBytes).toBe(0);

				// Rendering slide 1 transcodes ONLY slide 1's TIFF -> PNG
				const r1 = deck.renderSlideElement(0, document);
				await r1.ready;
				expect(deck.mediaResolver?.loadedCount).toBe(1);
				expect(deck.mediaResolver?.loadedBytes).toBeGreaterThan(0);
				expect(createdBlobs.length).toBe(1);
				expect(createdBlobs[0]?.type).toBe("image/png");
				const img1 = r1.element.querySelector("img");
				expect(img1).not.toBeNull();
				expect(img1?.classList.contains("ne-preserve-color")).toBe(true);
				r1.dispose();

				// Re-rendering slide 1 hits resolver & mediaUrlCache with zero re-transcoding
				const r1Again = deck.renderSlideElement(0, document);
				await r1Again.ready;
				expect(deck.mediaResolver?.loadedCount).toBe(1);
				expect(createdBlobs.length).toBe(1);
				r1Again.dispose();

				// Rendering slide 2 transcodes slide 2's EMF -> SVG
				const r2 = deck.renderSlideElement(1, document);
				await r2.ready;
				expect(deck.mediaResolver?.loadedCount).toBe(2);
				expect(createdBlobs.length).toBe(2);
				expect(createdBlobs[1]?.type).toBe("image/svg+xml");
				const img2 = r2.element.querySelector("img");
				expect(img2).not.toBeNull();
				expect(img2?.classList.contains("ne-preserve-color")).toBe(true);
				r2.dispose();
			} finally {
				deck.disposeDeck();
			}
			expect(deck.mediaResolver?.loadedCount).toBe(0);
			expect(revokedUrls).toEqual(["blob:mock-1", "blob:mock-2"]);
		} finally {
			if (origCreateObjectURLDesc) {
				Object.defineProperty(URL, "createObjectURL", origCreateObjectURLDesc);
			} else {
				Reflect.deleteProperty(URL, "createObjectURL");
			}
			if (origRevokeObjectURLDesc) {
				Object.defineProperty(URL, "revokeObjectURL", origRevokeObjectURLDesc);
			} else {
				Reflect.deleteProperty(URL, "revokeObjectURL");
			}
		}
	});

	it("de-obfuscates .odttf and extracts valid .ttf/.otf embedded fonts while rejecting malformed payloads", async () => {
		const makeFakeSfnt = (magic: readonly [number, number, number, number]): Uint8Array<ArrayBuffer> => {
			const buf = new Uint8Array(64);
			buf[0] = magic[0];
			buf[1] = magic[1];
			buf[2] = magic[2];
			buf[3] = magic[3];
			for (let i = 4; i < buf.length; i += 1) buf[i] = (i * 17 + 3) & 0xff;
			return buf;
		};
		const parseGuidHex = (hex: string): Uint8Array => {
			const out = new Uint8Array(16);
			for (let i = 0; i < 16; i += 1) out[i] = Number.parseInt(hex.slice(i * 2, i * 2 + 2), 16);
			return out;
		};
		const obfuscateOdttf = (plain: Uint8Array, guidHex: string, reversed = true): Uint8Array<ArrayBuffer> => {
			const key = parseGuidHex(guidHex);
			const out = new Uint8Array(plain);
			for (let i = 0; i < 32; i += 1) {
				const k = reversed ? key[15 - (i & 15)]! : key[i & 15]!;
				out[i] = (plain[i] ?? 0) ^ k;
			}
			return out;
		};

		const otfPlain = makeFakeSfnt([0x4f, 0x54, 0x54, 0x4f]); // "OTTO"
		const ttfPlain = makeFakeSfnt([0x00, 0x01, 0x00, 0x00]); // TrueType
		const guid1 = "B01815A09266411F9883064415A615D3";
		const guid2 = "0123456789ABCDEF0123456789ABCDEF";
		const odttfReversed = obfuscateOdttf(otfPlain, guid1, true);
		const odttfForward = obfuscateOdttf(ttfPlain, guid2, false);

		// Direct unit checks on deobfuscateOdttfFont
		const decodedOtf = deobfuscateOdttfFont(odttfReversed, "ppt/fonts/{B01815A0-9266-411F-9883-064415A615D3}.odttf");
		expect(decodedOtf).not.toBeNull();
		expect(Array.from(decodedOtf!.subarray(0, 4))).toEqual([0x4f, 0x54, 0x54, 0x4f]);
		expect(Array.from(decodedOtf!)).toEqual(Array.from(otfPlain));

		const decodedTtfFallback = deobfuscateOdttfFont(odttfForward, `ppt/fonts/${guid2}.odttf`);
		expect(decodedTtfFallback).not.toBeNull();
		expect(Array.from(decodedTtfFallback!.subarray(0, 4))).toEqual([0x00, 0x01, 0x00, 0x00]);
		expect(Array.from(decodedTtfFallback!)).toEqual(Array.from(ttfPlain));

		// Reject short, non-GUID, and garbage payloads cleanly
		expect(deobfuscateOdttfFont(new Uint8Array(16), "ppt/fonts/{B01815A0-9266-411F-9883-064415A615D3}.odttf")).toBeNull();
		expect(deobfuscateOdttfFont(odttfReversed, "ppt/fonts/not-a-guid.odttf")).toBeNull();
		expect(
			deobfuscateOdttfFont(new Uint8Array(64).fill(0xaa), "ppt/fonts/{B01815A0-9266-411F-9883-064415A615D3}.odttf")
		).toBeNull();

		// End-to-end PPTX extraction via <p:embeddedFontLst> + FontFace registration
		const entries = unzipSync(
			buildSyntheticPptx([{ title: "Embedded Fonts", bodyShapesXml: buildSimpleBodyShapeXml("Custom font text") }])
		);
		const presXml = new TextDecoder().decode(entries["ppt/presentation.xml"]);
		entries["ppt/presentation.xml"] = utf8Encoder.encode(
			presXml.replace(
				"</p:presentation>",
				`  <p:embeddedFontLst>
    <p:embeddedFont>
      <p:font typeface="Acme Sans"/>
      <p:regular r:id="rIdFontOdttf"/>
      <p:bold r:id="rIdFontOtf"/>
      <p:italic r:id="rIdFontTtf"/>
    </p:embeddedFont>
    <p:embeddedFont>
      <p:font typeface="Malformed Font"/>
      <p:regular r:id="rIdFontBadTtf"/>
      <p:bold r:id="rIdFontBadOdttf"/>
    </p:embeddedFont>
  </p:embeddedFontLst>
</p:presentation>`
			)
		);
		const presRelsXml = new TextDecoder().decode(entries["ppt/_rels/presentation.xml.rels"]);
		entries["ppt/_rels/presentation.xml.rels"] = utf8Encoder.encode(
			presRelsXml.replace(
				"</Relationships>",
				`  <Relationship Id="rIdFontOdttf" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/%7BB01815A0-9266-411F-9883-064415A615D3%7D.odttf"/>
  <Relationship Id="rIdFontOtf" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/AcmeSans-Bold.otf"/>
  <Relationship Id="rIdFontTtf" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/AcmeSans-Italic.ttf"/>
  <Relationship Id="rIdFontBadTtf" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/corrupt.ttf"/>
  <Relationship Id="rIdFontBadOdttf" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/{11111111-2222-3333-4444-555555555555}.odttf"/>
</Relationships>`
			)
		);
		entries["ppt/fonts/{B01815A0-9266-411F-9883-064415A615D3}.odttf"] = odttfReversed;
		entries["ppt/fonts/AcmeSans-Bold.otf"] = otfPlain;
		entries["ppt/fonts/AcmeSans-Italic.ttf"] = ttfPlain;
		entries["ppt/fonts/corrupt.ttf"] = utf8Encoder.encode("NOT_A_REAL_FONT_PAYLOAD_AT_ALL");
		entries["ppt/fonts/{11111111-2222-3333-4444-555555555555}.odttf"] = new Uint8Array(64).fill(0x55);

		const registeredFaces: Array<{ family: string; source: unknown; descriptors?: FontFaceDescriptors }> = [];
		const fakeFontSet = new Set<unknown>();
		const origFontFace = globalThis.FontFace;
		const origDocumentFonts = Object.getOwnPropertyDescriptor(document, "fonts");
		class MockFontFace {
			readonly family: string;
			readonly source: unknown;
			readonly descriptors?: FontFaceDescriptors;
			constructor(family: string, source: unknown, descriptors?: FontFaceDescriptors) {
				this.family = family;
				this.source = source;
				this.descriptors = descriptors;
				registeredFaces.push({ family, source, descriptors });
			}
			load(): Promise<this> {
				return Promise.resolve(this);
			}
		}
		Object.defineProperty(globalThis, "FontFace", { value: MockFontFace, configurable: true, writable: true });
		Object.defineProperty(document, "fonts", { value: fakeFontSet, configurable: true });

		try {
			const deck = await loadPptxDeck(zipSync(entries), { extension: "pptx" });
			try {
				expect(deck.embeddedFontFaces?.length).toBe(3);
				expect(deck.embeddedFontFaces?.map((f) => `${f.family}:${f.descriptors?.weight}:${f.descriptors?.style}`)).toEqual([
					"Acme Sans:400:normal",
					"Acme Sans:700:normal",
					"Acme Sans:400:italic",
				]);
				const firstBytes = deck.embeddedFontFaces?.[0]?.source as Uint8Array;
				const thirdBytes = deck.embeddedFontFaces?.[2]?.source as Uint8Array;
				expect(Array.from(firstBytes.subarray(0, 4))).toEqual([0x4f, 0x54, 0x54, 0x4f]);
				expect(Array.from(thirdBytes.subarray(0, 4))).toEqual([0x00, 0x01, 0x00, 0x00]);

				const rendered = deck.renderSlideElement(0, document);
				await rendered.ready;
				expect(registeredFaces.length).toBe(3);
				expect(fakeFontSet.size).toBe(3);
				rendered.dispose();
				expect(fakeFontSet.size).toBe(0);
			} finally {
				deck.disposeDeck();
			}
		} finally {
			if (origFontFace === undefined) {
				Reflect.deleteProperty(globalThis, "FontFace");
			} else {
				Object.defineProperty(globalThis, "FontFace", { value: origFontFace, configurable: true, writable: true });
			}
			if (origDocumentFonts) {
				Object.defineProperty(document, "fonts", origDocumentFonts);
			} else {
				Reflect.deleteProperty(document, "fonts");
			}
		}
	});

	it("routes styled OMML (<m:scr>, <m:sty b|bi>) and hidden-limit <m:nary> to MathJax hydration while keeping plain <m:f> native", async () => {
		const styledMathShapeXml = `
      <p:sp xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">
        <p:nvSpPr>
          <p:cNvPr id="9" name="Styled Math Box"/>
          <p:cNvSpPr txBox="1"/>
          <p:nvPr/>
        </p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="457200" y="1600200"/><a:ext cx="8229600" cy="2400000"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </p:spPr>
        <p:txBody>
          <a:bodyPr wrap="square"/>
          <a:lstStyle/>
          <a:p>
            <a14:m>
              <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
                <m:r>
                  <m:rPr><m:scr m:val="double-struck"/></m:rPr>
                  <m:t>R</m:t>
                </m:r>
              </m:oMath>
            </a14:m>
          </a:p>
          <a:p>
            <a14:m>
              <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
                <m:r>
                  <m:rPr><m:sty m:val="b"/></m:rPr>
                  <m:t>v</m:t>
                </m:r>
              </m:oMath>
            </a14:m>
          </a:p>
          <a:p>
            <a14:m>
              <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
                <m:nary>
                  <m:naryPr>
                    <m:chr m:val="\u2211"/>
                    <m:subHide m:val="1"/>
                  </m:naryPr>
                  <m:sub><m:r><m:t>i=0</m:t></m:r></m:sub>
                  <m:sup><m:r><m:t>n</m:t></m:r></m:sup>
                  <m:e><m:r><m:t>a</m:t></m:r></m:e>
                </m:nary>
              </m:oMath>
            </a14:m>
          </a:p>
          <a:p>
            <a14:m>
              <m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
                <m:f>
                  <m:num><m:r><m:t>x+1</m:t></m:r></m:num>
                  <m:den><m:r><m:t>y</m:t></m:r></m:den>
                </m:f>
              </m:oMath>
            </a14:m>
          </a:p>
        </p:txBody>
      </p:sp>`;

		const slideXml = buildSlideXml({ title: "Styled OMML", bodyShapesXml: styledMathShapeXml });
		const patched = patchUnsupportedPptxMathInSlideXml(slideXml);
		expect(patched.changed).toBe(true);
		expect(patched.placeholders.size).toBe(3);
		expect(patched.xml).toContain("<m:f>");

		const deckBytes = buildSyntheticPptx([{ title: "Styled OMML", bodyShapesXml: styledMathShapeXml }]);
		const session = await pptFormatAdapter.render(makePptContext(hostEl, deckBytes));
		try {
			const slideCanvas = hostEl.querySelector<HTMLElement>(".ne-ppt-slide-canvas");
			expect(slideCanvas).not.toBeNull();

			const widgets = Array.from(slideCanvas?.querySelectorAll<HTMLElement>(".ne-math-widget") ?? []);
			expect(widgets.length).toBe(3);
			const latexList = widgets.map((el) => el.getAttribute("data-latex") ?? "");
			expect(latexList).toContain("\\mathbb{R}");
			expect(latexList).toContain("\\mathbf{v}");
			expect(latexList.some((tex) => tex.includes("\\sum^{n}") && !tex.includes("i=0"))).toBe(true);

			// Plain <m:f> remains native MathML
			const nativeMath = Array.from(slideCanvas?.querySelectorAll("math") ?? []);
			expect(nativeMath.length).toBe(1);
			expect(nativeMath[0]?.textContent).toContain("x+1");
			expect(nativeMath[0]?.textContent).toContain("y");
		} finally {
			session.destroy();
		}
	});

	it("deduplicates shared PPTX deck loads across simultaneous embeds and keeps the deck alive until all leases release", async () => {
		const deckBytes = buildSyntheticPptx([
			{ title: "Shared Slide One", bodyShapesXml: buildSimpleBodyShapeXml("First slide shared body") },
			{ title: "Shared Slide Two", bodyShapesXml: buildSimpleBodyShapeXml("Second slide shared body") },
			{ title: "Shared Slide Three", bodyShapesXml: buildSimpleBodyShapeXml("Third slide shared body") },
		]);

		const disposeSpies: Array<ReturnType<typeof vi.fn>> = [];
		const origLoadPptxDeck = pptxLoader.loadPptxDeck;
		const loadSpy = vi.spyOn(pptxLoader, "loadPptxDeck").mockImplementation(async (input, options) => {
			const deck = await origLoadPptxDeck(input, options);
			const origDispose = deck.disposeDeck;
			const spy = vi.fn(() => origDispose());
			deck.disposeDeck = spy;
			disposeSpies.push(spy);
			return deck;
		});

		const host1 = document.createElement("div");
		const host2 = document.createElement("div");
		const hostRange = document.createElement("div");
		document.body.append(host1, host2, hostRange);

		try {
			const [embed1, embed2] = await Promise.all([
				pptFormatAdapter.renderEmbed({
					...makePptContext(host1, deckBytes, { filePath: "slides/shared-cache.pptx" }),
					target: parseEmbedSubpath("#slide=1", "ppt"),
				}),
				pptFormatAdapter.renderEmbed({
					...makePptContext(host2, deckBytes, { filePath: "slides/shared-cache.pptx" }),
					target: parseEmbedSubpath("#slide=2", "ppt"),
				}),
			]);

			expect(loadSpy).toHaveBeenCalledTimes(1);
			expect(disposeSpies.length).toBe(1);
			expect(host1.textContent).toContain("First slide shared body");
			expect(host2.textContent).toContain("Second slide shared body");

			// Destroying embed 1 MUST NOT dispose the shared deck while embed 2 is active
			embed1.destroy();
			expect(disposeSpies[0]).not.toHaveBeenCalled();

			// Embed 2 and a newly acquired range embed still share the same deck and navigate cleanly
			expect(embed2.navigateTo({ kind: "slide", slide: 2 })).toBe(true);
			expect(host2.textContent).toContain("Second slide shared body");

			const rangeEmbed = await pptFormatAdapter.renderEmbed({
				...makePptContext(hostRange, deckBytes, { filePath: "slides/shared-cache.pptx" }),
				target: parseEmbedSubpath("#slide=1-3", "ppt"),
			});
			expect(loadSpy).toHaveBeenCalledTimes(1);
			expect(rangeEmbed.navigateTo({ kind: "slide", slide: 3 })).toBe(true);
			expect(hostRange.textContent).toContain("Third slide shared body");

			// Destroying remaining refs leaves deck idle until cache clear/eviction disposes it once
			embed2.destroy();
			rangeEmbed.destroy();
			expect(disposeSpies[0]).not.toHaveBeenCalled();

			clearAllSharedDocumentCaches();
			expect(disposeSpies[0]).toHaveBeenCalledTimes(1);

			// Password-provided loads bypass the cache and dispose immediately on destroy()
			const hostPwd = document.createElement("div");
			document.body.appendChild(hostPwd);
			try {
				const pwdSession = await pptFormatAdapter.renderEmbed({
					...makePptContext(hostPwd, deckBytes, {
						filePath: "slides/shared-cache.pptx",
						password: "secret",
					}),
					target: parseEmbedSubpath("#slide=1", "ppt"),
				});
				expect(loadSpy).toHaveBeenCalledTimes(2);
				expect(disposeSpies.length).toBe(2);
				pwdSession.destroy();
				expect(disposeSpies[1]).toHaveBeenCalledTimes(1);
			} finally {
				hostPwd.remove();
			}
		} finally {
			host1.remove();
			host2.remove();
			hostRange.remove();
		}
	});

	it("defers off-active thumbnail hydration and lazy TIFF transcoding until rAF drain/flush and cancels pending rAF on destroy", async () => {
		const rgba = new Uint8Array([
			255, 0, 0, 255, 0, 255, 0, 255,
			0, 0, 255, 255, 255, 255, 0, 255,
		]);
		const tiffBytes = new Uint8Array(UTIF.encodeImage(rgba, 2, 2));
		const picXml = `
      <p:pic>
        <p:nvPicPr>
          <p:cNvPr id="20" name="Slide 2 TIFF"/>
          <p:cNvPicPr/>
          <p:nvPr/>
        </p:nvPicPr>
        <p:blipFill>
          <a:blip r:embed="rIdImg2"/>
          <a:stretch><a:fillRect/></a:stretch>
        </p:blipFill>
        <p:spPr>
          <a:xfrm><a:off x="457200" y="1600200"/><a:ext cx="2286000" cy="1524000"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        </p:spPr>
      </p:pic>`;

		const entries = unzipSync(
			buildSyntheticPptx([
				{ title: "Intro Slide", bodyShapesXml: buildSimpleBodyShapeXml("Slide one plain text") },
				{ title: "TIFF Slide", bodyShapesXml: picXml },
				{ title: "Summary Slide", bodyShapesXml: buildSimpleBodyShapeXml("Slide three plain text") },
			])
		);
		entries["ppt/media/image2.tif"] = tiffBytes;
		entries["ppt/slides/_rels/slide2.xml.rels"] = utf8Encoder.encode(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdLayout" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rIdImg2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image2.tif"/>
</Relationships>`);
		const deckBytes = zipSync(entries);

		const createdBlobs: Blob[] = [];
		const origCreateObjectURLDesc = Object.getOwnPropertyDescriptor(URL, "createObjectURL");
		const origRevokeObjectURLDesc = Object.getOwnPropertyDescriptor(URL, "revokeObjectURL");
		let blobSeq = 0;
		Object.defineProperty(URL, "createObjectURL", {
			value: vi.fn((obj: Blob | MediaSource) => {
				if (obj instanceof Blob) createdBlobs.push(obj);
				blobSeq += 1;
				return `blob:deferred-${blobSeq}`;
			}),
			configurable: true,
			writable: true,
		});
		Object.defineProperty(URL, "revokeObjectURL", {
			value: vi.fn(),
			configurable: true,
			writable: true,
		});

		const rafCallbacks = new Map<number, FrameRequestCallback>();
		let rafSeq = 0;
		const rafSpy = vi.spyOn(window, "requestAnimationFrame").mockImplementation((cb: FrameRequestCallback) => {
			rafSeq += 1;
			rafCallbacks.set(rafSeq, cb);
			return rafSeq;
		});
		const cancelRafSpy = vi.spyOn(window, "cancelAnimationFrame").mockImplementation((id: number) => {
			rafCallbacks.delete(id);
		});

		const capturedDecks: LoadedPptDeck[] = [];
		const origLoadPptxDeck = pptxLoader.loadPptxDeck;
		vi.spyOn(pptxLoader, "loadPptxDeck").mockImplementation(async (input, options) => {
			const deck = await origLoadPptxDeck(input, options);
			capturedDecks.push(deck);
			return deck;
		});

		try {
			const session = (await pptFormatAdapter.render(
				makePptContext(hostEl, deckBytes, { filePath: "slides/deferred-tiff.pptx" })
			)) as PptRenderSession;

			// Allow microtasks from Slide 1 render to settle
			await new Promise((resolve) => setTimeout(resolve, 0));

			// All 3 thumbnail shells mount immediately, active Slide 1 thumbnail hydrates immediately,
			// but off-active Slide 2 & Slide 3 thumbnails remain unhydrated and Slide 2's TIFF is NOT transcoded!
			expect(hostEl.querySelectorAll(".ne-ppt-thumb-item").length).toBe(3);
			expect(hostEl.querySelector('.ne-ppt-thumb-item[data-slide-index="0"] .ne-ppt-thumb-canvas')).not.toBeNull();
			expect(hostEl.querySelector('.ne-ppt-thumb-item[data-slide-index="1"] .ne-ppt-thumb-canvas')).toBeNull();
			expect(hostEl.querySelector('.ne-ppt-thumb-item[data-slide-index="2"] .ne-ppt-thumb-canvas')).toBeNull();
			expect(capturedDecks[0]?.mediaResolver?.loadedCount).toBe(0);
			expect(createdBlobs.length).toBe(0);
			expect(rafSpy).toHaveBeenCalled();

			// Flushing pending thumbnails hydrates Slide 2 & Slide 3 and triggers Slide 2's lazy TIFF transcode
			session.flushPendingThumbnails();
			await new Promise((resolve) => setTimeout(resolve, 0));

			expect(hostEl.querySelector('.ne-ppt-thumb-item[data-slide-index="1"] .ne-ppt-thumb-canvas')).not.toBeNull();
			expect(hostEl.querySelector('.ne-ppt-thumb-item[data-slide-index="2"] .ne-ppt-thumb-canvas')).not.toBeNull();
			expect(capturedDecks[0]?.mediaResolver?.loadedCount).toBe(1);
			expect(createdBlobs.length).toBe(1);
			expect(createdBlobs[0]?.type).toBe("image/png");
			session.destroy();

			// rAF drain also hydrates off-active thumbnails asynchronously when scheduled frames run
			const hostRaf = document.createElement("div");
			document.body.appendChild(hostRaf);
			try {
				rafCallbacks.clear();
				const sessionRaf = (await pptFormatAdapter.render(
					makePptContext(hostRaf, deckBytes, { filePath: "slides/deferred-tiff-raf.pptx" })
				)) as PptRenderSession;

				expect(capturedDecks[1]?.mediaResolver?.loadedCount).toBe(0);
				expect(hostRaf.querySelector('.ne-ppt-thumb-item[data-slide-index="1"] .ne-ppt-thumb-canvas')).toBeNull();
				for (const [id, cb] of Array.from(rafCallbacks.entries())) {
					rafCallbacks.delete(id);
					cb(16);
				}
				await new Promise((resolve) => setTimeout(resolve, 0));
				expect(hostRaf.querySelector('.ne-ppt-thumb-item[data-slide-index="1"] .ne-ppt-thumb-canvas')).not.toBeNull();
				expect(hostRaf.querySelector('.ne-ppt-thumb-item[data-slide-index="2"] .ne-ppt-thumb-canvas')).not.toBeNull();
				expect(capturedDecks[1]?.mediaResolver?.loadedCount).toBe(1);
				sessionRaf.destroy();
			} finally {
				hostRaf.remove();
			}

			// Destroying a session before pending rAF drains cancels the animation frame cleanly
			const host2 = document.createElement("div");
			document.body.appendChild(host2);
			try {
				rafCallbacks.clear();
				cancelRafSpy.mockClear();
				const session2 = (await pptFormatAdapter.render(
					makePptContext(host2, deckBytes, { filePath: "slides/deferred-tiff-cancel.pptx" })
				)) as PptRenderSession;

				const pendingBeforeDestroy = rafCallbacks.size;
				const thumb2Shell = host2.querySelector('.ne-ppt-thumb-item[data-slide-index="1"]');
				expect(pendingBeforeDestroy).toBeGreaterThan(0);
				expect(thumb2Shell).not.toBeNull();
				expect(thumb2Shell?.querySelector(".ne-ppt-thumb-canvas")).toBeNull();
				expect(capturedDecks[2]?.mediaResolver?.loadedCount).toBe(0);

				session2.destroy();
				expect(cancelRafSpy).toHaveBeenCalledTimes(1);
				expect(rafCallbacks.size).toBe(pendingBeforeDestroy - 1);
				for (const [id, cb] of Array.from(rafCallbacks.entries())) {
					rafCallbacks.delete(id);
					cb(16);
				}
				await new Promise((resolve) => setTimeout(resolve, 0));
				expect(thumb2Shell?.querySelector(".ne-ppt-thumb-canvas")).toBeNull();
				expect(capturedDecks[2]?.mediaResolver?.loadedCount).toBe(0);
			} finally {
				host2.remove();
			}
		} finally {
			if (origCreateObjectURLDesc) {
				Object.defineProperty(URL, "createObjectURL", origCreateObjectURLDesc);
			} else {
				Reflect.deleteProperty(URL, "createObjectURL");
			}
			if (origRevokeObjectURLDesc) {
				Object.defineProperty(URL, "revokeObjectURL", origRevokeObjectURLDesc);
			} else {
				Reflect.deleteProperty(URL, "revokeObjectURL");
			}
		}
	});

	it("zooms via Ctrl+Wheel and Meta+Wheel, ignores plain wheel scroll, clamps bounds, and cleans up on destroy", async () => {
		const deckBytes = buildSyntheticPptx([
			{ title: "Zoom Slide", bodyShapesXml: buildSimpleBodyShapeXml("Zoomable slide body") },
		]);
		vi.spyOn(Element.prototype, "clientWidth", "get").mockReturnValue(1200);
		vi.spyOn(Element.prototype, "clientHeight", "get").mockReturnValue(900);

		const session = (await pptFormatAdapter.render(
			makePptContext(hostEl, deckBytes, { filePath: "slides/zoom.pptx" })
		)) as PptRenderSession;

		const viewport = hostEl.querySelector<HTMLElement>(".ne-ppt-slide-viewport")!;
		const frame = hostEl.querySelector<HTMLElement>(".ne-ppt-slide-frame")!;
		expect(Number(frame.style.getPropertyValue("--ne-ppt-effective-scale"))).toBeCloseTo(1, 4);

		// Normal wheel scroll without Ctrl/Meta is ignored
		const plainWheel = new WheelEvent("wheel", { deltaY: -120, cancelable: true, bubbles: true });
		viewport.dispatchEvent(plainWheel);
		expect(plainWheel.defaultPrevented).toBe(false);
		expect(Number(frame.style.getPropertyValue("--ne-ppt-effective-scale"))).toBeCloseTo(1, 4);

		// Ctrl+Wheel up zooms in by +0.1
		const ctrlZoomIn = new WheelEvent("wheel", { deltaY: -120, ctrlKey: true, cancelable: true, bubbles: true });
		viewport.dispatchEvent(ctrlZoomIn);
		expect(ctrlZoomIn.defaultPrevented).toBe(true);
		expect(Number(frame.style.getPropertyValue("--ne-ppt-effective-scale"))).toBeCloseTo(1.1, 4);

		// Meta+Wheel down zooms out by -0.1
		const metaZoomOut = new WheelEvent("wheel", { deltaY: 120, metaKey: true, cancelable: true, bubbles: true });
		viewport.dispatchEvent(metaZoomOut);
		expect(metaZoomOut.defaultPrevented).toBe(true);
		expect(Number(frame.style.getPropertyValue("--ne-ppt-effective-scale"))).toBeCloseTo(1, 4);

		// Clamps cleanly to [0.5, 3.0]
		for (let i = 0; i < 10; i += 1) {
			viewport.dispatchEvent(new WheelEvent("wheel", { deltaY: 120, ctrlKey: true, cancelable: true }));
		}
		expect(Number(frame.style.getPropertyValue("--ne-ppt-effective-scale"))).toBeCloseTo(0.5, 4);

		for (let i = 0; i < 30; i += 1) {
			viewport.dispatchEvent(new WheelEvent("wheel", { deltaY: -120, ctrlKey: true, cancelable: true }));
		}
		expect(Number(frame.style.getPropertyValue("--ne-ppt-effective-scale"))).toBeCloseTo(3, 4);

		// After destroy(), wheel listener is removed cleanly
		session.destroy();
		const afterDestroyWheel = new WheelEvent("wheel", { deltaY: -120, ctrlKey: true, cancelable: true });
		viewport.dispatchEvent(afterDestroyWheel);
		expect(afterDestroyWheel.defaultPrevented).toBe(false);
	});

	it("honors initialPptRailVisible/initialPptEquationsBarVisible and fires toggle persistence callbacks", async () => {
		const deckBytes = buildSyntheticPptx([
			{ title: "Math Slide", bodyShapesXml: buildIssue76EquationShapeXml() },
			{ title: "Second Slide", bodyShapesXml: buildSimpleBodyShapeXml("Second slide body") },
		]);

		const onPptRailToggle = vi.fn();
		const onPptEquationsBarToggle = vi.fn();

		const session = (await pptFormatAdapter.render(
			makePptContext(hostEl, deckBytes, {
				filePath: "slides/ui-prefs.pptx",
				initialPptRailVisible: false,
				initialPptEquationsBarVisible: false,
				onPptRailToggle,
				onPptEquationsBarToggle,
			})
		)) as PptRenderSession;

		const railEl = hostEl.querySelector<HTMLElement>(".ne-ppt-rail")!;
		const railToggleBtn = hostEl.querySelector<HTMLButtonElement>(".ne-ppt-rail-toggle-btn")!;
		const eqBarEl = hostEl.querySelector<HTMLElement>(".ne-ppt-equations-bar")!;
		const eqToggleBtn = hostEl.querySelector<HTMLButtonElement>(".ne-ppt-equations-toggle-btn")!;

		// Initial hidden state is applied without rendering thumbnails or firing toggle callbacks
		expect(session.isThumbnailsRailVisible()).toBe(false);
		expect(session.isEquationsBarVisible()).toBe(false);
		expect(railEl.classList.contains("ne-ppt-hidden")).toBe(true);
		expect(railToggleBtn.getAttribute("aria-pressed")).toBe("false");
		expect(railToggleBtn.classList.contains("is-active")).toBe(false);
		expect(hostEl.querySelectorAll(".ne-ppt-thumb-item").length).toBe(0);

		expect(eqBarEl.classList.contains("ne-ppt-hidden")).toBe(true);
		expect(eqToggleBtn.getAttribute("aria-pressed")).toBe("false");
		expect(eqToggleBtn.classList.contains("is-active")).toBe(false);
		expect(onPptRailToggle).not.toHaveBeenCalled();
		expect(onPptEquationsBarToggle).not.toHaveBeenCalled();

		// Toggling rail on mounts thumbnails and notifies callback
		railToggleBtn.click();
		expect(session.isThumbnailsRailVisible()).toBe(true);
		expect(railEl.classList.contains("ne-ppt-hidden")).toBe(false);
		expect(railToggleBtn.getAttribute("aria-pressed")).toBe("true");
		expect(hostEl.querySelectorAll(".ne-ppt-thumb-item").length).toBe(2);
		expect(onPptRailToggle).toHaveBeenCalledWith(true);

		// Toggling rail off hides it and notifies callback
		railToggleBtn.click();
		expect(session.isThumbnailsRailVisible()).toBe(false);
		expect(railEl.classList.contains("ne-ppt-hidden")).toBe(true);
		expect(onPptRailToggle).toHaveBeenLastCalledWith(false);

		// Toggling equations bar on displays Slide 1's equations and notifies callback
		eqToggleBtn.click();
		expect(session.isEquationsBarVisible()).toBe(true);
		expect(eqBarEl.classList.contains("ne-ppt-hidden")).toBe(false);
		expect(eqToggleBtn.getAttribute("aria-pressed")).toBe("true");
		expect(hostEl.querySelectorAll(".ne-ppt-equation-chip").length).toBe(2);
		expect(onPptEquationsBarToggle).toHaveBeenCalledWith(true);

		eqToggleBtn.click();
		expect(session.isEquationsBarVisible()).toBe(false);
		expect(eqBarEl.classList.contains("ne-ppt-hidden")).toBe(true);
		expect(onPptEquationsBarToggle).toHaveBeenLastCalledWith(false);

		session.destroy();
	});

	it("buildSlidePngSvg inlines shared blob images and CSS backgrounds completely offline without mutating the live slide", async () => {
		// 1. Offline safe-media blob registry path (zero fetch, lossless original bytes)
		const origCreate = Object.getOwnPropertyDescriptor(URL, "createObjectURL");
		const origRevoke = Object.getOwnPropertyDescriptor(URL, "revokeObjectURL");
		const tracked: string[] = [];
		Object.defineProperty(URL, "createObjectURL", {
			value: vi.fn(() => "blob:neoffice-offline-media-1"),
			configurable: true,
			writable: true,
		});
		Object.defineProperty(URL, "revokeObjectURL", {
			value: vi.fn(),
			configurable: true,
			writable: true,
		});
		try {
			const blobUrl = createSafeMediaUrl(new Uint8Array([1, 2, 3]), "image/png", tracked);
			expect(blobUrl).toBe("blob:neoffice-offline-media-1");

			const slide = createEl("div");
			const img = createEl("img");
			img.setAttribute("src", blobUrl);
			slide.appendChild(img);
			slide.setAttribute("style", `background-image: url("${blobUrl}")`);

			const svg = await buildSlidePngSvg(slide, 960, 540);
			expect(svg.split("data:image/png;base64,AQID")).toHaveLength(3);
			expect(svg).not.toContain(blobUrl);
			// Live slide stays untouched
			expect(img.getAttribute("src")).toBe(blobUrl);
			expect(slide.getAttribute("style")).toContain(blobUrl);
			revokeBlobUrls(tracked);
		} finally {
			if (origCreate) Object.defineProperty(URL, "createObjectURL", origCreate);
			if (origRevoke) Object.defineProperty(URL, "revokeObjectURL", origRevoke);
		}

		// 2. Deduplicated resolver fallback path (covers external renderer blob URLs without fetch)
		const slide2 = createEl("div");
		const img2 = createEl("img");
		img2.setAttribute("src", "blob:renderer-shared-img");
		slide2.appendChild(img2);
		slide2.setAttribute("style", 'background-image: url("blob:renderer-shared-img")');
		const resolver = vi.fn(async () => "data:image/png;base64,AAAA");
		const svg2 = await buildSlidePngSvg(slide2, 960, 540, resolver);
		expect(resolver).toHaveBeenCalledTimes(1);
		expect(resolver).toHaveBeenCalledWith("blob:renderer-shared-img");
		expect(svg2.split("data:image/png;base64,AAAA")).toHaveLength(3);
		expect(svg2).not.toContain("blob:renderer-shared-img");
	});

	it("buildSlideForeignObjectSvg serializes HTML slides and legacy SVG slides into well-formed SVG while stripping scripts and event attributes", () => {
		const htmlSlide = createEl("div", { cls: "ne-ppt-slide-canvas" });
		const heading = createEl("h1", { text: "Physics & optics" });
		const para = createEl("p", {
			text: "First line",
			attr: { onclick: "alert('xss')", "data-safe": "yes" },
		});
		para.appendChild(createEl("br"));
		para.appendChild(document.createTextNode("Second line"));
		const link = createEl("a", {
			text: "Unsafe link",
			attr: { href: "  JaVaScRiPt:alert(1)", onmouseover: "steal()" },
		});
		const scriptEl = createEl("script");
		scriptEl.appendChild(document.createTextNode("window.__xss = 1;"));
		htmlSlide.append(heading, para, link, scriptEl);

		const htmlSvgMarkup = buildSlideForeignObjectSvg(htmlSlide, 960, 540);
		// Original DOM is untouched (pure helper)
		expect(htmlSlide.querySelector("script")).not.toBeNull();
		expect(para.getAttribute("onclick")).toBe("alert('xss')");

		expect(htmlSvgMarkup).toContain('<foreignObject width="960" height="540">');
		expect(htmlSvgMarkup).toContain('xmlns="http://www.w3.org/1999/xhtml"');

		const parsedHtmlSvg = new DOMParser().parseFromString(htmlSvgMarkup, "image/svg+xml");
		expect(parsedHtmlSvg.querySelector("parsererror")).toBeNull();
		expect(parsedHtmlSvg.documentElement.localName).toBe("svg");
		expect(parsedHtmlSvg.documentElement.getAttribute("width")).toBe("960");
		expect(parsedHtmlSvg.documentElement.getAttribute("height")).toBe("540");
		expect(parsedHtmlSvg.querySelector("foreignObject")?.getAttribute("width")).toBe("960");
		expect(parsedHtmlSvg.querySelector("foreignObject")?.getAttribute("height")).toBe("540");
		expect(parsedHtmlSvg.documentElement.textContent).toContain("Physics & optics");
		expect(parsedHtmlSvg.documentElement.textContent).toContain("Second line");
		expect(parsedHtmlSvg.querySelector("script")).toBeNull();
		expect(parsedHtmlSvg.querySelector("[onclick]")).toBeNull();
		expect(parsedHtmlSvg.querySelector("[onmouseover]")).toBeNull();
		expect(parsedHtmlSvg.querySelector("a")?.getAttribute("href")).toBeNull();
		expect(parsedHtmlSvg.querySelector("p")?.getAttribute("data-safe")).toBe("yes");

		// Legacy single .ne-ppt-legacy-svg slide serializes <svg> directly without <foreignObject>
		const legacyHost = createEl("div", { cls: "ne-ppt-legacy-svg-host" });
		const parsedRawLegacy = new DOMParser().parseFromString(
			'<svg xmlns="http://www.w3.org/2000/svg" class="ne-ppt-legacy-svg" viewBox="0 0 720 540" onload="evil()"><script>bad()</script><rect width="100" height="50" onclick="nope()" /><text x="10" y="25">Legacy Slide Text</text></svg>',
			"image/svg+xml"
		);
		legacyHost.appendChild(document.importNode(parsedRawLegacy.documentElement, true));

		const legacySvgMarkup = buildSlideForeignObjectSvg(legacyHost, 720, 540);
		expect(legacySvgMarkup).not.toContain("<foreignObject");
		const parsedLegacySvg = new DOMParser().parseFromString(legacySvgMarkup, "image/svg+xml");
		expect(parsedLegacySvg.querySelector("parsererror")).toBeNull();
		expect(parsedLegacySvg.documentElement.localName).toBe("svg");
		expect(parsedLegacySvg.documentElement.getAttribute("xmlns")).toBe("http://www.w3.org/2000/svg");
		expect(parsedLegacySvg.documentElement.getAttribute("width")).toBe("720");
		expect(parsedLegacySvg.documentElement.getAttribute("height")).toBe("540");
		expect(parsedLegacySvg.documentElement.getAttribute("viewBox")).toBe("0 0 720 540");
		expect(parsedLegacySvg.documentElement.getAttribute("onload")).toBeNull();
		expect(parsedLegacySvg.querySelector("script")).toBeNull();
		expect(parsedLegacySvg.querySelector("rect")?.getAttribute("onclick")).toBeNull();
		expect(parsedLegacySvg.documentElement.textContent).toContain("Legacy Slide Text");
	});

	it("Copy PNG button appears only in full viewer mode, degrades cleanly in jsdom, and exports capped PNG to clipboard", async () => {
		const deckBytes = buildSyntheticPptx([
			{ title: "Export Slide", bodyShapesXml: buildSimpleBodyShapeXml("Slide ready for PNG export.") },
			{ title: "Second Slide", bodyShapesXml: buildSimpleBodyShapeXml("Another slide.") },
		]);

		const session = (await pptFormatAdapter.render(
			makePptContext(hostEl, deckBytes, { filePath: "slides/copy-png.pptx" })
		)) as PptRenderSession;

		const copyPngBtn = hostEl.querySelector<HTMLButtonElement>(".ne-ppt-nav-bar .ne-ppt-copy-png-btn");
		expect(copyPngBtn).not.toBeNull();
		expect(copyPngBtn?.textContent).toBe("Copy PNG");

		// Clicking in default jsdom (without navigator.clipboard.write / ClipboardItem) must not throw
		expect(() => copyPngBtn?.click()).not.toThrow();
		await new Promise((resolve) => setTimeout(resolve, 0));

		// Full PNG export pipeline verification with mocked canvas, Image, ClipboardItem, and clipboard.write
		const clipboardWrite = vi.fn().mockResolvedValue(undefined);
		const drawImage = vi.fn();
		const fillRect = vi.fn();
		const createdItems: Array<Record<string, Blob>> = [];
		const pngBlob = new Blob([new Uint8Array([137, 80, 78, 71])], { type: "image/png" });
		let capturedWidth = 0;
		let capturedHeight = 0;

		const origClipboardItem = (globalThis as unknown as { ClipboardItem?: unknown }).ClipboardItem;
		const origImage = globalThis.Image;
		const origDprDesc = Object.getOwnPropertyDescriptor(window, "devicePixelRatio");
		const origCreateObjectURLDesc = Object.getOwnPropertyDescriptor(URL, "createObjectURL");
		const origRevokeObjectURLDesc = Object.getOwnPropertyDescriptor(URL, "revokeObjectURL");

		class MockClipboardItem {
			readonly items: Record<string, Blob>;
			constructor(items: Record<string, Blob>) {
				this.items = items;
				createdItems.push(items);
			}
		}

		class MockImage {
			onload: (() => void) | null = null;
			onerror: (() => void) | null = null;
			private _src = "";
			get src(): string {
				return this._src;
			}
			set src(value: string) {
				this._src = value;
				queueMicrotask(() => this.onload?.());
			}
		}

		const revokeSpy = vi.fn();
		Object.defineProperty(navigator, "clipboard", {
			value: { writeText: clipboardWriteText, write: clipboardWrite },
			configurable: true,
		});
		Object.defineProperty(globalThis, "ClipboardItem", {
			value: MockClipboardItem,
			configurable: true,
			writable: true,
		});
		Object.defineProperty(globalThis, "Image", {
			value: MockImage,
			configurable: true,
			writable: true,
		});
		Object.defineProperty(window, "devicePixelRatio", {
			value: 3,
			configurable: true,
		});
		Object.defineProperty(URL, "createObjectURL", {
			value: vi.fn(() => "blob:mock-slide-svg"),
			configurable: true,
			writable: true,
		});
		Object.defineProperty(URL, "revokeObjectURL", {
			value: revokeSpy,
			configurable: true,
			writable: true,
		});

		const getContextSpy = vi.spyOn(HTMLCanvasElement.prototype, "getContext").mockImplementation(function (this: HTMLCanvasElement) {
			capturedWidth = this.width;
			capturedHeight = this.height;
			return {
				fillStyle: "",
				fillRect,
				drawImage,
			} as unknown as CanvasRenderingContext2D;
		});
		const toBlobSpy = vi.spyOn(HTMLCanvasElement.prototype, "toBlob").mockImplementation((cb) => {
			cb(pngBlob);
		});

		try {
			copyPngBtn?.click();
			await new Promise((resolve) => setTimeout(resolve, 10));

			expect(getContextSpy).toHaveBeenCalledWith("2d");
			expect(capturedWidth).toBeLessThanOrEqual(1920);
			expect(capturedWidth).toBeGreaterThan(0);
			expect(capturedHeight).toBeGreaterThan(0);
			expect(fillRect).toHaveBeenCalledWith(0, 0, capturedWidth, capturedHeight);
			expect(drawImage).toHaveBeenCalledTimes(1);
			expect(toBlobSpy).toHaveBeenCalledWith(expect.any(Function), "image/png");
			expect(clipboardWrite).toHaveBeenCalledTimes(1);
			expect(createdItems.length).toBe(1);
			expect(createdItems[0]?.["image/png"]).toBe(pngBlob);
			expect(revokeSpy).toHaveBeenCalledWith("blob:mock-slide-svg");
		} finally {
			if (origClipboardItem === undefined) {
				Reflect.deleteProperty(globalThis, "ClipboardItem");
			} else {
				Object.defineProperty(globalThis, "ClipboardItem", {
					value: origClipboardItem,
					configurable: true,
					writable: true,
				});
			}
			Object.defineProperty(globalThis, "Image", {
				value: origImage,
				configurable: true,
				writable: true,
			});
			if (origDprDesc) {
				Object.defineProperty(window, "devicePixelRatio", origDprDesc);
			} else {
				Reflect.deleteProperty(window, "devicePixelRatio");
			}
			if (origCreateObjectURLDesc) {
				Object.defineProperty(URL, "createObjectURL", origCreateObjectURLDesc);
			} else {
				Reflect.deleteProperty(URL, "createObjectURL");
			}
			if (origRevokeObjectURLDesc) {
				Object.defineProperty(URL, "revokeObjectURL", origRevokeObjectURLDesc);
			} else {
				Reflect.deleteProperty(URL, "revokeObjectURL");
			}
		}

		session.destroy();

		// Embeds (single & range) must NOT render the Copy PNG button
		const embedHost = createEl("div");
		document.body.appendChild(embedHost);
		try {
			const rangeSession = await pptFormatAdapter.renderEmbed({
				...makePptContext(embedHost, deckBytes),
				target: parseEmbedSubpath("#slide=1-2", "ppt"),
			});
			expect(embedHost.querySelector(".ne-ppt-copy-png-btn")).toBeNull();
			rangeSession.destroy();
		} finally {
			embedHost.remove();
		}
	});

	it("toggles Fullscreen via nav button, focus bar button, and Shift+F, recalculates fit scale on fullscreenchange, and cleans up on destroy", async () => {
		const deckBytes = buildSyntheticPptx([
			{ title: "Fullscreen Slide", bodyShapesXml: buildSimpleBodyShapeXml("Presentation mode body.") },
		]);

		let viewportW = 500;
		let viewportH = 300;
		vi.spyOn(Element.prototype, "clientWidth", "get").mockImplementation(() => viewportW);
		vi.spyOn(Element.prototype, "clientHeight", "get").mockImplementation(() => viewportH);

		const addDocListenerSpy = vi.spyOn(document, "addEventListener");
		const removeDocListenerSpy = vi.spyOn(document, "removeEventListener");

		const session = (await pptFormatAdapter.render(
			makePptContext(hostEl, deckBytes, { filePath: "slides/fullscreen.pptx" })
		)) as PptRenderSession;

		const rootEl = hostEl.querySelector<HTMLElement>(".ne-ppt-root")!;
		const navFsBtn = hostEl.querySelector<HTMLButtonElement>(".ne-ppt-nav-bar .ne-ppt-fullscreen-btn")!;
		const focusFsBtn = hostEl.querySelector<HTMLButtonElement>(".ne-ppt-focus-floating-bar .ne-ppt-fullscreen-btn")!;
		const slideInput = hostEl.querySelector<HTMLInputElement>(".ne-ppt-slide-input")!;
		const frame = hostEl.querySelector<HTMLElement>(".ne-ppt-slide-frame")!;

		expect(navFsBtn).not.toBeNull();
		expect(focusFsBtn).not.toBeNull();
		expect(navFsBtn.classList.contains("is-active")).toBe(false);
		expect(focusFsBtn.classList.contains("is-active")).toBe(false);
		expect(addDocListenerSpy).toHaveBeenCalledWith("fullscreenchange", expect.any(Function));

		const origFsElementDesc = Object.getOwnPropertyDescriptor(document, "fullscreenElement");
		const origExitFsDesc = Object.getOwnPropertyDescriptor(document, "exitFullscreen");
		let mockFsEl: Element | null = null;
		Object.defineProperty(document, "fullscreenElement", {
			get: () => mockFsEl,
			configurable: true,
		});
		const requestFullscreenMock = vi.fn().mockImplementation(() => {
			mockFsEl = rootEl;
			return Promise.resolve();
		});
		const exitFullscreenMock = vi.fn().mockImplementation(() => {
			mockFsEl = null;
			return Promise.resolve();
		});
		Object.defineProperty(rootEl, "requestFullscreen", {
			value: requestFullscreenMock,
			configurable: true,
			writable: true,
		});
		Object.defineProperty(document, "exitFullscreen", {
			value: exitFullscreenMock,
			configurable: true,
			writable: true,
		});

		try {
			const initialScale = Number(frame.style.getPropertyValue("--ne-ppt-effective-scale"));

			// Shift+F inside slide input is ignored
			slideInput.dispatchEvent(new KeyboardEvent("keydown", { key: "F", shiftKey: true, bubbles: true }));
			expect(requestFullscreenMock).not.toHaveBeenCalled();

			// Clicking Fullscreen nav button enters fullscreen
			navFsBtn.click();
			await Promise.resolve();
			expect(requestFullscreenMock).toHaveBeenCalledTimes(1);

			// Fullscreen transition updates classes, button states, and recalculates fit scale
			viewportW = 1200;
			viewportH = 800;
			document.dispatchEvent(new Event("fullscreenchange"));
			expect(rootEl.classList.contains("ne-ppt-is-fullscreen")).toBe(true);
			expect(navFsBtn.classList.contains("is-active")).toBe(true);
			expect(focusFsBtn.classList.contains("is-active")).toBe(true);
			expect(navFsBtn.getAttribute("aria-pressed")).toBe("true");
			expect(focusFsBtn.getAttribute("aria-pressed")).toBe("true");
			const fsScale = Number(frame.style.getPropertyValue("--ne-ppt-effective-scale"));
			expect(fsScale).toBeGreaterThan(initialScale);

			// Clicking Fullscreen button inside focus floating bar exits fullscreen
			focusFsBtn.click();
			await Promise.resolve();
			expect(exitFullscreenMock).toHaveBeenCalledTimes(1);

			viewportW = 500;
			viewportH = 300;
			document.dispatchEvent(new Event("fullscreenchange"));
			expect(rootEl.classList.contains("ne-ppt-is-fullscreen")).toBe(false);
			expect(navFsBtn.classList.contains("is-active")).toBe(false);
			expect(focusFsBtn.classList.contains("is-active")).toBe(false);

			// Pressing Shift+F on rootEl requests fullscreen without toggling focus mode
			rootEl.dispatchEvent(new KeyboardEvent("keydown", { key: "F", shiftKey: true, bubbles: true }));
			await Promise.resolve();
			expect(requestFullscreenMock).toHaveBeenCalledTimes(2);
			expect(session.isFocusMode()).toBe(false);

			// destroy() removes the fullscreenchange listener and cleans up classes
			session.destroy();
			expect(removeDocListenerSpy).toHaveBeenCalledWith("fullscreenchange", expect.any(Function));
			expect(rootEl.classList.contains("ne-ppt-is-fullscreen")).toBe(false);

			// Subsequent fullscreenchange events do not mutate destroyed session DOM
			mockFsEl = rootEl;
			document.dispatchEvent(new Event("fullscreenchange"));
			expect(rootEl.classList.contains("ne-ppt-is-fullscreen")).toBe(false);
		} finally {
			if (origFsElementDesc) {
				Object.defineProperty(document, "fullscreenElement", origFsElementDesc);
			} else {
				Reflect.deleteProperty(document, "fullscreenElement");
			}
			if (origExitFsDesc) {
				Object.defineProperty(document, "exitFullscreen", origExitFsDesc);
			} else {
				Reflect.deleteProperty(document, "exitFullscreen");
			}
		}
	});

	it("classifyPptTouchSwipe enforces distance, horizontal ratio, elapsed time, and zoom thresholds", () => {
		// Valid left (next) and right (prev) swipes, including exact boundaries
		expect(classifyPptTouchSwipe(-80, 10, 200, 1)).toBe(1);
		expect(classifyPptTouchSwipe(80, -10, 200, 1)).toBe(-1);
		expect(classifyPptTouchSwipe(-48, 0, 600, 1.05)).toBe(1);
		expect(classifyPptTouchSwipe(48, 0, 0, 0.75)).toBe(-1);

		// Short drag (< 48px)
		expect(classifyPptTouchSwipe(-47, 0, 150, 1)).toBe(0);
		expect(classifyPptTouchSwipe(47, 0, 150, 1)).toBe(0);

		// Vertical or diagonal drag (|dx| <= |dy| * 1.5)
		expect(classifyPptTouchSwipe(-60, 40, 150, 1)).toBe(0);
		expect(classifyPptTouchSwipe(60, -40, 150, 1)).toBe(0);
		expect(classifyPptTouchSwipe(-30, 100, 150, 1)).toBe(0);
		expect(classifyPptTouchSwipe(-61, 40, 150, 1)).toBe(1);

		// Slow drag (> 600ms) or negative elapsed time
		expect(classifyPptTouchSwipe(-100, 0, 601, 1)).toBe(0);
		expect(classifyPptTouchSwipe(-100, 0, -1, 1)).toBe(0);

		// Zoomed in (> 1.05) lets user pan without changing slides
		expect(classifyPptTouchSwipe(-100, 0, 150, 1.06)).toBe(0);
		expect(classifyPptTouchSwipe(100, 0, 150, 1.5)).toBe(0);

		// Non-finite inputs fail safely
		expect(classifyPptTouchSwipe(Number.NaN, 0, 150, 1)).toBe(0);
		expect(classifyPptTouchSwipe(-100, 0, Number.POSITIVE_INFINITY, 1)).toBe(0);
	});

	it("supports touch swipe navigation, two-finger pinch-to-zoom without post-pinch swipe, and cleans up listeners on destroy", async () => {
		const deckBytes = buildSyntheticPptx([
			{ title: "Touch Slide One", bodyShapesXml: buildSimpleBodyShapeXml("First touch slide") },
			{ title: "Touch Slide Two", bodyShapesXml: buildSimpleBodyShapeXml("Second touch slide") },
			{ title: "Touch Slide Three", bodyShapesXml: buildSimpleBodyShapeXml("Third touch slide") },
		]);
		vi.spyOn(Element.prototype, "clientWidth", "get").mockReturnValue(1200);
		vi.spyOn(Element.prototype, "clientHeight", "get").mockReturnValue(900);

		const makeTouchEvent = (
			type: "touchstart" | "touchmove" | "touchend" | "touchcancel",
			touches: ReadonlyArray<{ clientX: number; clientY: number }>,
			changedTouches: ReadonlyArray<{ clientX: number; clientY: number }> = touches
		): TouchEvent => {
			const evt = new Event(type, { bubbles: true, cancelable: true }) as unknown as TouchEvent;
			Object.defineProperty(evt, "touches", { value: touches, configurable: true });
			Object.defineProperty(evt, "changedTouches", { value: changedTouches, configurable: true });
			return evt;
		};

		const session = (await pptFormatAdapter.render(
			makePptContext(hostEl, deckBytes, { filePath: "slides/touch.pptx" })
		)) as PptRenderSession;

		const viewport = hostEl.querySelector<HTMLElement>(".ne-ppt-slide-viewport")!;
		const frame = hostEl.querySelector<HTMLElement>(".ne-ppt-slide-frame")!;
		const removeSpy = vi.spyOn(viewport, "removeEventListener");

		const readScale = () => Number(frame.style.getPropertyValue("--ne-ppt-effective-scale"));
		expect(session.getCurrentSlideIndex()).toBe(0);
		expect(readScale()).toBeCloseTo(1, 4);

		// Swipe left -> next slide (0 -> 1 -> 2)
		viewport.dispatchEvent(makeTouchEvent("touchstart", [{ clientX: 240, clientY: 120 }]));
		viewport.dispatchEvent(makeTouchEvent("touchend", [], [{ clientX: 120, clientY: 125 }]));
		expect(session.getCurrentSlideIndex()).toBe(1);

		viewport.dispatchEvent(makeTouchEvent("touchstart", [{ clientX: 240, clientY: 120 }]));
		viewport.dispatchEvent(makeTouchEvent("touchend", [], [{ clientX: 140, clientY: 118 }]));
		expect(session.getCurrentSlideIndex()).toBe(2);

		// Swipe right -> previous slide (2 -> 1)
		viewport.dispatchEvent(makeTouchEvent("touchstart", [{ clientX: 100, clientY: 120 }]));
		viewport.dispatchEvent(makeTouchEvent("touchend", [], [{ clientX: 220, clientY: 130 }]));
		expect(session.getCurrentSlideIndex()).toBe(1);

		// Swipe is ignored while zoomed in (> 1.05)
		session.setZoom(1.5);
		expect(readScale()).toBeCloseTo(1.5, 4);
		viewport.dispatchEvent(makeTouchEvent("touchstart", [{ clientX: 240, clientY: 120 }]));
		viewport.dispatchEvent(makeTouchEvent("touchend", [], [{ clientX: 100, clientY: 120 }]));
		expect(session.getCurrentSlideIndex()).toBe(1);

		// touchcancel clears active swipe gesture
		session.setZoom(1);
		viewport.dispatchEvent(makeTouchEvent("touchstart", [{ clientX: 240, clientY: 120 }]));
		viewport.dispatchEvent(makeTouchEvent("touchcancel", []));
		viewport.dispatchEvent(makeTouchEvent("touchend", [], [{ clientX: 100, clientY: 120 }]));
		expect(session.getCurrentSlideIndex()).toBe(1);

		// Two-finger pinch-out zooms in (1.0 -> 1.8 -> clamped 3.0)
		viewport.dispatchEvent(
			makeTouchEvent("touchstart", [
				{ clientX: 100, clientY: 100 },
				{ clientX: 200, clientY: 100 },
			])
		);
		const pinchOutMove = makeTouchEvent("touchmove", [
			{ clientX: 60, clientY: 100 },
			{ clientX: 240, clientY: 100 },
		]);
		viewport.dispatchEvent(pinchOutMove);
		expect(pinchOutMove.defaultPrevented).toBe(true);
		expect(readScale()).toBeCloseTo(1.8, 4);

		const pinchMaxMove = makeTouchEvent("touchmove", [
			{ clientX: 0, clientY: 100 },
			{ clientX: 500, clientY: 100 },
		]);
		viewport.dispatchEvent(pinchMaxMove);
		expect(pinchMaxMove.defaultPrevented).toBe(true);
		expect(readScale()).toBeCloseTo(3, 4);

		// Staggered finger lift after pinch-out does NOT trigger a swipe
		viewport.dispatchEvent(makeTouchEvent("touchend", [{ clientX: 0, clientY: 100 }], [{ clientX: 500, clientY: 100 }]));
		viewport.dispatchEvent(makeTouchEvent("touchend", [], [{ clientX: 250, clientY: 100 }]));
		expect(session.getCurrentSlideIndex()).toBe(1);

		// Two-finger pinch-in zooms out (from 1.0 -> clamped 0.5) and lifting fingers still does NOT swipe
		session.setZoom(1);
		viewport.dispatchEvent(makeTouchEvent("touchstart", [{ clientX: 300, clientY: 120 }]));
		viewport.dispatchEvent(
			makeTouchEvent("touchstart", [
				{ clientX: 100, clientY: 120 },
				{ clientX: 300, clientY: 120 },
			])
		);
		const pinchInMove = makeTouchEvent("touchmove", [
			{ clientX: 170, clientY: 120 },
			{ clientX: 250, clientY: 120 },
		]);
		viewport.dispatchEvent(pinchInMove);
		expect(pinchInMove.defaultPrevented).toBe(true);
		expect(readScale()).toBeCloseTo(0.5, 4);

		// Even though zoom (0.5) <= 1.05 and delta from first touch is huge, multi-touch flag blocks swipe
		viewport.dispatchEvent(makeTouchEvent("touchend", [{ clientX: 170, clientY: 120 }], [{ clientX: 250, clientY: 120 }]));
		viewport.dispatchEvent(makeTouchEvent("touchend", [], [{ clientX: 50, clientY: 120 }]));
		expect(session.getCurrentSlideIndex()).toBe(1);

		// Next single-finger swipe works cleanly after multi-touch state reset
		viewport.dispatchEvent(makeTouchEvent("touchstart", [{ clientX: 100, clientY: 120 }]));
		viewport.dispatchEvent(makeTouchEvent("touchend", [], [{ clientX: 220, clientY: 120 }]));
		expect(session.getCurrentSlideIndex()).toBe(0);

		// destroy() removes all touch listeners cleanly
		session.destroy();
		expect(removeSpy).toHaveBeenCalledWith("touchstart", expect.any(Function));
		expect(removeSpy).toHaveBeenCalledWith("touchmove", expect.any(Function));
		expect(removeSpy).toHaveBeenCalledWith("touchend", expect.any(Function));
		expect(removeSpy).toHaveBeenCalledWith("touchcancel", expect.any(Function));

		const postDestroyPinch = makeTouchEvent("touchmove", [
			{ clientX: 100, clientY: 100 },
			{ clientX: 300, clientY: 100 },
		]);
		viewport.dispatchEvent(
			makeTouchEvent("touchstart", [
				{ clientX: 100, clientY: 100 },
				{ clientX: 200, clientY: 100 },
			])
		);
		viewport.dispatchEvent(postDestroyPinch);
		expect(postDestroyPinch.defaultPrevented).toBe(false);
		expect(session.getCurrentSlideIndex()).toBe(0);
	});

	it("opens Slide Overview Grid via button and Shift+G, renders all slide cards, navigates and disposes on card click, closes on Escape before Focus mode, and cleans up on destroy", async () => {
		const deckBytes = buildSyntheticPptx([
			{ title: "Overview Alpha", bodyShapesXml: buildSimpleBodyShapeXml("First overview slide body.") },
			{ title: "Overview Beta", bodyShapesXml: buildSimpleBodyShapeXml("Second overview slide body.") },
			{ title: "Overview Gamma", bodyShapesXml: buildSimpleBodyShapeXml("Third overview slide body.") },
		]);

		const trackedDisposers: Array<{ slideIndex: number; dispose: ReturnType<typeof vi.fn> }> = [];
		const origLoadPptxDeck = pptxLoader.loadPptxDeck;
		vi.spyOn(pptxLoader, "loadPptxDeck").mockImplementation(async (input, options) => {
			const deck = await origLoadPptxDeck(input, options);
			const origRenderSlide = deck.renderSlideElement.bind(deck);
			deck.renderSlideElement = (idx, doc, onSlideLinkClick) => {
				const rendered = origRenderSlide(idx, doc, onSlideLinkClick);
				const origDispose = rendered.dispose;
				const disposeSpy = vi.fn(() => origDispose());
				trackedDisposers.push({ slideIndex: idx, dispose: disposeSpy });
				return { ...rendered, dispose: disposeSpy };
			};
			return deck;
		});

		const session = (await pptFormatAdapter.render(
			makePptContext(hostEl, deckBytes, {
				filePath: "slides/overview-grid.pptx",
				initialPptRailVisible: false,
			})
		)) as PptRenderSession;

		const rootEl = hostEl.querySelector<HTMLElement>(".ne-ppt-root")!;
		const gridToggleBtn = hostEl.querySelector<HTMLButtonElement>(".ne-ppt-nav-bar .ne-ppt-grid-toggle-btn")!;
		const slideInput = hostEl.querySelector<HTMLInputElement>(".ne-ppt-slide-input")!;

		expect(gridToggleBtn).not.toBeNull();
		expect(gridToggleBtn.textContent).toBe("Grid");
		expect(gridToggleBtn.getAttribute("aria-label")).toBe("Toggle slide overview grid");
		expect(gridToggleBtn.getAttribute("aria-pressed")).toBe("false");
		expect(session.isOverviewGridOpen()).toBe(false);
		expect(hostEl.querySelector(".ne-ppt-overview-overlay")).toBeNull();

		// 1. Open overview grid via nav button
		const countBeforeOpen = trackedDisposers.length;
		gridToggleBtn.click();
		expect(session.isOverviewGridOpen()).toBe(true);
		expect(gridToggleBtn.classList.contains("is-active")).toBe(true);
		expect(gridToggleBtn.getAttribute("aria-pressed")).toBe("true");

		const overlay = hostEl.querySelector<HTMLElement>(".ne-ppt-overview-overlay");
		expect(overlay).not.toBeNull();
		expect(overlay?.querySelector(".ne-ppt-overview-close-btn")?.textContent).toBe("Close grid");

		const cards = Array.from(hostEl.querySelectorAll<HTMLButtonElement>(".ne-ppt-overview-card"));
		expect(cards.length).toBe(3);
		expect(cards.map((c) => c.getAttribute("data-slide-index"))).toEqual(["0", "1", "2"]);
		expect(cards[0]?.textContent).toContain("Overview Alpha");
		expect(cards[1]?.textContent).toContain("Overview Beta");
		expect(cards[2]?.textContent).toContain("Overview Gamma");

		// Active slide (#1 / index 0) is highlighted with .is-active and aria-current="true"
		expect(cards[0]?.classList.contains("is-active")).toBe(true);
		expect(cards[0]?.getAttribute("aria-current")).toBe("true");
		expect(cards[1]?.classList.contains("is-active")).toBe(false);
		expect(cards[1]?.getAttribute("aria-current")).toBeNull();

		// Flush lazy rAF batch hydration and verify all 3 previews rendered
		session.flushOverviewGrid();
		expect(hostEl.querySelectorAll(".ne-ppt-overview-card .ne-ppt-overview-canvas").length).toBe(3);
		const firstOpenDisposers = trackedDisposers.slice(countBeforeOpen);
		expect(firstOpenDisposers.length).toBe(3);
		expect(firstOpenDisposers.every((d) => d.dispose.mock.calls.length === 0)).toBe(true);

		// 2. Clicking card #2 (index 1) navigates to slide 2, closes grid, and disposes all overview renders
		cards[1]?.click();
		expect(session.getCurrentSlideIndex()).toBe(1);
		expect(hostEl.querySelector(".ne-ppt-slide-canvas")?.getAttribute("data-active-slide")).toBe("2");
		expect(session.isOverviewGridOpen()).toBe(false);
		expect(gridToggleBtn.classList.contains("is-active")).toBe(false);
		expect(gridToggleBtn.getAttribute("aria-pressed")).toBe("false");
		expect(hostEl.querySelector(".ne-ppt-overview-overlay")).toBeNull();
		expect(hostEl.querySelectorAll(".ne-ppt-overview-card").length).toBe(0);
		expect(firstOpenDisposers.every((d) => d.dispose.mock.calls.length === 1)).toBe(true);

		// 3. Shift+G inside slide input is ignored; Shift+G on rootEl opens grid highlighting Slide 2
		slideInput.dispatchEvent(new KeyboardEvent("keydown", { key: "G", shiftKey: true, bubbles: true }));
		expect(session.isOverviewGridOpen()).toBe(false);

		// Enter Focus mode, then open overview grid via Shift+G: Escape closes grid BEFORE exiting Focus mode
		session.toggleFocusMode(true);
		expect(session.isFocusMode()).toBe(true);

		const countBeforeShiftG = trackedDisposers.length;
		rootEl.dispatchEvent(new KeyboardEvent("keydown", { key: "G", shiftKey: true, bubbles: true }));
		expect(session.isOverviewGridOpen()).toBe(true);
		session.flushOverviewGrid();

		const cards2 = Array.from(hostEl.querySelectorAll<HTMLButtonElement>(".ne-ppt-overview-card"));
		expect(cards2[1]?.classList.contains("is-active")).toBe(true);
		expect(cards2[1]?.getAttribute("aria-current")).toBe("true");
		expect(cards2[0]?.classList.contains("is-active")).toBe(false);
		const secondOpenDisposers = trackedDisposers.slice(countBeforeShiftG);
		expect(secondOpenDisposers.length).toBe(3);

		// First Escape closes overview grid without leaving focus mode
		rootEl.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
		expect(session.isOverviewGridOpen()).toBe(false);
		expect(session.isFocusMode()).toBe(true);
		expect(hostEl.querySelector(".ne-ppt-overview-overlay")).toBeNull();
		expect(secondOpenDisposers.every((d) => d.dispose.mock.calls.length === 1)).toBe(true);

		// Second Escape exits focus mode
		rootEl.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
		expect(session.isFocusMode()).toBe(false);

		// 4. Close button and Shift+G toggle close overview grid and dispose overview renders
		const countBeforeCloseBtn = trackedDisposers.length;
		session.toggleOverviewGrid(true);
		session.flushOverviewGrid();
		const closeBtnDisposers = trackedDisposers.slice(countBeforeCloseBtn);
		expect(closeBtnDisposers.length).toBe(3);
		hostEl.querySelector<HTMLButtonElement>(".ne-ppt-overview-close-btn")?.click();
		expect(session.isOverviewGridOpen()).toBe(false);
		expect(closeBtnDisposers.every((d) => d.dispose.mock.calls.length === 1)).toBe(true);

		rootEl.dispatchEvent(new KeyboardEvent("keydown", { key: "G", shiftKey: true, bubbles: true }));
		expect(session.isOverviewGridOpen()).toBe(true);
		rootEl.dispatchEvent(new KeyboardEvent("keydown", { key: "G", shiftKey: true, bubbles: true }));
		expect(session.isOverviewGridOpen()).toBe(false);

		// 5. destroy() while overview grid is open cleans up overlay and disposes all overview renders
		const countBeforeDestroyOpen = trackedDisposers.length;
		session.toggleOverviewGrid(true);
		session.flushOverviewGrid();
		const destroyOpenDisposers = trackedDisposers.slice(countBeforeDestroyOpen);
		expect(destroyOpenDisposers.length).toBe(3);
		expect(session.isOverviewGridOpen()).toBe(true);

		session.destroy();
		expect(session.isOverviewGridOpen()).toBe(false);
		expect(hostEl.querySelector(".ne-ppt-overview-overlay")).toBeNull();
		expect(destroyOpenDisposers.every((d) => d.dispose.mock.calls.length === 1)).toBe(true);

		// 6. Embeds (single & range) do not render Grid button or open overview grid
		const embedHost = createEl("div");
		document.body.appendChild(embedHost);
		try {
			const rangeSession = (await pptFormatAdapter.renderEmbed({
				...makePptContext(embedHost, deckBytes, { filePath: "slides/overview-grid.pptx" }),
				target: parseEmbedSubpath("#slide=1-2", "ppt"),
			})) as PptRenderSession;
			expect(embedHost.querySelector(".ne-ppt-grid-toggle-btn")).toBeNull();
			rangeSession.toggleOverviewGrid(true);
			expect(rangeSession.isOverviewGridOpen()).toBe(false);
			expect(embedHost.querySelector(".ne-ppt-overview-overlay")).toBeNull();
			rangeSession.destroy();

			const singleSession = (await pptFormatAdapter.renderEmbed({
				...makePptContext(embedHost, deckBytes, { filePath: "slides/overview-grid.pptx" }),
				target: parseEmbedSubpath("#slide=1", "ppt"),
			})) as PptRenderSession;
			expect(embedHost.querySelector(".ne-ppt-grid-toggle-btn")).toBeNull();
			singleSession.toggleOverviewGrid(true);
			expect(singleSession.isOverviewGridOpen()).toBe(false);
			expect(embedHost.querySelector(".ne-ppt-overview-overlay")).toBeNull();
			singleSession.destroy();
		} finally {
			embedHost.remove();
		}
	});
});

const ONE_BY_ONE_PNG_BYTES = new Uint8Array([
	0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a,
	0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
	0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
	0x08, 0x06, 0x00, 0x00, 0x00, 0x1f, 0x15, 0xc4,
	0x89, 0x00, 0x00, 0x00, 0x0a, 0x49, 0x44, 0x41,
	0x54, 0x78, 0x9c, 0x63, 0x00, 0x01, 0x00, 0x00,
	0x05, 0x00, 0x01, 0x0d, 0x0a, 0x2d, 0xb4, 0x00,
	0x00, 0x00, 0x00, 0x49, 0x45, 0x4e, 0x44, 0xae,
	0x42, 0x60, 0x82,
]);

interface SyntheticOdpOptions {
	encrypted?: boolean;
	emptyPresentation?: boolean;
	withMacros?: boolean;
	omitContentXml?: boolean;
}

function buildSyntheticOdp(options?: SyntheticOdpOptions): Uint8Array {
	const manifestXml = options?.encrypted
		? `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">
  <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.presentation"/>
  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml">
    <manifest:encryption-data manifest:checksum-type="SHA1/1K" manifest:checksum="AAAA">
      <manifest:algorithm manifest:algorithm-name="http://www.w3.org/2001/04/xmlenc#aes256-cbc" manifest:initialisation-vector="BBBB"/>
      <manifest:key-derivation manifest:key-derivation-name="PBKDF2" manifest:iteration-count="100000" manifest:salt="CCCC"/>
    </manifest:encryption-data>
  </manifest:file-entry>
</manifest:manifest>`
		: `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">
  <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.presentation"/>
  <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
  <manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/>
  <manifest:file-entry manifest:full-path="Pictures/chart.png" manifest:media-type="image/png"/>
</manifest:manifest>`;

	const stylesXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-styles
  xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
  xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
  xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
  office:version="1.2">
  <office:styles>
    <style:style style:name="BasePage" style:family="drawing-page">
      <style:drawing-page-properties draw:fill="solid" draw:fill-color="#F8FAFC"/>
    </style:style>
    <style:style style:name="BaseGraphic" style:family="graphic">
      <style:graphic-properties draw:fill="solid" draw:fill-color="#EFF6FF" draw:stroke="solid" draw:stroke-color="#2563EB"/>
      <style:text-properties fo:color="#1E293B" fo:font-size="18pt"/>
    </style:style>
    <style:style style:name="BaseEmphasis" style:family="text">
      <style:text-properties fo:font-weight="bold" fo:color="#0F172A"/>
    </style:style>
  </office:styles>
  <office:automatic-styles>
    <style:page-layout style:name="PM1">
      <style:page-layout-properties fo:page-width="25.4cm" fo:page-height="14.2875cm" style:print-orientation="landscape"/>
    </style:page-layout>
  </office:automatic-styles>
  <office:master-styles>
    <style:master-page style:name="Default" style:page-layout-name="PM1" draw:style-name="BasePage"/>
  </office:master-styles>
</office:document-styles>`;

	const slidesXml = options?.emptyPresentation
		? ""
		: `
      <draw:page draw:name="page1" draw:style-name="dp1" draw:master-page-name="Default">
        <draw:frame presentation:class="title" svg:x="1.27cm" svg:y="0.8cm" svg:width="22.86cm" svg:height="2.5cm">
          <draw:text-box>
            <text:p text:style-name="P_Center">ODP Photonics Launch</text:p>
          </draw:text-box>
        </draw:frame>
        <draw:frame draw:style-name="grCard" svg:x="1.27cm" svg:y="3.8cm" svg:width="13cm" svg:height="8.5cm">
          <draw:text-box>
            <text:p>Key highlight: <text:span text:style-name="T_BoldItalicRed">optical interconnect</text:span> readiness.</text:p>
            <text:list>
              <text:list-item><text:p>Sub-millisecond switching</text:p></text:list-item>
              <text:list-item><text:p>Thermal headroom verified</text:p></text:list-item>
            </text:list>
          </draw:text-box>
        </draw:frame>
        <draw:frame draw:name="Chart Frame" svg:x="15cm" svg:y="3.8cm" svg:width="8.5cm" svg:height="6cm">
          <draw:image xlink:href="Pictures/chart.png" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>
          <svg:title>Throughput chart</svg:title>
        </draw:frame>
        <draw:frame draw:name="External Tracker" svg:x="0cm" svg:y="0cm" svg:width="0.5cm" svg:height="0.5cm">
          <draw:image xlink:href="https://evil.example/pixel.png" xlink:type="simple"/>
        </draw:frame>
        <presentation:notes>
          <draw:frame presentation:class="page" svg:x="2cm" svg:y="1cm" svg:width="15cm" svg:height="9cm">
            <draw:page-thumbnail draw:page-number="1"/>
          </draw:frame>
          <draw:frame presentation:class="notes" svg:x="2cm" svg:y="12cm" svg:width="17cm" svg:height="11cm">
            <draw:text-box>
              <text:p>Walk through optical budget<text:page-number>1</text:page-number>.</text:p>
              <text:p>Highlight photonics benchmark numbers.</text:p>
            </draw:text-box>
          </draw:frame>
          <draw:frame presentation:class="page-number" svg:x="16cm" svg:y="25cm" svg:width="3cm" svg:height="1cm">
            <draw:text-box>
              <text:p><text:page-number>1</text:page-number></text:p>
            </draw:text-box>
          </draw:frame>
        </presentation:notes>
      </draw:page>
      <draw:page draw:name="page2" draw:master-page-name="Default">
        <draw:frame presentation:class="title" svg:x="1.27cm" svg:y="0.8cm" svg:width="22.86cm" svg:height="2.5cm">
          <draw:text-box>
            <text:p>Quarterly Metrics</text:p>
          </draw:text-box>
        </draw:frame>
        <draw:frame svg:x="1.27cm" svg:y="3.8cm" svg:width="22.86cm" svg:height="8cm">
          <table:table table:name="Metrics">
            <table:table-column table:number-columns-repeated="3"/>
            <table:table-header-rows>
              <table:table-row>
                <table:table-cell table:style-name="CellHeader"><text:p>Metric</text:p></table:table-cell>
                <table:table-cell table:style-name="CellHeader"><text:p>Q1</text:p></table:table-cell>
                <table:table-cell table:style-name="CellHeader"><text:p>Q2</text:p></table:table-cell>
              </table:table-row>
            </table:table-header-rows>
            <table:table-row>
              <table:table-cell><text:p>Latency</text:p></table:table-cell>
              <table:table-cell><text:p>42ms</text:p></table:table-cell>
              <table:table-cell table:style-name="CellAccent"><text:p>28ms</text:p></table:table-cell>
            </table:table-row>
            <table:table-row>
              <table:table-cell><text:p>Throughput</text:p></table:table-cell>
              <table:table-cell><text:p>1200</text:p></table:table-cell>
              <table:table-cell><text:p>1850</text:p></table:table-cell>
            </table:table-row>
            <table:table-row table:number-rows-repeated="10">
              <table:table-cell table:number-columns-repeated="3"><text:p/></table:table-cell>
            </table:table-row>
          </table:table>
        </draw:frame>
        <presentation:notes>
          <draw:frame presentation:class="notes" svg:x="2cm" svg:y="12cm" svg:width="17cm" svg:height="11cm">
            <draw:text-box>
              <text:p>Compare Q1 and Q2 latency drops carefully.</text:p>
              <text:p><text:page-number>2</text:page-number></text:p>
            </draw:text-box>
          </draw:frame>
        </presentation:notes>
      </draw:page>`;

	const contentXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content
  xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
  xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
  xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
  xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
  xmlns:xlink="http://www.w3.org/1999/xlink"
  xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
  xmlns:presentation="urn:oasis:names:tc:opendocument:xmlns:presentation:1.0"
  office:version="1.2">
  <office:automatic-styles>
    <style:style style:name="dp1" style:family="drawing-page" style:parent-style-name="BasePage"/>
    <style:style style:name="grCard" style:family="graphic" style:parent-style-name="BaseGraphic">
      <style:graphic-properties draw:fill-color="#DBEAFE"/>
    </style:style>
    <style:style style:name="T_BoldItalicRed" style:family="text" style:parent-style-name="BaseEmphasis">
      <style:text-properties fo:font-style="italic" fo:color="#DC2626"/>
    </style:style>
    <style:style style:name="P_Center" style:family="paragraph">
      <style:paragraph-properties fo:text-align="center"/>
    </style:style>
    <style:style style:name="CellHeader" style:family="table-cell">
      <style:table-cell-properties fo:background-color="#E2E8F0"/>
      <style:text-properties fo:font-weight="bold"/>
    </style:style>
    <style:style style:name="CellAccent" style:family="table-cell">
      <style:graphic-properties draw:fill="solid" draw:fill-color="#FEF3C7"/>
    </style:style>
  </office:automatic-styles>
  <office:body>
    <office:presentation>
      ${slidesXml}
    </office:presentation>
  </office:body>
</office:document-content>`;

	const entries: Record<string, Uint8Array> = {
		mimetype: utf8Encoder.encode("application/vnd.oasis.opendocument.presentation"),
		"META-INF/manifest.xml": utf8Encoder.encode(manifestXml),
		"styles.xml": utf8Encoder.encode(stylesXml),
		"Pictures/chart.png": ONE_BY_ONE_PNG_BYTES,
	};
	if (!options?.omitContentXml) {
		entries["content.xml"] = utf8Encoder.encode(contentXml);
	}
	if (options?.withMacros) {
		entries["Basic/Standard/Module1.xba"] = utf8Encoder.encode("<script:module/>");
	}
	return zipSync(entries, { level: 6 });
}

describe("OpenDocument Presentation (.odp) Viewer Suite", () => {
	let hostEl: HTMLElement;

	beforeEach(() => {
		hostEl = document.createElement("div");
		document.body.appendChild(hostEl);
	});

	afterEach(() => {
		clearAllSharedDocumentCaches();
		hostEl.remove();
		vi.restoreAllMocks();
	});

	it("loadOdpDeck parses page dimensions, inherited styles, lists, embedded images, external tracking blocks, tables, and speaker notes", async () => {
		const odpBytes = buildSyntheticOdp({ withMacros: true });
		const deck = await loadOdpDeck(odpBytes);
		try {
			expect(deck.kind).toBe("odp");
			expect(deck.width).toBe(960);
			expect(deck.height).toBe(540);
			expect(deck.slides).toHaveLength(2);

			// Sanitization report catches external tracking pixel and Basic macros
			expect(deck.sanitizationReport.externalTrackingBlocked).toBeGreaterThanOrEqual(1);
			expect(deck.sanitizationReport.macrosStripped).toBe(true);

			// Slide 1 model
			const slide1 = deck.slides[0]!;
			expect(slide1.slideNumber).toBe(1);
			expect(slide1.title).toBe("ODP Photonics Launch");
			expect(slide1.bodyText).toContain("ODP Photonics Launch");
			expect(slide1.bodyText).toContain("Key highlight: optical interconnect readiness.");
			expect(slide1.bodyText).toContain("- Sub-millisecond switching");
			expect(slide1.bodyText).toContain("- Thermal headroom verified");
			expect(slide1.speakerNotes).toBe(
				"Walk through optical budget.\nHighlight photonics benchmark numbers."
			);
			expect(slide1.speakerNotes).not.toContain("1");

			// Slide 2 model
			const slide2 = deck.slides[1]!;
			expect(slide2.slideNumber).toBe(2);
			expect(slide2.title).toBe("Quarterly Metrics");
			expect(slide2.bodyText).toContain("Metric | Q1 | Q2");
			expect(slide2.bodyText).toContain("Latency | 42ms | 28ms");
			expect(slide2.bodyText).toContain("Throughput | 1200 | 1850");
			expect(slide2.speakerNotes).toBe("Compare Q1 and Q2 latency drops carefully.");
			expect(slide2.speakerNotes.split("\n")).toHaveLength(1);

			// Direct DOM rendering checks for Slide 1
			const r1 = deck.renderSlideElement(0, document);
			try {
				expect(r1.element.classList.contains("ne-odp-slide")).toBe(true);
				expect(r1.element.style.getPropertyValue("--ne-odp-w")).toBe("960px");
				expect(r1.element.style.getPropertyValue("--ne-odp-h")).toBe("540px");
				expect(r1.element.style.getPropertyValue("--ne-odp-bg")).toBe("#F8FAFC");

				const titleFrame = r1.element.querySelector<HTMLElement>(".ne-odp-frame--title");
				expect(titleFrame).not.toBeNull();
				expect(titleFrame?.querySelector(".ne-odp-p.ne-odp-align-center")?.textContent).toBe(
					"ODP Photonics Launch"
				);

				// Positioned body frame inherits stroke & font-size from BaseGraphic and overrides fill-color
				const strokedFrame = r1.element.querySelector<HTMLElement>(".ne-odp-frame.ne-odp-frame--stroked");
				expect(strokedFrame).not.toBeNull();
				expect(strokedFrame?.style.getPropertyValue("--ne-odp-fill")).toBe("#DBEAFE");
				expect(strokedFrame?.style.getPropertyValue("--ne-odp-stroke")).toBe("#2563EB");
				expect(strokedFrame?.style.getPropertyValue("--ne-odp-x")).toBe("48px");

				// Bold + italic + colored span inherits font-weight from BaseEmphasis and font-size (18pt -> 24px) from BaseGraphic
				const styledSpan = strokedFrame?.querySelector<HTMLElement>(
					".ne-odp-run.ne-odp-bold.ne-odp-italic"
				);
				expect(styledSpan?.textContent).toBe("optical interconnect");
				expect(styledSpan?.style.getPropertyValue("--ne-odp-color")).toBe("#DC2626");
				expect(styledSpan?.style.getPropertyValue("--ne-odp-font-size")).toBe("24px");

				const listItems = Array.from(
					strokedFrame?.querySelectorAll<HTMLElement>(".ne-odp-list > .ne-odp-list-item") ?? []
				);
				expect(listItems.map((el) => el.textContent?.trim())).toEqual([
					"Sub-millisecond switching",
					"Thermal headroom verified",
				]);

				// Embedded PNG image renders with safe blob/data URL; external tracking pixel is absent
				const imgs = Array.from(r1.element.querySelectorAll<HTMLImageElement>("img.ne-odp-image"));
				expect(imgs).toHaveLength(1);
				const imgSrc = imgs[0]?.getAttribute("src") ?? "";
				expect(imgSrc.startsWith("blob:") || imgSrc.startsWith("data:image/png")).toBe(true);
				expect(imgSrc).not.toContain("https://");
				expect(imgs[0]?.getAttribute("alt")).toBe("Throughput chart");
				expect(r1.element.querySelector('img[src^="http"]')).toBeNull();
			} finally {
				r1.dispose();
			}

			// Direct DOM rendering checks for Slide 2 table (including table-cell-properties and graphic-properties fills, plus no repeated empty row explosion)
			const r2 = deck.renderSlideElement(1, document);
			try {
				const table = r2.element.querySelector<HTMLTableElement>(".ne-odp-table");
				expect(table).not.toBeNull();
				const headerCells = Array.from(table?.querySelectorAll<HTMLTableCellElement>("thead th") ?? []);
				expect(headerCells.map((el) => el.textContent?.trim())).toEqual(["Metric", "Q1", "Q2"]);
				expect(headerCells[0]?.style.getPropertyValue("--ne-odp-cell-bg")).toBe("#E2E8F0");

				const bodyRows = Array.from(table?.querySelectorAll<HTMLTableRowElement>("tbody tr") ?? []);
				// 2 data rows + 1 collapsed empty row (not 10 repeated empty rows)
				expect(bodyRows).toHaveLength(3);
				const row1Cells = Array.from(bodyRows[0]?.querySelectorAll<HTMLTableCellElement>("td") ?? []);
				expect(row1Cells.map((el) => el.textContent?.trim())).toEqual(["Latency", "42ms", "28ms"]);
				expect(row1Cells[2]?.style.getPropertyValue("--ne-odp-cell-bg")).toBe("#FEF3C7");
			} finally {
				r2.dispose();
			}
		} finally {
			deck.disposeDeck();
		}
	});

	it("pptFormatAdapter.render integrates .odp with navigation, speaker notes, overview grid, search, markdown export, and blob URL cleanup on destroy", async () => {
		expect(pptFormatAdapter.extensions).toContain("odp");
		const odpBytes = buildSyntheticOdp();

		const createdUrls: string[] = [];
		const revokedUrls: string[] = [];
		const origCreateObjectURLDesc = Object.getOwnPropertyDescriptor(URL, "createObjectURL");
		const origRevokeObjectURLDesc = Object.getOwnPropertyDescriptor(URL, "revokeObjectURL");
		let blobSeq = 0;
		Object.defineProperty(URL, "createObjectURL", {
			value: vi.fn(() => {
				const url = `blob:odp-test-${++blobSeq}`;
				createdUrls.push(url);
				return url;
			}),
			configurable: true,
			writable: true,
		});
		Object.defineProperty(URL, "revokeObjectURL", {
			value: vi.fn((url: string) => {
				revokedUrls.push(url);
			}),
			configurable: true,
			writable: true,
		});

		try {
			let reported: SanitizationReport | undefined;
			const session = (await pptFormatAdapter.render(
				makePptContext(hostEl, odpBytes, {
					filePath: "slides/odp-launch.odp",
					fileName: "odp-launch.odp",
					extension: "odp",
					onSanitizationReport: (report) => {
						reported = report;
					},
				})
			)) as PptRenderSession;

			expect(session).toBeInstanceOf(PptRenderSession);
			expect(reported?.externalTrackingBlocked).toBeGreaterThanOrEqual(1);
			expect(session.sanitizationReport.externalTrackingBlocked).toBeGreaterThanOrEqual(1);

			// Slide 1 DOM checks
			const slideCanvas = hostEl.querySelector<HTMLElement>(".ne-ppt-slide-canvas")!;
			expect(slideCanvas.getAttribute("data-active-slide")).toBe("1");
			expect(slideCanvas.querySelector(".ne-odp-slide")).not.toBeNull();
			expect(slideCanvas.querySelectorAll(".ne-odp-frame").length).toBeGreaterThanOrEqual(3);
			const slide1Img = slideCanvas.querySelector<HTMLImageElement>(".ne-odp-image");
			expect(slide1Img).not.toBeNull();
			expect(slide1Img?.getAttribute("src")).toMatch(/^(?:blob:|data:image\/png)/);
			expect(hostEl.querySelector('img[src^="https://"], img[src^="http://"]')).toBeNull();
			expect(createdUrls.length).toBeGreaterThanOrEqual(1);

			// Navigate to Slide 2 -> renders .ne-odp-table
			session.navigateTo({ kind: "slide", slide: 2 });
			expect(session.getCurrentSlideIndex()).toBe(1);
			expect(slideCanvas.getAttribute("data-active-slide")).toBe("2");
			const tableEl = slideCanvas.querySelector<HTMLTableElement>(".ne-odp-table");
			expect(tableEl).not.toBeNull();
			expect(tableEl?.textContent).toContain("Latency");
			expect(tableEl?.textContent).toContain("1850");

			// Toggle speaker notes drawer
			const notesDrawer = hostEl.querySelector<HTMLElement>(".ne-ppt-notes-drawer")!;
			expect(notesDrawer.classList.contains("ne-ppt-hidden")).toBe(true);
			session.toggleSpeakerNotes(true);
			expect(notesDrawer.classList.contains("ne-ppt-hidden")).toBe(false);
			expect(notesDrawer.querySelector(".ne-ppt-notes-body")?.textContent?.trim()).toBe(
				"Compare Q1 and Q2 latency drops carefully."
			);

			// Toggle overview grid -> shows both slides, clicking Slide 1 card navigates back and closes grid
			session.toggleOverviewGrid(true);
			expect(session.isOverviewGridOpen()).toBe(true);
			session.flushOverviewGrid();
			const overviewCards = Array.from(
				hostEl.querySelectorAll<HTMLButtonElement>(".ne-ppt-overview-card")
			);
			expect(overviewCards).toHaveLength(2);
			expect(overviewCards[0]?.textContent).toContain("ODP Photonics Launch");
			expect(overviewCards[1]?.textContent).toContain("Quarterly Metrics");
			overviewCards[0]?.click();
			expect(session.isOverviewGridOpen()).toBe(false);
			expect(session.getCurrentSlideIndex()).toBe(0);
			expect(notesDrawer.querySelector(".ne-ppt-notes-body")?.textContent).toContain(
				"Highlight photonics benchmark numbers."
			);

			// Search across slide body and speaker notes + highlightMatch
			const photonicsHits = session.search("photonics");
			expect(photonicsHits.length).toBeGreaterThanOrEqual(2);
			expect(photonicsHits.some((h) => h.locationLabel === "Slide 1")).toBe(true);
			expect(photonicsHits.some((h) => h.locationLabel === "Slide 1 (notes)")).toBe(true);

			const latencyHits = session.search("latency");
			expect(latencyHits.length).toBe(2);
			expect(latencyHits.some((h) => h.locationLabel === "Slide 2")).toBe(true);
			expect(latencyHits.some((h) => h.locationLabel === "Slide 2 (notes)")).toBe(true);

			const notesHitIdx = latencyHits.findIndex((h) => h.locationLabel === "Slide 2 (notes)");
			session.toggleSpeakerNotes(false);
			session.highlightMatch(notesHitIdx);
			expect(session.getCurrentSlideIndex()).toBe(1);
			expect(notesDrawer.classList.contains("ne-ppt-hidden")).toBe(false);
			expect(
				hostEl.querySelector(".ne-ppt-notes-body mark.ne-ppt-search-hit")?.textContent?.toLowerCase()
			).toBe("latency");

			// Markdown export covers both slides, list items, table rows, and speaker notes
			const markdown = session.toMarkdown();
			expect(markdown).toContain("## Slide 1: ODP Photonics Launch");
			expect(markdown).toContain("- Sub-millisecond switching");
			expect(markdown).toContain("> Highlight photonics benchmark numbers.");
			expect(markdown).toContain("## Slide 2: Quarterly Metrics");
			expect(markdown).toContain("Latency | 42ms | 28ms");
			expect(markdown).toContain("> Compare Q1 and Q2 latency drops carefully.");

			// destroy() cleans DOM and revokes every blob URL allocated during the session
			session.destroy();
			expect(hostEl.querySelector(".ne-ppt-root")).toBeNull();
			expect(new Set(revokedUrls)).toEqual(new Set(createdUrls));
		} finally {
			if (origCreateObjectURLDesc) {
				Object.defineProperty(URL, "createObjectURL", origCreateObjectURLDesc);
			} else {
				Reflect.deleteProperty(URL, "createObjectURL");
			}
			if (origRevokeObjectURLDesc) {
				Object.defineProperty(URL, "revokeObjectURL", origRevokeObjectURLDesc);
			} else {
				Reflect.deleteProperty(URL, "revokeObjectURL");
			}
		}
	});

	it("pptFormatAdapter.renderEmbed and extractIndexData support .odp slides and speaker notes", async () => {
		const odpBytes = buildSyntheticOdp();

		// renderEmbed with { kind: "slide", slide: 2 } renders Slide 2 cleanly in single-slide mode
		const embedSession = await pptFormatAdapter.renderEmbed({
			...makePptContext(hostEl, odpBytes, {
				filePath: "slides/odp-embed.odp",
				fileName: "odp-embed.odp",
				extension: "odp",
			}),
			target: { kind: "slide", slide: 2, raw: "#slide=2" },
		});
		expect(hostEl.querySelector(".ne-ppt-root")?.classList.contains("ne-ppt-embed-single")).toBe(true);
		expect(hostEl.querySelector(".ne-ppt-rail")).toBeNull();
		expect(hostEl.querySelector(".ne-ppt-nav-bar")).toBeNull();
		expect(hostEl.querySelector(".ne-ppt-slide-canvas")?.getAttribute("data-active-slide")).toBe("2");
		expect(hostEl.querySelector(".ne-odp-table")).not.toBeNull();
		expect(hostEl.textContent).toContain("Quarterly Metrics");
		expect(hostEl.textContent).toContain("1850");
		embedSession.destroy();

		// extractIndexData extracts both slides including speaker notes with family "ppt"
		const indexed = await pptFormatAdapter.extractIndexData(
			toArrayBuffer(odpBytes),
			"slides/odp-embed.odp",
			"odp",
			987654,
			odpBytes.byteLength
		);
		expect(indexed).not.toBeNull();
		expect(indexed?.family).toBe("ppt");
		expect(indexed?.title).toBe("ODP Photonics Launch");
		expect(indexed?.path).toBe("slides/odp-embed.odp");
		expect(indexed?.mtime).toBe(987654);
		expect(indexed?.size).toBe(odpBytes.byteLength);
		expect(indexed?.sections).toHaveLength(2);
		expect(indexed?.sections[0]?.locationLabel).toBe("Slide 1");
		expect(indexed?.sections[0]?.subpath).toBe("#slide=1");
		expect(indexed?.sections[0]?.text).toContain("optical interconnect");
		expect(indexed?.sections[0]?.text).toContain("Highlight photonics benchmark numbers.");
		expect(indexed?.sections[1]?.locationLabel).toBe("Slide 2");
		expect(indexed?.sections[1]?.subpath).toBe("#slide=2");
		expect(indexed?.sections[1]?.text).toContain("Latency | 42ms | 28ms");
		expect(indexed?.sections[1]?.text).toContain("Compare Q1 and Q2 latency drops carefully.");
	});

	it("rejects encrypted, corrupted/non-ZIP, and slide-less .odp files with typed errors", async () => {
		// 1. Encrypted .odp -> PasswordRequiredError
		const encryptedOdp = buildSyntheticOdp({ encrypted: true });
		await expect(loadOdpDeck(encryptedOdp)).rejects.toThrow(PasswordRequiredError);
		await expect(
			pptFormatAdapter.render(
				makePptContext(hostEl, encryptedOdp, {
					filePath: "slides/secret.odp",
					fileName: "secret.odp",
					extension: "odp",
				})
			)
		).rejects.toThrow(PasswordRequiredError);
		const encryptedIndex = await pptFormatAdapter.extractIndexData(
			toArrayBuffer(encryptedOdp),
			"slides/secret.odp",
			"odp",
			1,
			encryptedOdp.byteLength
		);
		expect(encryptedIndex).toBeNull();

		// 2. Non-ZIP / invalid bytes -> CorruptedDocumentError
		const garbageBytes = utf8Encoder.encode("not-a-valid-odp-zip-archive");
		await expect(loadOdpDeck(garbageBytes)).rejects.toThrow(CorruptedDocumentError);
		await expect(
			pptFormatAdapter.render(
				makePptContext(hostEl, garbageBytes, {
					filePath: "slides/broken.odp",
					fileName: "broken.odp",
					extension: "odp",
				})
			)
		).rejects.toThrow(CorruptedDocumentError);

		// 3. Valid ZIP with zero <draw:page> slides -> CorruptedDocumentError
		const emptySlidesOdp = buildSyntheticOdp({ emptyPresentation: true });
		await expect(loadOdpDeck(emptySlidesOdp)).rejects.toThrow(CorruptedDocumentError);
		await expect(
			pptFormatAdapter.render(
				makePptContext(hostEl, emptySlidesOdp, {
					filePath: "slides/empty.odp",
					fileName: "empty.odp",
					extension: "odp",
				})
			)
		).rejects.toThrow(CorruptedDocumentError);

		// 4. Valid ZIP missing content.xml -> CorruptedDocumentError
		const missingContentOdp = buildSyntheticOdp({ omitContentXml: true });
		await expect(loadOdpDeck(missingContentOdp)).rejects.toThrow(CorruptedDocumentError);
	});
});
