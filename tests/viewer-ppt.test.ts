import { zipSync } from "fflate";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import {
	parseEmbedSubpath,
	type FormatRenderContext,
	type SanitizationReport,
} from "../src/contracts/types";
import { pptFormatAdapter, PptRenderSession } from "../src/formats/ppt";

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
});
