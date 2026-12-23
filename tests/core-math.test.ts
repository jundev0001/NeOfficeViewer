import { afterEach, describe, expect, it, vi } from "vitest";
import {
	createMathWidget,
	createOleEquationFallbackWidget,
	extractAllOmmlFromXml,
	extractOleEquationLatex,
	formatLatexForClipboard,
	hwpEquationToLatex,
	isSafePreviewImageUrl,
	ommlElementToLatex,
	ommlToLatex,
	ommlToLatexResult,
} from "../src/core/math";

const OMML_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";

describe("OMML to LaTeX converter", () => {
	it("converts the quadratic formula inside m:oMathPara as display math", () => {
		const xml = `
			<m:oMathPara>
				<m:oMath>
					<m:r><m:t>x</m:t></m:r>
					<m:r><m:t>=</m:t></m:r>
					<m:f>
						<m:num>
							<m:r><m:t>−b±</m:t></m:r>
							<m:rad>
								<m:radPr><m:degHide m:val="1"/></m:radPr>
								<m:deg/>
								<m:e>
									<m:sSup>
										<m:e><m:r><m:t>b</m:t></m:r></m:e>
										<m:sup><m:r><m:t>2</m:t></m:r></m:sup>
									</m:sSup>
									<m:r><m:t>−4ac</m:t></m:r>
								</m:e>
							</m:rad>
						</m:num>
						<m:den>
							<m:r><m:t>2a</m:t></m:r>
						</m:den>
					</m:f>
				</m:oMath>
			</m:oMathPara>
		`;
		const result = ommlToLatexResult(xml);
		expect(result.display).toBe(true);
		expect(result.latex).toBe("x=\\frac{-b\\pm\\sqrt{b^{2}-4ac}}{2a}");
	});

	it("handles unprefixed localName OMML elements via XML namespace", () => {
		const xml = `
			<oMath xmlns="${OMML_NS}">
				<f>
					<num><r><t>a+b</t></r></num>
					<den><r><t>c</t></r></den>
				</f>
			</oMath>
		`;
		const result = ommlToLatexResult(xml);
		expect(result.display).toBe(false);
		expect(result.latex).toBe("\\frac{a+b}{c}");
	});

	it("joins multiple m:oMath children inside m:oMathPara into aligned environment", () => {
		const xml = `
			<m:oMathPara>
				<m:oMath><m:r><m:t>a+b=1</m:t></m:r></m:oMath>
				<m:oMath><m:r><m:t>a−b=3</m:t></m:r></m:oMath>
			</m:oMathPara>
		`;
		const result = ommlToLatexResult(xml);
		expect(result.display).toBe(true);
		expect(result.latex).toBe("\\begin{aligned} a+b=1 \\\\ a-b=3 \\end{aligned}");
	});

	it("converts definite integrals and n-ary operators with limits and subHide/supHide", () => {
		const integralXml = `
			<m:oMath>
				<m:nary>
					<m:naryPr><m:chr m:val="∫"/></m:naryPr>
					<m:sub><m:r><m:t>0</m:t></m:r></m:sub>
					<m:sup><m:r><m:t>∞</m:t></m:r></m:sup>
					<m:e>
						<m:sSup>
							<m:e><m:r><m:t>e</m:t></m:r></m:e>
							<m:sup>
								<m:r><m:t>−</m:t></m:r>
								<m:sSup>
									<m:e><m:r><m:t>x</m:t></m:r></m:e>
									<m:sup><m:r><m:t>2</m:t></m:r></m:sup>
								</m:sSup>
							</m:sup>
						</m:sSup>
						<m:r><m:t>dx</m:t></m:r>
					</m:e>
				</m:nary>
			</m:oMath>
		`;
		expect(ommlToLatex(integralXml)).toBe("\\int_{0}^{\\infty} e^{-x^{2}}dx");

		const sumHiddenSupXml = `
			<m:oMath>
				<m:nary>
					<m:naryPr>
						<m:chr m:val="∑"/>
						<m:supHide/>
					</m:naryPr>
					<m:sub><m:r><m:t>i=1</m:t></m:r></m:sub>
					<m:sup><m:r><m:t>ignored</m:t></m:r></m:sup>
					<m:e><m:sSub><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sub><m:r><m:t>i</m:t></m:r></m:sub></m:sSub></m:e>
				</m:nary>
			</m:oMath>
		`;
		expect(ommlToLatex(sumHiddenSupXml)).toBe("\\sum_{i=1} x_{i}");

		const defaultNaryXml = `
			<m:oMath>
				<m:nary>
					<m:sub><m:r><m:t>a</m:t></m:r></m:sub>
					<m:sup><m:r><m:t>b</m:t></m:r></m:sup>
					<m:e><m:r><m:t>f(t)dt</m:t></m:r></m:e>
				</m:nary>
			</m:oMath>
		`;
		expect(ommlToLatex(defaultNaryXml)).toBe("\\int_{a}^{b} f(t)dt");
	});

	it("optimizes a 3x3 matrix inside parentheses into pmatrix and supports bracket/bar matrix variants", () => {
		const pmatrixXml = `
			<m:oMath>
				<m:d>
					<m:dPr><m:begChr m:val="("/><m:endChr m:val=")"/></m:dPr>
					<m:e>
						<m:m>
							<m:mr><m:e><m:r><m:t>1</m:t></m:r></m:e><m:e><m:r><m:t>2</m:t></m:r></m:e><m:e><m:r><m:t>3</m:t></m:r></m:e></m:mr>
							<m:mr><m:e><m:r><m:t>4</m:t></m:r></m:e><m:e><m:r><m:t>5</m:t></m:r></m:e><m:e><m:r><m:t>6</m:t></m:r></m:e></m:mr>
							<m:mr><m:e><m:r><m:t>7</m:t></m:r></m:e><m:e><m:r><m:t>8</m:t></m:r></m:e><m:e><m:r><m:t>9</m:t></m:r></m:e></m:mr>
						</m:m>
					</m:e>
				</m:d>
			</m:oMath>
		`;
		expect(ommlToLatex(pmatrixXml)).toBe(
			"\\begin{pmatrix} 1 & 2 & 3 \\\\ 4 & 5 & 6 \\\\ 7 & 8 & 9 \\end{pmatrix}"
		);

		const bmatrixXml = pmatrixXml.replace('m:val="("', 'm:val="["').replace('m:val=")"', 'm:val="]"');
		expect(ommlToLatex(bmatrixXml)).toContain("\\begin{bmatrix}");

		const vmatrixXml = pmatrixXml.replace('m:val="("', 'm:val="|"').replace('m:val=")"', 'm:val="|"');
		expect(ommlToLatex(vmatrixXml)).toContain("\\begin{vmatrix}");

		const VmatrixXml = pmatrixXml.replace('m:val="("', 'm:val="‖"').replace('m:val=")"', 'm:val="‖"');
		expect(ommlToLatex(VmatrixXml)).toContain("\\begin{Vmatrix}");
	});

	it("converts piecewise eqArr inside left brace to cases and standalone eqArr to aligned", () => {
		const piecewiseXml = `
			<m:oMath>
				<m:r><m:t>f(x)=</m:t></m:r>
				<m:d>
					<m:dPr><m:begChr m:val="{"/><m:endChr m:val=""/></m:dPr>
					<m:e>
						<m:eqArr>
							<m:e>
								<m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>
								<m:r><m:t>&amp;</m:t></m:r>
								<m:r><m:rPr><m:nor/></m:rPr><m:t>if </m:t></m:r>
								<m:r><m:t>x≥0</m:t></m:r>
							</m:e>
							<m:e>
								<m:r><m:t>−x&amp;</m:t></m:r>
								<m:r><m:rPr><m:nor/></m:rPr><m:t>if </m:t></m:r>
								<m:r><m:t>x&lt;0</m:t></m:r>
							</m:e>
						</m:eqArr>
					</m:e>
				</m:d>
			</m:oMath>
		`;
		expect(ommlToLatex(piecewiseXml)).toBe(
			"f(x)=\\begin{cases} x^{2} & \\text{if }x\\geq 0 \\\\ -x & \\text{if }x<0 \\end{cases}"
		);

		const alignedXml = `
			<m:oMath>
				<m:eqArr>
					<m:e><m:r><m:t>x&amp;=1+2</m:t></m:r></m:e>
					<m:e><m:r><m:t>&amp;=3</m:t></m:r></m:e>
				</m:eqArr>
			</m:oMath>
		`;
		expect(ommlToLatex(alignedXml)).toBe("\\begin{aligned} x & =1+2 \\\\ & =3 \\end{aligned}");
	});

	it("converts nested fractions (bar, noBar, lin, skw), binomials, and nth-roots", () => {
		const nestedXml = `
			<m:oMath>
				<m:f>
					<m:num>
						<m:rad>
							<m:deg><m:r><m:t>3</m:t></m:r></m:deg>
							<m:e><m:r><m:t>x+1</m:t></m:r></m:e>
						</m:rad>
					</m:num>
					<m:den>
						<m:f>
							<m:fPr><m:type m:val="lin"/></m:fPr>
							<m:num><m:r><m:t>a</m:t></m:r></m:num>
							<m:den><m:r><m:t>b</m:t></m:r></m:den>
						</m:f>
					</m:den>
				</m:f>
				<m:r><m:t>+</m:t></m:r>
				<m:d>
					<m:dPr><m:begChr m:val="("/><m:endChr m:val=")"/></m:dPr>
					<m:e>
						<m:f>
							<m:fPr><m:type m:val="noBar"/></m:fPr>
							<m:num><m:r><m:t>n</m:t></m:r></m:num>
							<m:den><m:r><m:t>k</m:t></m:r></m:den>
						</m:f>
					</m:e>
				</m:d>
			</m:oMath>
		`;
		expect(ommlToLatex(nestedXml)).toBe("\\frac{\\sqrt[3]{x+1}}{{a}/{b}}+\\binom{n}{k}");

		const bareNoBar = `
			<m:oMath>
				<m:f>
					<m:fPr><m:type m:val="noBar"/></m:fPr>
					<m:num><m:r><m:t>p</m:t></m:r></m:num>
					<m:den><m:r><m:t>q</m:t></m:r></m:den>
				</m:f>
				<m:r><m:t>+</m:t></m:r>
				<m:f>
					<m:fPr><m:type m:val="skw"/></m:fPr>
					<m:num><m:r><m:t>u</m:t></m:r></m:num>
					<m:den><m:r><m:t>v</m:t></m:r></m:den>
				</m:f>
			</m:oMath>
		`;
		expect(ommlToLatex(bareNoBar)).toBe("{p \\atop q}+{u}/{v}");
	});

	it("handles bare matrices, Bmatrix, floor/ceiling delimiters, all accent variants, underbrace+limLow, and malformed XML safely", () => {
		const bareMatrixXml = `
			<m:oMath>
				<m:m>
					<m:mr><m:e><m:r><m:t>a</m:t></m:r></m:e><m:e><m:r><m:t>b</m:t></m:r></m:e></m:mr>
					<m:mr><m:e><m:r><m:t>c</m:t></m:r></m:e><m:e><m:r><m:t>d</m:t></m:r></m:e></m:mr>
				</m:m>
			</m:oMath>
		`;
		expect(ommlToLatex(bareMatrixXml)).toBe("\\begin{matrix} a & b \\\\ c & d \\end{matrix}");

		const braceMatrixXml = `
			<m:oMath>
				<m:d>
					<m:dPr><m:begChr m:val="{"/><m:endChr m:val="}"/></m:dPr>
					<m:e>${bareMatrixXml.replace("<m:oMath>", "").replace("</m:oMath>", "")}</m:e>
				</m:d>
			</m:oMath>
		`;
		expect(ommlToLatex(braceMatrixXml)).toBe("\\begin{Bmatrix} a & b \\\\ c & d \\end{Bmatrix}");

		const floorCeilXml = `
			<m:oMath>
				<m:d><m:dPr><m:begChr m:val="⌊"/><m:endChr m:val="⌋"/></m:dPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:d>
				<m:r><m:t>+</m:t></m:r>
				<m:d><m:dPr><m:begChr m:val="⌈"/><m:endChr m:val="⌉"/></m:dPr><m:e><m:r><m:t>y</m:t></m:r></m:e></m:d>
			</m:oMath>
		`;
		expect(ommlToLatex(floorCeilXml)).toBe("\\left\\lfloor x \\right\\rfloor+\\left\\lceil y \\right\\rceil");

		const moreAccentsXml = `
			<m:oMath>
				<m:acc><m:accPr><m:chr m:val="&#x0303;"/></m:accPr><m:e><m:r><m:t>a</m:t></m:r></m:e></m:acc>
				<m:acc><m:accPr><m:chr m:val="&#x0304;"/></m:accPr><m:e><m:r><m:t>b</m:t></m:r></m:e></m:acc>
				<m:acc><m:accPr><m:chr m:val="&#x0307;"/></m:accPr><m:e><m:r><m:t>c</m:t></m:r></m:e></m:acc>
				<m:acc><m:accPr><m:chr m:val="&#x030C;"/></m:accPr><m:e><m:r><m:t>d</m:t></m:r></m:e></m:acc>
				<m:acc><m:accPr><m:chr m:val="&#x0306;"/></m:accPr><m:e><m:r><m:t>e</m:t></m:r></m:e></m:acc>
				<m:acc><m:accPr><m:chr m:val="&#x20D6;"/></m:accPr><m:e><m:r><m:t>f</m:t></m:r></m:e></m:acc>
				<m:acc><m:accPr><m:chr m:val="&#x20E1;"/></m:accPr><m:e><m:r><m:t>g</m:t></m:r></m:e></m:acc>
				<m:acc><m:e><m:r><m:t>h</m:t></m:r></m:e></m:acc>
			</m:oMath>
		`;
		expect(ommlToLatex(moreAccentsXml)).toBe(
			"\\tilde{a}\\bar{b}\\dot{c}\\check{d}\\breve{e}\\overleftarrow{f}\\overleftrightarrow{g}\\hat{h}"
		);

		const underbraceXml = `
			<m:oMath>
				<m:limLow>
					<m:e>
						<m:groupChr>
							<m:groupChrPr><m:chr m:val="⏟"/><m:pos m:val="bot"/></m:groupChrPr>
							<m:e><m:r><m:t>x+y</m:t></m:r></m:e>
						</m:groupChr>
					</m:e>
					<m:lim><m:r><m:t>n</m:t></m:r></m:lim>
				</m:limLow>
			</m:oMath>
		`;
		expect(ommlToLatex(underbraceXml)).toBe("\\underbrace{x+y}_{n}");

		const blockSpacingEqArr = `<m:oMath><m:eqArr><m:e><m:r><m:t>a\u2588&amp;=1</m:t></m:r></m:e><m:e><m:r><m:t>b&amp;=2</m:t></m:r></m:e></m:eqArr></m:oMath>`;
		expect(ommlToLatex(blockSpacingEqArr)).toBe("\\begin{aligned} a & =1 \\\\ b & =2 \\end{aligned}");

		expect(ommlToLatex("")).toBe("");
		expect(ommlToLatex("<<<broken xml")).toBe("");
		expect(extractAllOmmlFromXml("<<<broken xml")).toEqual([]);
	});

	it("converts sSubSup, sPre, delimiters with \\middle separator, and special brackets", () => {
		const scriptsXml = `
			<m:oMath>
				<m:sSubSup>
					<m:e><m:r><m:t>T</m:t></m:r></m:e>
					<m:sub><m:r><m:t>i</m:t></m:r></m:sub>
					<m:sup><m:r><m:t>j</m:t></m:r></m:sup>
				</m:sSubSup>
				<m:r><m:t>+</m:t></m:r>
				<m:sPre>
					<m:sub><m:r><m:t>n</m:t></m:r></m:sub>
					<m:sup><m:r><m:t>k</m:t></m:r></m:sup>
					<m:e><m:r><m:t>C</m:t></m:r></m:e>
				</m:sPre>
			</m:oMath>
		`;
		expect(ommlToLatex(scriptsXml)).toBe("T_{i}^{j}+{}_{n}^{k}{C}");

		const innerProductXml = `
			<m:oMath>
				<m:d>
					<m:dPr><m:begChr m:val="⟨"/><m:sepChr m:val="|"/><m:endChr m:val="⟩"/></m:dPr>
					<m:e><m:r><m:t>u</m:t></m:r></m:e>
					<m:e><m:r><m:t>v</m:t></m:r></m:e>
				</m:d>
			</m:oMath>
		`;
		expect(ommlToLatex(innerProductXml)).toBe("\\left\\langle u \\middle| v \\right\\rangle");
	});

	it("converts accents, vectors, bars, overbraces/underbraces with limUpp/limLow, func, borderBox, and phant", () => {
		const accentsXml = `
			<m:oMath>
				<m:acc><m:accPr><m:chr m:val="&#x20D7;"/></m:accPr><m:e><m:r><m:t>F</m:t></m:r></m:e></m:acc>
				<m:r><m:t>+</m:t></m:r>
				<m:acc><m:accPr><m:chr m:val="&#x0302;"/></m:accPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:acc>
				<m:r><m:t>+</m:t></m:r>
				<m:acc><m:accPr><m:chr m:val="&#x0308;"/></m:accPr><m:e><m:r><m:t>q</m:t></m:r></m:e></m:acc>
				<m:r><m:t>+</m:t></m:r>
				<m:bar><m:barPr><m:pos m:val="bot"/></m:barPr><m:e><m:r><m:t>z</m:t></m:r></m:e></m:bar>
				<m:r><m:t>+</m:t></m:r>
				<m:bar><m:e><m:r><m:t>w</m:t></m:r></m:e></m:bar>
			</m:oMath>
		`;
		expect(ommlToLatex(accentsXml)).toBe("\\vec{F}+\\hat{x}+\\ddot{q}+\\underline{z}+\\overline{w}");

		const overbraceXml = `
			<m:oMath>
				<m:limUpp>
					<m:e>
						<m:groupChr>
							<m:groupChrPr><m:chr m:val="⏞"/><m:pos m:val="top"/></m:groupChrPr>
							<m:e><m:r><m:t>a+b+c</m:t></m:r></m:e>
						</m:groupChr>
					</m:e>
					<m:lim><m:r><m:t>3</m:t></m:r></m:lim>
				</m:limUpp>
			</m:oMath>
		`;
		expect(ommlToLatex(overbraceXml)).toBe("\\overbrace{a+b+c}^{3}");

		const funcAndBoxXml = `
			<m:oMath>
				<m:borderBox>
					<m:e>
						<m:func>
							<m:fName>
								<m:limLow>
									<m:e><m:r><m:t>lim</m:t></m:r></m:e>
									<m:lim><m:r><m:t>x→0</m:t></m:r></m:lim>
								</m:limLow>
							</m:fName>
							<m:e>
								<m:func>
									<m:fName><m:r><m:t>sin</m:t></m:r></m:fName>
									<m:e><m:r><m:t>x</m:t></m:r></m:e>
								</m:func>
							</m:e>
						</m:func>
					</m:e>
				</m:borderBox>
				<m:phant><m:e><m:r><m:t>0</m:t></m:r></m:e></m:phant>
			</m:oMath>
		`;
		expect(ommlToLatex(funcAndBoxXml)).toBe("\\boxed{\\lim_{x\\to 0}\\,\\sin\\,x}\\phantom{0}");

		const customLimXml = `
			<m:oMath>
				<m:limLow>
					<m:e><m:r><m:t>A</m:t></m:r></m:e>
					<m:lim><m:r><m:t>k</m:t></m:r></m:lim>
				</m:limLow>
			</m:oMath>
		`;
		expect(ommlToLatex(customLimXml)).toBe("\\underset{k}{A}");
	});

	it("normalizes Unicode Mathematical Alphanumeric Symbols, superscripts, and special character escaping", () => {
		const circleXml = `<m:oMath><m:r><m:t>𝑥² + 𝑦² = 𝑟²</m:t></m:r></m:oMath>`;
		expect(ommlToLatex(circleXml)).toBe("x^{2} + y^{2} = r^{2}");

		const alphaSetXml = `<m:oMath><m:r><m:t>∀𝛼 ∈ ℝ, ℒ(𝑓) ≤ 100%</m:t></m:r></m:oMath>`;
		expect(ommlToLatex(alphaSetXml)).toBe("\\forall\\alpha \\in \\mathbb{R}, \\mathcal{L}(f) \\leq 100\\%");

		const escapedXml = `<m:oMath><m:r><m:rPr><m:nor/></m:rPr><m:t>Cost $5 &amp; 10% #1_a</m:t></m:r></m:oMath>`;
		expect(ommlToLatex(escapedXml)).toBe("\\text{Cost \\$5 \\& 10\\% \\#1\\_a}");
	});

	it("unwraps mc:AlternateContent PPTX <a14:m><m:oMath> without duplicating Fallback", () => {
		const pptxSlideXml = `
			<p:sld
				xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
				xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
				xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
				xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"
				xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">
				<p:cSld>
					<p:spTree>
						<p:sp>
							<p:txBody>
								<a:p>
									<mc:AlternateContent>
										<mc:Choice Requires="a14">
											<a14:m>
												<m:oMathPara>
													<m:oMath>
														<m:r><m:t>E=m</m:t></m:r>
														<m:sSup>
															<m:e><m:r><m:t>c</m:t></m:r></m:e>
															<m:sup><m:r><m:t>2</m:t></m:r></m:sup>
														</m:sSup>
													</m:oMath>
												</m:oMathPara>
											</a14:m>
										</mc:Choice>
										<mc:Fallback>
											<a:r><a:t>E=mc2</a:t></a:r>
										</mc:Fallback>
									</mc:AlternateContent>
								</a:p>
								<a:p>
									<mc:AlternateContent>
										<mc:Choice Requires="a14">
											<a14:m>
												<m:oMath>
													<m:r><m:t>α+β=γ</m:t></m:r>
												</m:oMath>
											</a14:m>
										</mc:Choice>
										<mc:Fallback>
											<m:oMath><m:r><m:t>duplicate</m:t></m:r></m:oMath>
										</mc:Fallback>
									</mc:AlternateContent>
								</a:p>
							</p:txBody>
						</p:sp>
					</p:spTree>
				</p:cSld>
			</p:sld>
		`;

		const extracted = extractAllOmmlFromXml(pptxSlideXml);
		expect(extracted).toHaveLength(2);
		expect(extracted[0]?.display).toBe(true);
		expect(extracted[0]?.latex).toBe("E=mc^{2}");
		expect(extracted[0]?.xmlSnippet).toContain("oMathPara");
		expect(extracted[1]?.display).toBe(false);
		expect(extracted[1]?.latex).toBe("\\alpha+\\beta=\\gamma");

		// Also verify direct DOM Element conversion on <a14:m>
		const doc = new DOMParser().parseFromString(pptxSlideXml, "application/xml");
		const a14Node = doc.getElementsByTagNameNS(
			"http://schemas.microsoft.com/office/drawing/2010/main",
			"m"
		)[0];
		expect(a14Node).toBeDefined();
		if (a14Node) {
			expect(ommlElementToLatex(a14Node)).toEqual({ latex: "E=mc^{2}", display: true });
		}
	});

	it("renders upright roman sty='p' runs with \\mathrm only for Latin identifiers while keeping digits, operators, symbols, and standard functions clean", () => {
		const romanIdsXml = `
			<m:oMath>
				<m:sSup>
					<m:e><m:r><m:t>x</m:t></m:r></m:e>
					<m:sup><m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>T</m:t></m:r></m:sup>
				</m:sSup>
				<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>+</m:t></m:r>
				<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>2 + 3</m:t></m:r>
				<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>⋅</m:t></m:r>
				<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>RGB</m:t></m:r>
				<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>±α</m:t></m:r>
				<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>dx</m:t></m:r>
			</m:oMath>
		`;
		expect(ommlToLatex(romanIdsXml)).toBe("x^{\\mathrm{T}}+2 + 3\\cdot\\mathrm{RGB}\\pm\\alpha\\mathrm{dx}");

		const stdFnWithPlainStyXml = `
			<m:oMath>
				<m:func>
					<m:fName><m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>sin</m:t></m:r></m:fName>
					<m:e><m:r><m:t>x</m:t></m:r></m:e>
				</m:func>
				<m:r><m:t>+</m:t></m:r>
				<m:limLow>
					<m:e><m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>min</m:t></m:r></m:e>
					<m:lim><m:r><m:t>k</m:t></m:r></m:lim>
				</m:limLow>
			</m:oMath>
		`;
		expect(ommlToLatex(stdFnWithPlainStyXml)).toBe("\\sin\\,x+\\min_{k}");

		const explicitRomanScrXml = `
			<m:oMath>
				<m:r><m:rPr><m:scr m:val="roman"/><m:sty m:val="p"/></m:rPr><m:t>max</m:t></m:r>
				<m:r><m:rPr><m:sty m:val="p"/></m:rPr><m:t>ℝ</m:t></m:r>
			</m:oMath>
		`;
		expect(ommlToLatex(explicitRomanScrXml)).toBe("\\mathrm{max}\\mathbb{R}");
	});

	it("combines scr and sty run properties cleanly without duplicating redundant bold on double-struck", () => {
		const combinedStylesXml = `
			<m:oMath>
				<m:r><m:rPr><m:scr m:val="sans-serif"/><m:sty m:val="b"/></m:rPr><m:t>A</m:t></m:r>
				<m:r><m:t>+</m:t></m:r>
				<m:r><m:rPr><m:scr m:val="script"/><m:sty m:val="bi"/></m:rPr><m:t>F</m:t></m:r>
				<m:r><m:t>+</m:t></m:r>
				<m:r><m:rPr><m:scr m:val="double-struck"/><m:sty m:val="b"/></m:rPr><m:t>R</m:t></m:r>
				<m:r><m:t>+</m:t></m:r>
				<m:r><m:rPr><m:scr m:val="double-struck"/><m:sty m:val="p"/></m:rPr><m:t>N</m:t></m:r>
				<m:r><m:t>+</m:t></m:r>
				<m:r><m:rPr><m:scr m:val="fraktur"/></m:rPr><m:t>g</m:t></m:r>
				<m:r><m:t>+</m:t></m:r>
				<m:r><m:rPr><m:sty m:val="b"/></m:rPr><m:t>v</m:t></m:r>
			</m:oMath>
		`;
		expect(ommlToLatex(combinedStylesXml)).toBe(
			"\\mathbf{\\mathsf{A}}+\\boldsymbol{\\mathcal{F}}+\\mathbb{R}+\\mathbb{N}+\\mathfrak{g}+\\mathbf{v}"
		);
	});

	it("emits \\limits and \\nolimits for explicit naryPr limLoc only when limits are present", () => {
		const undOvrSumXml = `
			<m:oMath>
				<m:nary>
					<m:naryPr><m:chr m:val="∑"/><m:limLoc m:val="undOvr"/></m:naryPr>
					<m:sub><m:r><m:t>i=1</m:t></m:r></m:sub>
					<m:sup><m:r><m:t>n</m:t></m:r></m:sup>
					<m:e><m:sSub><m:e><m:r><m:t>x</m:t></m:r></m:e><m:sub><m:r><m:t>i</m:t></m:r></m:sub></m:sSub></m:e>
				</m:nary>
			</m:oMath>
		`;
		expect(ommlToLatex(undOvrSumXml)).toBe("\\sum\\limits_{i=1}^{n} x_{i}");

		const subSupIntXml = `
			<m:oMath>
				<m:nary>
					<m:naryPr><m:chr m:val="∫"/><m:limLoc m:val="subSup"/></m:naryPr>
					<m:sub><m:r><m:t>0</m:t></m:r></m:sub>
					<m:sup><m:r><m:t>1</m:t></m:r></m:sup>
					<m:e><m:r><m:t>f(x)dx</m:t></m:r></m:e>
				</m:nary>
			</m:oMath>
		`;
		expect(ommlToLatex(subSupIntXml)).toBe("\\int\\nolimits_{0}^{1} f(x)dx");

		const hiddenLimitsXml = `
			<m:oMath>
				<m:nary>
					<m:naryPr>
						<m:chr m:val="∑"/>
						<m:limLoc m:val="undOvr"/>
						<m:subHide m:val="1"/>
						<m:supHide m:val="1"/>
					</m:naryPr>
					<m:sub><m:r><m:t>i=1</m:t></m:r></m:sub>
					<m:sup><m:r><m:t>n</m:t></m:r></m:sup>
					<m:e><m:r><m:t>a</m:t></m:r></m:e>
				</m:nary>
			</m:oMath>
		`;
		expect(ommlToLatex(hiddenLimitsXml)).toBe("\\sum a");

		const absentLimitsXml = `
			<m:oMath>
				<m:nary>
					<m:naryPr><m:chr m:val="∫"/><m:limLoc m:val="subSup"/></m:naryPr>
					<m:e><m:r><m:t>f(x)dx</m:t></m:r></m:e>
				</m:nary>
			</m:oMath>
		`;
		expect(ommlToLatex(absentLimitsXml)).toBe("\\int f(x)dx");
	});
});

describe("Hancom HWP / HWPX Equation to LaTeX converter", () => {
	it("groups the full base of nested powers in HWP and OMML", () => {
		expect(hwpEquationToLatex("{{x+y}^2}^3")).toBe("{{x+y}^{2}}^{3}");
		const xml = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">' +
			"<m:sSup><m:e><m:sSup><m:e><m:r><m:t>x+y</m:t></m:r></m:e>" +
			"<m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:e>" +
			"<m:sup><m:r><m:t>3</m:t></m:r></m:sup></m:sSup></m:oMath>";
		expect(ommlToLatex(xml)).toBe("{{x+y}^{2}}^{3}");
	});

	it("wraps single-line HWP alignment markers and leaves nested alignment scoped", () => {
		expect(hwpEquationToLatex("x &= 1")).toBe("\\begin{aligned} x & = 1 \\end{aligned}");
		expect(hwpEquationToLatex("{x & y}")).not.toContain("\\begin{aligned}");
	});

	it("converts the quadratic formula with OVER, +-, SQRT, and superscripts", () => {
		expect(hwpEquationToLatex("{ -b +- SQRT { b^2 - 4ac } } OVER { 2a }")).toBe(
			"\\frac{-b \\pm \\sqrt{b^{2} - 4ac}}{2a}"
		);
	});

	it("converts the Gaussian definite integral with FROM/TO, INF, and fraction", () => {
		expect(
			hwpEquationToLatex("INT FROM {0} TO {INF} e^{-x^2} dx = {SQRT {pi}} OVER {2}")
		).toBe("\\int_{0}^{\\infty} e^{-x^{2}} dx = \\frac{\\sqrt{\\pi}}{2}");
	});

	it("converts PMATRIX, MATRIX, BMATRIX, DMATRIX, CASES, and PILE environments", () => {
		expect(hwpEquationToLatex("PMATRIX { 1 & 2 # 3 & 4 }")).toBe(
			"\\begin{pmatrix} 1 & 2 \\\\ 3 & 4 \\end{pmatrix}"
		);
		expect(hwpEquationToLatex("BMATRIX { a & b # c & d }")).toBe(
			"\\begin{bmatrix} a & b \\\\ c & d \\end{bmatrix}"
		);
		expect(hwpEquationToLatex("DMATRIX { 1 & 0 # 0 & 1 }")).toBe(
			"\\begin{vmatrix} 1 & 0 \\\\ 0 & 1 \\end{vmatrix}"
		);
		expect(hwpEquationToLatex("CASES { x^2 & x >= 0 # -x & x < 0 }")).toBe(
			"\\begin{cases} x^{2} & x \\geq 0 \\\\ -x & x < 0 \\end{cases}"
		);
		expect(hwpEquationToLatex("LPILE { a # b # c }")).toBe(
			"\\begin{array}{l} a \\\\ b \\\\ c \\end{array}"
		);
	});

	it("converts limits with arrow notation and proper OVER precedence", () => {
		expect(hwpEquationToLatex("LIM FROM {x -> 0} {sin x} OVER {x} = 1")).toBe(
			"\\lim_{x \\to 0} \\frac{\\sin x}{x} = 1"
		);
	});

	it("supports both postfix and prefix accents and SUP/SUB keywords", () => {
		expect(hwpEquationToLatex("{x} HAT")).toBe("\\hat{x}");
		expect(hwpEquationToLatex("HAT {x}")).toBe("\\hat{x}");
		expect(hwpEquationToLatex("a SUP 2 + b SUB i")).toBe("a^{2} + b_{i}");
		expect(hwpEquationToLatex("x VEC + {y} BAR + DOT z + DDOT w + TILDE u")).toBe(
			"\\vec{x} + \\bar{y} + \\dot{z} + \\ddot{w} + \\tilde{u}"
		);
		expect(hwpEquationToLatex("UNDER {a + b} + BOX {E = mc^2} + DYAD v + ARCH {AB}")).toBe(
			"\\underline{a + b} + \\boxed{E = mc^{2}} + \\overleftrightarrow{v} + \\overset{\\frown}{AB}"
		);
	});

	it("converts quoted Korean literal text into \\text{...} with proper escaping", () => {
		expect(hwpEquationToLatex('"단위: m/s"')).toBe("\\text{단위: m/s}");
		expect(hwpEquationToLatex('v = {d} OVER {t} ~ "단위: m/s (100%)"')).toBe(
			"v = \\frac{d}{t}\\,\\text{단위: m/s (100\\%)}"
		);
	});

	it("converts multi-line top-level # equations into aligned environment", () => {
		expect(hwpEquationToLatex("x + y = 5 # 2x - y = 1")).toBe(
			"\\begin{aligned} x + y = 5 \\\\ 2x - y = 1 \\end{aligned}"
		);
	});

	it("converts nth roots (OF and two-group syntax), ATOP, CHOOSE, and n-ary sums/integrals", () => {
		expect(hwpEquationToLatex("SQRT 3 OF { x + 1 } + SQRT { n } { y }")).toBe(
			"\\sqrt[3]{x + 1} + \\sqrt[n]{y}"
		);
		expect(hwpEquationToLatex("{ n } CHOOSE { k } = { n! } OVER { k!(n-k)! }")).toBe(
			"\\binom{n}{k} = \\frac{n!}{k!(n-k)!}"
		);
		expect(hwpEquationToLatex("{ a } ATOP { b }")).toBe("{a \\atop b}");
		expect(hwpEquationToLatex("SUM FROM { i=1 } TO { n } x_i + OINT + DINT + TINT + PROD")).toBe(
			"\\sum_{i=1}^{n} x_{i} + \\oint + \\iint + \\iiint + \\prod"
		);
	});

	it("converts LEFT/RIGHT delimiters including curly braces and invisible NONE/.", () => {
		expect(hwpEquationToLatex("LEFT ( {a} OVER {b} RIGHT ) ^ 2")).toBe(
			"\\left( \\frac{a}{b} \\right)^{2}"
		);
		expect(hwpEquationToLatex("LEFT { x | x > 0 RIGHT }")).toBe("\\left\\{ x | x > 0 \\right\\}");
		expect(hwpEquationToLatex("LEFT NONE {dy} OVER {dx} RIGHT | _ {x=0}")).toBe(
			"\\left. \\frac{dy}{dx} \\right|_{x=0}"
		);
	});

	it("distinguishes Greek letter case while remaining case-insensitive for keywords", () => {
		expect(hwpEquationToLatex("alpha + DELTA + Delta + delta + OMEGA + Omega + phi + varphi")).toBe(
			"\\alpha + \\Delta + \\Delta + \\delta + \\Omega + \\Omega + \\phi + \\varphi"
		);
		expect(hwpEquationToLatex("sqrt { x } over { 2 }")).toBe("\\frac{\\sqrt{x}}{2}");
	});

	it("maps operators, arrows, spaces (~ and `), and formatting commands cleanly", () => {
		expect(
			hwpEquationToLatex(
				"a != b <=> c <= d => e >= f <-> g TIMES h CDOT k DIV m +- n -+ p"
			)
		).toBe(
			"a \\neq b \\Leftrightarrow c \\leq d \\Rightarrow e \\geq f \\leftrightarrow g \\times h \\cdot k \\div m \\pm n \\mp p"
		);
		expect(
			hwpEquationToLatex("PARTIAL f OVER PARTIAL x + NABLA g + f PRIME ~ x ` y + RM {sin} + BOLD {A} + SCALE 80 {z}")
		).toBe(
			"\\frac{\\partial f}{\\partial x} + \\nabla g + f'\\,x\\;y + \\mathrm{sin} + \\mathbf{A} + z"
		);
		expect(hwpEquationToLatex("x LEQ y RARROW z GEQ 0")).toBe("x \\leq y \\to z \\geq 0");
	});

	it("handles braced fractions followed by factors, COLOR/IT/PILE, UNION/INTER dual ops, and empty/malformed scripts safely", () => {
		expect(hwpEquationToLatex("{1} OVER {2} m v^2")).toBe("\\frac{1}{2} m v^{2}");
		expect(hwpEquationToLatex("COLOR {red} {x + 1} + IT {y}")).toBe(
			"\\color{red}{x + 1} + \\mathit{y}"
		);
		expect(hwpEquationToLatex("PILE { a # b } + RPILE { c # d }")).toBe(
			"\\begin{array}{c} a \\\\ b \\end{array} + \\begin{array}{r} c \\\\ d \\end{array}"
		);
		expect(hwpEquationToLatex("A UNION B + UNION FROM {i=1} TO {n} A_i")).toBe(
			"A \\cup B + \\bigcup_{i=1}^{n} A_{i}"
		);
		expect(hwpEquationToLatex("A INTER B + INTER FROM {i=1} TO {n} A_i")).toBe(
			"A \\cap B + \\bigcap_{i=1}^{n} A_{i}"
		);
		expect(hwpEquationToLatex("   ")).toBe("");
		expect(hwpEquationToLatex("LEFT ( x + 1")).toBe("\\left( x + 1 \\right.");
	});
});

describe("Obsidian interactive math widget & OLE fallback", () => {
	const originalClipboard = navigator.clipboard;

	afterEach(() => {
		vi.useRealTimers();
		Object.defineProperty(navigator, "clipboard", {
			value: originalClipboard,
			configurable: true,
			writable: true,
		});
	});

	it("formats inline and display LaTeX strings for clipboard export", () => {
		expect(formatLatexForClipboard("  E = mc^{2} ", false)).toBe("$E = mc^{2}$");
		expect(formatLatexForClipboard("  \\frac{a}{b} ", true)).toBe("$$\n\\frac{a}{b}\n$$");
	});

	it("renders semantic fallback in headless JSDOM and copies inline $...$ on click", async () => {
		const writeText = vi.fn().mockResolvedValue(undefined);
		Object.defineProperty(navigator, "clipboard", {
			value: { writeText },
			configurable: true,
			writable: true,
		});

		vi.useFakeTimers();
		const onCopied = vi.fn();
		const widget = createMathWidget({
			latex: "a^{2} + b^{2} = c^{2}",
			display: false,
			enableClickCopy: true,
			tooltipText: "Copy equation LaTeX",
			onCopied,
		});

		expect(widget.tagName).toBe("SPAN");
		expect(widget.classList.contains("ne-math-widget")).toBe(true);
		expect(widget.classList.contains("ne-math-inline")).toBe(true);
		expect(widget.tabIndex).toBe(0);
		expect(widget.getAttribute("role")).toBe("button");
		expect(widget.getAttribute("title")).toBe("Copy equation LaTeX");

		const fallback = widget.querySelector(".ne-math-fallback");
		expect(fallback).not.toBeNull();
		expect(fallback?.getAttribute("data-latex")).toBe("a^{2} + b^{2} = c^{2}");
		expect(fallback?.textContent).toBe("a^{2} + b^{2} = c^{2}");

		widget.click();
		await Promise.resolve();
		await Promise.resolve();

		expect(writeText).toHaveBeenCalledTimes(1);
		expect(writeText).toHaveBeenCalledWith("$a^{2} + b^{2} = c^{2}$");
		expect(onCopied).toHaveBeenCalledWith("$a^{2} + b^{2} = c^{2}$");
		expect(widget.classList.contains("ne-math-copied")).toBe(true);

		vi.advanceTimersByTime(1600);
		expect(widget.classList.contains("ne-math-copied")).toBe(false);
	});

	it("copies block $$\\n...\\n$$ on Enter and Space keyboard activation", async () => {
		const writeText = vi.fn().mockResolvedValue(undefined);
		Object.defineProperty(navigator, "clipboard", {
			value: { writeText },
			configurable: true,
			writable: true,
		});

		const onCopied = vi.fn();
		const widget = createMathWidget({
			latex: "\\int_{0}^{\\infty} e^{-x^{2}} dx",
			display: true,
			onCopied,
		});

		expect(widget.tagName).toBe("DIV");
		expect(widget.classList.contains("ne-math-block")).toBe(true);

		widget.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
		await Promise.resolve();
		await Promise.resolve();

		expect(writeText).toHaveBeenNthCalledWith(1, "$$\n\\int_{0}^{\\infty} e^{-x^{2}} dx\n$$");

		widget.dispatchEvent(new KeyboardEvent("keydown", { key: " ", bubbles: true }));
		await Promise.resolve();
		await Promise.resolve();

		expect(writeText).toHaveBeenCalledTimes(2);
		expect(onCopied).toHaveBeenCalledTimes(2);
	});

	it("batches finishRenderMath() once across multiple rendered widgets and falls back if renderMath throws", async () => {
		const finishRenderMath = vi.fn().mockResolvedValue(undefined);
		const renderMath = vi.fn((latex: string, display: boolean) => {
			const el = document.createElement("mjx-container");
			el.setAttribute("data-display", String(display));
			el.textContent = latex;
			return el;
		});

		const w1 = createMathWidget({
			latex: "x + 1",
			display: false,
			mathRenderer: { renderMath, finishRenderMath },
		});
		const w2 = createMathWidget({
			latex: "y + 2",
			display: true,
			mathRenderer: { renderMath, finishRenderMath },
		});

		expect(w1.querySelector("mjx-container")?.textContent).toBe("x + 1");
		expect(w2.querySelector("mjx-container")?.textContent).toBe("y + 2");
		expect(finishRenderMath).toHaveBeenCalledTimes(0);

		await Promise.resolve();
		expect(finishRenderMath).toHaveBeenCalledTimes(1);

		const throwingWidget = createMathWidget({
			latex: "z^{3}",
			display: false,
			mathRenderer: {
				renderMath: () => {
					throw new Error("MathJax unavailable");
				},
			},
		});
		expect(throwingWidget.querySelector(".ne-math-fallback")?.textContent).toBe("z^{3}");
	});

	it("respects enableClickCopy: false without attaching interactive copy handlers", async () => {
		const writeText = vi.fn().mockResolvedValue(undefined);
		Object.defineProperty(navigator, "clipboard", {
			value: { writeText },
			configurable: true,
			writable: true,
		});

		const widget = createMathWidget({
			latex: "x = 1",
			display: false,
			enableClickCopy: false,
		});
		expect(widget.getAttribute("role")).toBe("math");
		expect(widget.querySelector(".ne-math-copy-badge")).toBeNull();

		widget.click();
		await Promise.resolve();
		expect(writeText).not.toHaveBeenCalled();
	});

	it("extracts embedded TeX from OLE streams and enforces safe fallback previews", () => {
		const bytes = new TextEncoder().encode("MTEF\x00% MathType!Translator! \\[\\frac{1}{2}\\]\x00");
		expect(extractOleEquationLatex(bytes)).toBe("\\frac{1}{2}");

		const opaqueBinary = new Uint8Array([0x05, 0x01, 0x00, 0x03, 0xff, 0xfe, 0x80]);
		expect(extractOleEquationLatex(opaqueBinary)).toBeNull();

		expect(isSafePreviewImageUrl("data:image/png;base64,iVBORw0KGgo=")).toBe(true);
		expect(isSafePreviewImageUrl("blob:app://obsidian.md/1234")).toBe(true);
		expect(isSafePreviewImageUrl("https://evil.example/tracker.png")).toBe(false);
		expect(isSafePreviewImageUrl("data:image/svg+xml;base64,PHN2Zz48L3N2Zz4=")).toBe(false);

		const imgFallback = createOleEquationFallbackWidget({
			previewImageUrl: "data:image/png;base64,iVBORw0KGgo=",
			altText: "Equation 1",
			progId: "Equation.3",
		});
		expect(imgFallback.classList.contains("ne-math-ole-fallback")).toBe(true);
		expect(imgFallback.getAttribute("data-ole-progid")).toBe("Equation.3");
		expect(imgFallback.querySelector("img.ne-math-ole-preview")).not.toBeNull();

		const blockedFallback = createOleEquationFallbackWidget({
			previewImageUrl: "https://tracker.invalid/eq.png",
			altText: "Legacy formula",
		});
		expect(blockedFallback.querySelector("img")).toBeNull();
		expect(blockedFallback.querySelector(".ne-math-ole-placeholder")?.textContent).toBe(
			"Legacy formula"
		);

		const upgradedWidget = createOleEquationFallbackWidget({
			latex: "a + b",
			display: false,
		});
		expect(upgradedWidget.getAttribute("data-latex")).toBe("a + b");
	});
});
