import {
	parsePpt,
	PptError,
	renderSlideSvg,
	type ParsedPptDocument,
	type PptShape,
	type TextFrame,
} from "@file-viewer/ppt";
import DOMPurify from "dompurify";
import {
	CorruptedDocumentError,
	createEmptySanitizationReport,
	PasswordRequiredError,
} from "../../contracts/types";
import { makeEl, toUint8Array } from "../../utils/dom";
import { parseSvgNode } from "../../utils/ooxml-helpers";
import type { LoadedPptDeck, PptLoadOptions, PptSlideModel } from "./pptx-loader";

function extractTextFrameLines(frame: TextFrame | undefined): string[] {
	if (!frame) return [];
	return frame.paragraphs
		.map((p) => p.runs.map((r) => r.text).join("").trim())
		.filter(Boolean);
}

function collectShapeText(shapes: readonly PptShape[], out: string[]): void {
	for (const shape of shapes) {
		if (shape.text) out.push(...extractTextFrameLines(shape.text));
		if (shape.wordArt?.text.trim()) out.push(shape.wordArt.text.trim());
		if (shape.children?.length) collectShapeText(shape.children, out);
	}
}

function sanitizeAndParseSvg(svgMarkup: string, doc: Document): HTMLElement {
	const wrapper = makeEl(doc, "div", "ne-ppt-legacy-svg-host");
	const sanitized = DOMPurify.sanitize(svgMarkup, {
		USE_PROFILES: { svg: true, svgFilters: true },
		FORBID_TAGS: ["script", "foreignObject"],
	});
	const imported = parseSvgNode(sanitized, doc);
	if (imported) {
		imported.classList.add("ne-ppt-legacy-svg");
		wrapper.appendChild(imported);
	}
	return wrapper;
}

export async function loadLegacyPptDeck(
	input: ArrayBuffer | Uint8Array,
	options: PptLoadOptions
): Promise<LoadedPptDeck> {
	const rawBytes = toUint8Array(input);
	let password = options.password;

	const tryParse = (pwd?: string): ParsedPptDocument => {
		try {
			return parsePpt(rawBytes, pwd !== undefined ? { password: pwd } : undefined);
		} catch (error) {
			if (
				error instanceof PptError &&
				(error.code === "ENCRYPTED_PPT" || /encrypt|password/i.test(error.code) || /password|encrypted/i.test(error.message))
			) {
				throw new PasswordRequiredError("ppt", pwd !== undefined ? "incorrect" : "missing", error.message);
			}
			throw new CorruptedDocumentError(
				error instanceof Error ? error.message : "Failed to parse legacy .ppt document.",
				"ppt",
				error
			);
		}
	};

	let pptDoc: ParsedPptDocument;
	try {
		pptDoc = tryParse(password);
	} catch (error) {
		if (error instanceof PasswordRequiredError && password === undefined && options.requestPassword) {
			const prompted = await options.requestPassword("missing");
			if (prompted === null) throw error;
			password = prompted;
			pptDoc = tryParse(password);
		} else {
			throw error;
		}
	}

	const slides: PptSlideModel[] = pptDoc.slides.map((slide, idx) => {
		const slideNumber = idx + 1;
		const lines: string[] = [];
		collectShapeText(slide.shapes, lines);
		const notesLines = (slide.notes ?? []).flatMap((f) => extractTextFrameLines(f));
		return {
			index: idx,
			slideNumber,
			title: slide.name?.trim() || lines[0]?.slice(0, 80) || `Slide ${slideNumber}`,
			bodyText: lines.join("\n").trim(),
			speakerNotes: notesLines.join("\n").trim(),
			equations: [],
			mathPlaceholders: new Map(),
		};
	});

	return {
		kind: "ppt",
		width: pptDoc.size.width || 960,
		height: pptDoc.size.height || 720,
		slides,
		sanitizationReport: createEmptySanitizationReport(),
		renderSlideElement: (slideIndex, doc) => {
			if (slideIndex < 0 || slideIndex >= pptDoc.slides.length) {
				return { element: makeEl(doc, "div", "ne-ppt-empty-slide", "Slide not found."), ready: Promise.resolve(), dispose: () => {} };
			}
			return { element: sanitizeAndParseSvg(renderSlideSvg(pptDoc, slideIndex), doc), ready: Promise.resolve(), dispose: () => {} };
		},
		disposeDeck: () => {},
	};
}
