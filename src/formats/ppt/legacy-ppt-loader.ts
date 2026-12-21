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
import type { LoadedPptDeck, PptLoadOptions, PptSlideModel } from "./pptx-loader";

function extractTextFrameLines(frame: TextFrame | undefined): string[] {
	if (!frame) {
		return [];
	}
	const lines: string[] = [];
	for (const para of frame.paragraphs) {
		const text = para.runs
			.map((run) => run.text)
			.join("")
			.trim();
		if (text) {
			lines.push(text);
		}
	}
	return lines;
}

function collectShapeText(shapes: readonly PptShape[], out: string[]): void {
	for (const shape of shapes) {
		if (shape.text) {
			out.push(...extractTextFrameLines(shape.text));
		}
		if (shape.wordArt?.text) {
			const trimmed = shape.wordArt.text.trim();
			if (trimmed) {
				out.push(trimmed);
			}
		}
		if (shape.children && shape.children.length > 0) {
			collectShapeText(shape.children, out);
		}
	}
}

function sanitizeAndParseSvg(svgMarkup: string, doc: Document): HTMLElement {
	const wrapper = doc.createElement("div");
	wrapper.classList.add("ne-ppt-legacy-svg-host");

	const sanitized = DOMPurify.sanitize(svgMarkup, {
		USE_PROFILES: { svg: true, svgFilters: true },
		FORBID_TAGS: ["script", "foreignObject"],
	});

	const parsed = new DOMParser().parseFromString(sanitized, "image/svg+xml");
	const svgRoot = parsed.documentElement;
	if (svgRoot && svgRoot.localName.toLowerCase() === "svg") {
		const imported = doc.importNode(svgRoot, true);
		imported.classList.add("ne-ppt-legacy-svg");
		wrapper.appendChild(imported);
	}
	return wrapper;
}

/**
 * Loads legacy PowerPoint 97-2003 binary `.ppt` presentations via `@file-viewer/ppt@1.0.2`,
 * translating `'ENCRYPTED_PPT'` errors into `PasswordRequiredError`.
 */
export async function loadLegacyPptDeck(
	input: ArrayBuffer | Uint8Array,
	options: PptLoadOptions
): Promise<LoadedPptDeck> {
	const rawBytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	let password = options.password;

	const tryParse = (pwd?: string): ParsedPptDocument => {
		try {
			return parsePpt(rawBytes, pwd !== undefined ? { password: pwd } : undefined);
		} catch (error) {
			if (error instanceof PptError) {
				if (
					error.code === "ENCRYPTED_PPT" ||
					/encrypt|password/i.test(error.code) ||
					/password|encrypted/i.test(error.message)
				) {
					throw new PasswordRequiredError(
						"ppt",
						pwd !== undefined ? "incorrect" : "missing",
						error.message
					);
				}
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
			if (prompted !== null) {
				password = prompted;
				pptDoc = tryParse(password);
			} else {
				throw error;
			}
		} else {
			throw error;
		}
	}

	const slides: PptSlideModel[] = pptDoc.slides.map((slide, idx) => {
		const slideNumber = idx + 1;
		const lines: string[] = [];
		collectShapeText(slide.shapes, lines);

		const notesLines: string[] = [];
		if (slide.notes) {
			for (const frame of slide.notes) {
				notesLines.push(...extractTextFrameLines(frame));
			}
		}

		const title = slide.name?.trim() || lines[0]?.slice(0, 80) || `Slide ${slideNumber}`;
		return {
			index: idx,
			slideNumber,
			title,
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
				const empty = doc.createElement("div");
				empty.classList.add("ne-ppt-empty-slide");
				empty.textContent = "Slide not found.";
				return { element: empty, ready: Promise.resolve(), dispose: () => {} };
			}
			const svgString = renderSlideSvg(pptDoc, slideIndex);
			const element = sanitizeAndParseSvg(svgString, doc);
			return {
				element,
				ready: Promise.resolve(),
				dispose: () => {},
			};
		},
		disposeDeck: () => {
			// Legacy SVG renders do not retain external handles.
		},
	};
}
