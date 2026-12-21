import {
	Prec,
	RangeSetBuilder,
	StateField,
	type EditorSelection,
	type EditorState,
	type Extension,
	type Transaction,
} from "@codemirror/state";
import { Decoration, EditorView, WidgetType, type DecorationSet } from "@codemirror/view";
import { editorInfoField, editorLivePreviewField, type TFile } from "obsidian";
import { isOfficeExtension, type ViewerThemeMode } from "../contracts/types";
import { getEnabledExtensions } from "../settings";
import { findOfficeEmbedSpansInMarkdown, type OfficeEmbedSpan } from "./embed-parser";
import { EmbedCardController, type EmbedHostContext } from "./embed-renderer";

const controllersByDom = new WeakMap<HTMLElement, EmbedCardController>();

function selectionOverlapsEmbedSpan(selection: EditorSelection, span: OfficeEmbedSpan): boolean {
	const checkFrom = span.isStandaloneLine ? span.lineFrom : span.from;
	const checkTo = span.isStandaloneLine ? span.lineTo : span.to;
	for (const range of selection.ranges) {
		if (range.from <= checkTo && range.to >= checkFrom) {
			return true;
		}
	}
	return false;
}

function isInteractiveEmbedTarget(target: EventTarget | null): boolean {
	if (!target || !(target instanceof Element)) {
		return false;
	}
	return Boolean(
		target.closest(
			".ne-embed-open-btn, .ne-embed-body, button, a, input, .ne-math-interactive, .ne-hwp-equation-chip"
		)
	);
}

export class NeOfficeEmbedWidget extends WidgetType {
	readonly filePath: string;
	readonly rawSubpath: string;
	readonly alias: string;
	readonly sourcePath: string;
	readonly mtime: number;
	readonly size: number;
	readonly themeMode: ViewerThemeMode;

	private readonly host: EmbedHostContext;
	private readonly file: TFile;

	constructor(options: {
		host: EmbedHostContext;
		file: TFile;
		sourcePath: string;
		rawSubpath: string;
		alias: string;
	}) {
		super();
		this.host = options.host;
		this.file = options.file;
		this.filePath = options.file.path;
		this.rawSubpath = options.rawSubpath;
		this.alias = options.alias;
		this.sourcePath = options.sourcePath;
		this.mtime = options.file.stat?.mtime ?? 0;
		this.size = options.file.stat?.size ?? 0;
		this.themeMode = options.host.settings.defaultThemeMode;
	}

	override eq(other: WidgetType): boolean {
		if (!(other instanceof NeOfficeEmbedWidget)) {
			return false;
		}
		return (
			this.filePath === other.filePath &&
			this.rawSubpath === other.rawSubpath &&
			this.alias === other.alias &&
			this.sourcePath === other.sourcePath &&
			this.mtime === other.mtime &&
			this.size === other.size &&
			this.themeMode === other.themeMode
		);
	}

	override toDOM(view: EditorView): HTMLElement {
		const controller = new EmbedCardController({
			host: this.host,
			file: this.file,
			sourcePath: this.sourcePath,
			rawSubpath: this.rawSubpath,
			alias: this.alias,
			ownerDocument: view.dom.ownerDocument,
			lazy: true,
		});
		controller.cardEl.classList.add("ne-embed-card--live-preview");
		controllersByDom.set(controller.cardEl, controller);
		controller.start();
		return controller.cardEl;
	}

	override destroy(dom: HTMLElement): void {
		const controller = controllersByDom.get(dom);
		if (controller) {
			controller.destroy();
			controllersByDom.delete(dom);
		}
	}

	override ignoreEvent(event: Event): boolean {
		return isInteractiveEmbedTarget(event.target);
	}
}

function getLivePreviewFlag(state: EditorState): boolean | undefined {
	if (!editorLivePreviewField) {
		return undefined;
	}
	return state.field(editorLivePreviewField, false);
}

function getSourcePathFromState(state: EditorState): string {
	if (!editorInfoField) {
		return "";
	}
	const info = state.field(editorInfoField, false);
	return info?.file?.path ?? "";
}

export function buildLivePreviewEmbedDecorations(
	state: EditorState,
	host: EmbedHostContext
): DecorationSet {
	// Strictly disable inline replacement in Source mode (when editorLivePreviewField === false).
	const isLivePreview = getLivePreviewFlag(state);
	if (isLivePreview === false) {
		return Decoration.none;
	}

	const docText = state.doc.toString();
	if (!docText.includes("![[")) {
		return Decoration.none;
	}

	const spans = findOfficeEmbedSpansInMarkdown(docText);
	if (spans.length === 0) {
		return Decoration.none;
	}

	const sourcePath = getSourcePathFromState(state);
	const enabledExtensions = new Set(getEnabledExtensions(host.settings));
	const builder = new RangeSetBuilder<Decoration>();

	for (const span of spans) {
		if (selectionOverlapsEmbedSpan(state.selection, span)) {
			continue;
		}

		const targetFile = host.app.metadataCache.getFirstLinkpathDest(
			span.parsed.linkpath,
			sourcePath
		);
		if (!targetFile) {
			continue;
		}

		const ext = targetFile.extension.toLowerCase();
		if (
			!isOfficeExtension(ext) ||
			!enabledExtensions.has(ext) ||
			!host.registry.hasAdapterForExtension(ext)
		) {
			continue;
		}

		const widget = new NeOfficeEmbedWidget({
			host,
			file: targetFile,
			sourcePath,
			rawSubpath: span.parsed.subpath,
			alias: span.parsed.alias,
		});

		builder.add(
			span.from,
			span.to,
			Decoration.replace({
				widget,
			})
		);
	}

	return builder.finish();
}

/**
 * CodeMirror 6 extension rendering supported Office, Hangul, and TIFF `![[...]]` embeds inline
 * in Live Preview whenever the editor cursor/selection does not overlap the embed span.
 */
export function createLivePreviewEmbedExtension(host: EmbedHostContext): Extension {
	const embedField = StateField.define<DecorationSet>({
		create(state: EditorState): DecorationSet {
			return buildLivePreviewEmbedDecorations(state, host);
		},
		update(decorations: DecorationSet, tr: Transaction): DecorationSet {
			const prevLive = getLivePreviewFlag(tr.startState);
			const nextLive = getLivePreviewFlag(tr.state);
			if (tr.docChanged || Boolean(tr.selection) || prevLive !== nextLive) {
				return buildLivePreviewEmbedDecorations(tr.state, host);
			}
			return decorations;
		},
		provide: (field) => EditorView.decorations.from(field),
	});

	return Prec.high(embedField);
}
