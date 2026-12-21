import {
	MarkdownRenderChild,
	type MarkdownPostProcessor,
	type MarkdownPostProcessorContext,
} from "obsidian";
import { isOfficeExtension } from "../contracts/types";
import { getEnabledExtensions } from "../settings";
import { parseOfficeEmbedLink } from "./embed-parser";
import { EmbedCardController, type EmbedHostContext } from "./embed-renderer";

class OfficeEmbedRenderChild extends MarkdownRenderChild {
	private readonly controller: EmbedCardController;

	constructor(containerEl: HTMLElement, controller: EmbedCardController) {
		super(containerEl);
		this.controller = controller;
	}

	override onload(): void {
		this.controller.start();
	}

	override onunload(): void {
		this.controller.destroy();
	}
}

function collectInternalEmbeds(rootEl: HTMLElement): HTMLElement[] {
	const results: HTMLElement[] = [];
	if (rootEl.classList.contains("internal-embed")) {
		results.push(rootEl);
	}
	const nested = rootEl.querySelectorAll<HTMLElement>(".internal-embed");
	for (let i = 0; i < nested.length; i += 1) {
		const el = nested[i];
		if (el) {
			results.push(el);
		}
	}
	return results;
}

/**
 * Reading View markdown post-processor that detects `.internal-embed` elements pointing to
 * supported Office, Hangul, or TIFF files and mounts lazy IntersectionObserver-hydrated cards.
 */
export function createOfficeEmbedPostProcessor(host: EmbedHostContext): MarkdownPostProcessor {
	return (el: HTMLElement, ctx: MarkdownPostProcessorContext): void => {
		const embedEls = collectInternalEmbeds(el);
		if (embedEls.length === 0) {
			return;
		}

		const enabledExtensions = new Set(getEnabledExtensions(host.settings));

		for (const embedEl of embedEls) {
			if (
				embedEl.getAttribute("data-ne-office-embed-mounted") === "true" ||
				embedEl.querySelector(".ne-embed-card")
			) {
				continue;
			}

			const rawSrc =
				embedEl.getAttribute("src") ??
				embedEl.getAttribute("data-src") ??
				"";
			if (!rawSrc.trim()) {
				continue;
			}

			const parsed = parseOfficeEmbedLink(rawSrc);
			if (!parsed.linkpath) {
				continue;
			}

			const targetFile = host.app.metadataCache.getFirstLinkpathDest(
				parsed.linkpath,
				ctx.sourcePath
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

			const altAttr = embedEl.getAttribute("alt") ?? "";
			const alias =
				parsed.alias ||
				(altAttr && altAttr !== rawSrc && altAttr !== targetFile.name ? altAttr : "");

			embedEl.setAttribute("data-ne-office-embed-mounted", "true");
			embedEl.classList.add("ne-office-embed-host");

			const controller = new EmbedCardController({
				host,
				file: targetFile,
				sourcePath: ctx.sourcePath,
				rawSubpath: parsed.subpath,
				alias,
				ownerDocument: embedEl.ownerDocument,
				lazy: true,
			});

			embedEl.replaceChildren(controller.cardEl);
			ctx.addChild(new OfficeEmbedRenderChild(embedEl, controller));
		}
	};
}
