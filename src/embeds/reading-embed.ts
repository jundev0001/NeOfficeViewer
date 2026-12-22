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
	constructor(containerEl: HTMLElement, private readonly controller: EmbedCardController) {
		super(containerEl);
	}
	override onload(): void {
		this.controller.start();
	}
	override onunload(): void {
		this.controller.destroy();
	}
}

export function createOfficeEmbedPostProcessor(host: EmbedHostContext): MarkdownPostProcessor {
	return (el: HTMLElement, ctx: MarkdownPostProcessorContext): void => {
		const embedEls: HTMLElement[] = el.classList.contains("internal-embed") ? [el] : [];
		embedEls.push(...Array.from(el.querySelectorAll<HTMLElement>(".internal-embed")));
		if (embedEls.length === 0) return;

		const enabled = new Set(getEnabledExtensions(host.settings));
		for (const embedEl of embedEls) {
			if (embedEl.getAttribute("data-ne-office-embed-mounted") === "true" || embedEl.querySelector(".ne-embed-card")) continue;
			const rawSrc = embedEl.getAttribute("src") ?? embedEl.getAttribute("data-src") ?? "";
			if (!rawSrc.trim()) continue;
			const parsed = parseOfficeEmbedLink(rawSrc);
			if (!parsed.linkpath) continue;
			const targetFile = host.app.metadataCache.getFirstLinkpathDest(parsed.linkpath, ctx.sourcePath);
			if (!targetFile) continue;
			const ext = targetFile.extension.toLowerCase();
			if (!isOfficeExtension(ext) || !enabled.has(ext) || !host.registry.hasAdapterForExtension(ext)) continue;

			const altAttr = embedEl.getAttribute("alt") ?? "";
			const alias = parsed.alias || (altAttr && altAttr !== rawSrc && altAttr !== targetFile.name ? altAttr : "");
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
