import { Modal } from "obsidian";
import { t, type TranslationKey } from "../i18n";
import { makeEl } from "../utils/dom";

interface ShortcutItem {
	readonly keys: string;
	readonly descKey: TranslationKey;
}

interface ShortcutSection {
	readonly headingKey: TranslationKey;
	readonly items: ReadonlyArray<ShortcutItem>;
}

const SHORTCUT_SECTIONS: ReadonlyArray<ShortcutSection> = [
	{
		headingKey: "shortcuts.sectionGeneral",
		items: [
			{ keys: "Ctrl/Cmd + F", descKey: "shortcuts.find" },
			{ keys: "Ctrl/Cmd + Wheel", descKey: "shortcuts.zoomWheel" },
			{ keys: "?", descKey: "shortcuts.help" },
		],
	},
	{
		headingKey: "shortcuts.sectionPpt",
		items: [
			{ keys: "← / →", descKey: "shortcuts.pptNav" },
			{ keys: "Home / End", descKey: "shortcuts.pptHomeEnd" },
			{ keys: "G", descKey: "shortcuts.pptJump" },
			{ keys: "T", descKey: "shortcuts.pptThumbnails" },
			{ keys: "F", descKey: "shortcuts.pptFocus" },
			{ keys: "Shift + F", descKey: "shortcuts.pptFullscreen" },
		],
	},
	{
		headingKey: "shortcuts.sectionExcel",
		items: [
			{ keys: "Arrows / Shift+Arrows", descKey: "shortcuts.excelNav" },
			{ keys: "Ctrl/Cmd + C", descKey: "shortcuts.excelCopy" },
		],
	},
];

export class ViewerShortcutsModal extends Modal {
	override onOpen(): void {
		const doc = this.contentEl.ownerDocument;
		this.contentEl.replaceChildren();
		this.contentEl.classList.add("ne-shortcuts-modal");
		this.titleEl.textContent = t("shortcuts.title");

		for (const section of SHORTCUT_SECTIONS) {
			const sectionEl = makeEl(doc, "section", "ne-shortcuts-section");
			sectionEl.appendChild(makeEl(doc, "h3", "ne-shortcuts-heading", t(section.headingKey)));

			const listEl = makeEl(doc, "dl", "ne-shortcuts-list");
			for (const item of section.items) {
				const rowEl = makeEl(doc, "div", "ne-shortcuts-row");
				const termEl = makeEl(doc, "dt", "ne-shortcuts-term");
				termEl.appendChild(makeEl(doc, "kbd", "ne-shortcut-kbd", item.keys));
				const descEl = makeEl(doc, "dd", "ne-shortcuts-desc", t(item.descKey));
				rowEl.append(termEl, descEl);
				listEl.appendChild(rowEl);
			}

			sectionEl.appendChild(listEl);
			this.contentEl.appendChild(sectionEl);
		}
	}

	override onClose(): void {
		this.contentEl.replaceChildren();
	}
}
