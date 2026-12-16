import { type App, Modal } from "obsidian";
import { t } from "../i18n";

export interface PasswordPromptOptions {
	fileName: string;
	isRetry?: boolean;
}

export class DocumentPasswordModal extends Modal {
	private readonly options: PasswordPromptOptions;
	private readonly onResolve: (password: string | null) => void;
	private settled = false;

	constructor(
		app: App,
		options: PasswordPromptOptions,
		onResolve: (password: string | null) => void
	) {
		super(app);
		this.options = options;
		this.onResolve = onResolve;
	}

	private settle(value: string | null): void {
		if (this.settled) {
			return;
		}
		this.settled = true;
		this.onResolve(value);
	}

	override onOpen(): void {
		const { contentEl } = this;
		contentEl.empty();
		contentEl.addClass("ne-office-password-modal");

		this.titleEl.setText(t("password.title"));

		const descKey = this.options.isRetry
			? "password.incorrectDescription"
			: "password.description";
		contentEl.createEl("p", {
			cls: "ne-office-password-desc",
			text: t(descKey, { name: this.options.fileName }),
		});

		const formEl = contentEl.createEl("form");
		const inputEl = formEl.createEl("input", {
			cls: "ne-office-password-input",
			attr: {
				type: "password",
				placeholder: t("password.placeholder"),
				autocomplete: "off",
			},
		});

		const actionsEl = formEl.createDiv({ cls: "ne-office-password-actions" });

		const cancelBtn = actionsEl.createEl("button", {
			text: t("password.cancel"),
			attr: { type: "button" },
		});
		cancelBtn.addEventListener("click", () => {
			this.settle(null);
			this.close();
		});

		actionsEl.createEl("button", {
			cls: "mod-cta",
			text: t("password.submit"),
			attr: { type: "submit" },
		});

		formEl.addEventListener("submit", (evt: Event) => {
			evt.preventDefault();
			const password = inputEl.value;
			this.settle(password);
			this.close();
		});

		window.setTimeout(() => {
			inputEl.focus();
		}, 0);
	}

	override onClose(): void {
		this.contentEl.empty();
		this.settle(null);
	}
}

export function promptForDocumentPassword(
	app: App,
	options: PasswordPromptOptions
): Promise<string | null> {
	return new Promise<string | null>((resolve) => {
		const modal = new DocumentPasswordModal(app, options, resolve);
		modal.open();
	});
}
