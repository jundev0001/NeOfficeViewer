import type { App } from "obsidian";

interface ObsidianAppExtensions {
	appId?: string;
	openWithDefaultApp?: (filePath: string) => void | Promise<void>;
}

/**
 * Resolves a stable vault identifier for scoping browser IndexedDB storage.
 * Falls back to "default" when running outside Obsidian or in restricted environments.
 */
export function getVaultCacheId(app: App | undefined | null): string {
	if (!app) {
		return "default";
	}
	const extended = app as App & ObsidianAppExtensions;
	const appId = extended.appId;
	if (typeof appId === "string" && appId.trim().length > 0) {
		return appId.trim();
	}
	const vaultName = app.vault?.getName?.();
	if (typeof vaultName === "string" && vaultName.trim().length > 0) {
		return vaultName.trim();
	}
	return "default";
}

/**
 * Opens a vault file using Obsidian's built-in default-application launcher.
 * Never imports Electron or Node.js modules so mobile platforms remain supported.
 */
export async function openFileWithDefaultApp(app: App, filePath: string): Promise<boolean> {
	const extended = app as App & ObsidianAppExtensions;
	if (typeof extended.openWithDefaultApp !== "function") {
		return false;
	}
	await extended.openWithDefaultApp(filePath);
	return true;
}
