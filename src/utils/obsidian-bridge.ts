import type { App } from "obsidian";

interface ObsidianAppExtensions {
	appId?: string;
	openWithDefaultApp?: (filePath: string) => void | Promise<void>;
}

export function getVaultCacheId(app: App | undefined | null): string {
	if (!app) return "default";
	const appId = (app as App & ObsidianAppExtensions).appId?.trim();
	if (appId) return appId;
	const vaultName = app.vault?.getName?.()?.trim();
	return vaultName || "default";
}

export async function openFileWithDefaultApp(app: App, filePath: string): Promise<boolean> {
	const opener = (app as App & ObsidianAppExtensions).openWithDefaultApp;
	if (typeof opener !== "function") return false;
	await opener.call(app, filePath);
	return true;
}
