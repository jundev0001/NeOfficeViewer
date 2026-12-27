import { fileURLToPath } from "node:url";
import { defineConfig } from "vitest/config";

export default defineConfig({
	resolve: {
		alias: {
			obsidian: fileURLToPath(new URL("./tests/mocks/obsidian.ts", import.meta.url)),
		},
	},
	test: {
		environment: "jsdom",
		setupFiles: ["./tests/mocks/obsidian.ts"],
		include: ["tests/**/*.test.ts"],
		testTimeout: 30000,
		hookTimeout: 30000,
	},
});
