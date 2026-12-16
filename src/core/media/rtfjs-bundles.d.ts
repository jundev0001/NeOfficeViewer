declare module "rtf.js/dist/EMFJS.bundle" {
	export { EMFJS as default } from "rtf.js";
	export type { IRendererSettings } from "rtf.js/dist/src/emfjs/Renderer";
	export { Renderer } from "rtf.js/dist/src/emfjs/Renderer";
	export { EMFJSError as Error, loggingEnabled } from "rtf.js/dist/src/emfjs/Helper";
}

declare module "rtf.js/dist/WMFJS.bundle" {
	export { WMFJS as default } from "rtf.js";
	export type { IRendererSettings } from "rtf.js/dist/src/wmfjs/Renderer";
	export { Renderer } from "rtf.js/dist/src/wmfjs/Renderer";
	export { WMFJSError as Error, loggingEnabled } from "rtf.js/dist/src/wmfjs/Helper";
}
