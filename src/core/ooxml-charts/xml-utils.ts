export const SVG_NS = "http://www.w3.org/2000/svg";
export const SVG_FONT = "system-ui, -apple-system, 'Segoe UI', Roboto, 'Malgun Gothic', sans-serif";

export function resolveDocument(doc?: Document): Document {
	return doc ?? (typeof activeDocument !== "undefined" ? activeDocument : document);
}

export function parseXml(xml: string): Document | null {
	const trimmed = xml.trim();
	if (!trimmed) return null;
	const parsed = new DOMParser().parseFromString(trimmed, "application/xml");
	if (!parsed.documentElement || getLocalName(parsed.documentElement) === "parsererror") return null;
	return parsed.getElementsByTagName("parsererror").length > 0 ? null : parsed;
}

export function getLocalName(el: Element): string {
	if (el.localName) return el.localName;
	const idx = el.nodeName.indexOf(":");
	return idx >= 0 ? el.nodeName.slice(idx + 1) : el.nodeName;
}

export function getDirectChildren(parent: Element, localName?: string): Element[] {
	const out: Element[] = [];
	for (let n = parent.firstChild; n !== null; n = n.nextSibling) {
		if (n.nodeType === 1 && (!localName || getLocalName(n as Element) === localName)) out.push(n as Element);
	}
	return out;
}

export function getFirstChild(parent: Element, localName: string): Element | null {
	for (let n = parent.firstChild; n !== null; n = n.nextSibling) {
		if (n.nodeType === 1 && getLocalName(n as Element) === localName) return n as Element;
	}
	return null;
}

export function findFirstDescendant(root: Element, localName: string): Element | null {
	const stack = getDirectChildren(root).reverse();
	while (stack.length > 0) {
		const cur = stack.pop();
		if (!cur) continue;
		if (getLocalName(cur) === localName) return cur;
		const kids = getDirectChildren(cur);
		for (let i = kids.length - 1; i >= 0; i -= 1) {
			const c = kids[i];
			if (c) stack.push(c);
		}
	}
	return null;
}

export function findAllDescendants(root: Element, localName: string): Element[] {
	const out: Element[] = [];
	const visit = (el: Element): void => {
		for (let n = el.firstChild; n !== null; n = n.nextSibling) {
			if (n.nodeType === 1) {
				const c = n as Element;
				if (getLocalName(c) === localName) out.push(c);
				visit(c);
			}
		}
	};
	visit(root);
	return out;
}

export function getAttr(el: Element, attrName: string): string | null {
	const direct = el.getAttribute(attrName);
	if (direct !== null) return direct;
	for (let i = 0; i < el.attributes.length; i += 1) {
		const a = el.attributes.item(i);
		if (!a) continue;
		const local = a.localName || a.name.split(":").pop() || a.name;
		if (local === attrName) return a.value;
	}
	return null;
}

export function createSvg<K extends keyof SVGElementTagNameMap>(
	doc: Document,
	tag: K,
	attrs?: Record<string, string | number | undefined>,
	textContent?: string
): SVGElementTagNameMap[K] {
	const el = doc.createElementNS(SVG_NS, tag);
	if (attrs) {
		for (const [k, v] of Object.entries(attrs)) {
			if (v !== undefined) el.setAttribute(k, String(v));
		}
	}
	if (textContent !== undefined) el.textContent = textContent;
	return el;
}

export function formatNumberFixed(value: number, digits = 2): string {
	if (!Number.isFinite(value)) return "0";
	const factor = Math.pow(10, digits);
	const rounded = Math.round(value * factor) / factor;
	return Object.is(rounded, -0) ? "0" : String(rounded);
}

export const numF = formatNumberFixed;

export function svgText(
	doc: Document,
	x: number,
	y: number,
	text: string,
	attrs: Record<string, string | number | undefined> = {}
): SVGTextElement {
	return createSvg(doc, "text", { x: numF(x), y: numF(y), "font-family": SVG_FONT, ...attrs }, text);
}

export function svgLine(
	doc: Document,
	x1: number,
	y1: number,
	x2: number,
	y2: number,
	attrs: Record<string, string | number | undefined> = {}
): SVGLineElement {
	return createSvg(doc, "line", { x1: numF(x1), y1: numF(y1), x2: numF(x2), y2: numF(y2), ...attrs });
}

export function polyPath(pts: ReadonlyArray<readonly [number, number]>, close = true): string {
	return pts.map((p, i) => `${i === 0 ? "M" : "L"} ${numF(p[0])} ${numF(p[1])}`).join(" ") + (close ? " Z" : "");
}
