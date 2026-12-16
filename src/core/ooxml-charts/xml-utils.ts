export const SVG_NS = "http://www.w3.org/2000/svg";

/**
 * Resolves a Document instance in both Obsidian (popout-safe `activeDocument`) and
 * browser / JSDOM environments without violating `obsidianmd/prefer-active-doc`.
 */
export function resolveDocument(doc?: Document): Document {
	if (doc) {
		return doc;
	}
	return typeof activeDocument !== "undefined" ? activeDocument : document;
}

/**
 * Parses an XML string into a DOM Document using the standard Web DOMParser.
 * Returns null if the XML is empty or contains a fatal parsererror.
 */
export function parseXml(xml: string): Document | null {
	const trimmed = xml.trim();
	if (!trimmed) {
		return null;
	}
	const parser = new DOMParser();
	const parsed = parser.parseFromString(trimmed, "application/xml");
	if (!parsed.documentElement) {
		return null;
	}
	const rootName = getLocalName(parsed.documentElement);
	if (rootName === "parsererror") {
		return null;
	}
	const parserErrors = parsed.getElementsByTagName("parsererror");
	if (parserErrors.length > 0) {
		return null;
	}
	return parsed;
}

/**
 * Namespace-agnostic local tag name (works regardless of XML prefix like `c:`, `cx:`, `a:`, `dsp:`, `dgm:`).
 */
export function getLocalName(el: Element): string {
	if (el.localName) {
		return el.localName;
	}
	const idx = el.nodeName.indexOf(":");
	return idx >= 0 ? el.nodeName.slice(idx + 1) : el.nodeName;
}

export function getDirectChildren(parent: Element, localName?: string): Element[] {
	const result: Element[] = [];
	for (let node = parent.firstChild; node !== null; node = node.nextSibling) {
		if (node.nodeType === 1) {
			const el = node as Element;
			if (!localName || getLocalName(el) === localName) {
				result.push(el);
			}
		}
	}
	return result;
}

export function getFirstChild(parent: Element, localName: string): Element | null {
	for (let node = parent.firstChild; node !== null; node = node.nextSibling) {
		if (node.nodeType === 1) {
			const el = node as Element;
			if (getLocalName(el) === localName) {
				return el;
			}
		}
	}
	return null;
}

export function findFirstDescendant(root: Element, localName: string): Element | null {
	const stack: Element[] = [];
	const direct = getDirectChildren(root);
	for (let i = direct.length - 1; i >= 0; i -= 1) {
		const child = direct[i];
		if (child) {
			stack.push(child);
		}
	}
	while (stack.length > 0) {
		const current = stack.pop();
		if (!current) {
			continue;
		}
		if (getLocalName(current) === localName) {
			return current;
		}
		const children = getDirectChildren(current);
		for (let i = children.length - 1; i >= 0; i -= 1) {
			const child = children[i];
			if (child) {
				stack.push(child);
			}
		}
	}
	return null;
}

export function findAllDescendants(root: Element, localName: string): Element[] {
	const matches: Element[] = [];
	const visit = (el: Element): void => {
		for (let node = el.firstChild; node !== null; node = node.nextSibling) {
			if (node.nodeType === 1) {
				const child = node as Element;
				if (getLocalName(child) === localName) {
					matches.push(child);
				}
				visit(child);
			}
		}
	};
	visit(root);
	return matches;
}

export function getAttr(el: Element, attrName: string): string | null {
	const direct = el.getAttribute(attrName);
	if (direct !== null) {
		return direct;
	}
	for (let i = 0; i < el.attributes.length; i += 1) {
		const attr = el.attributes.item(i);
		if (!attr) {
			continue;
		}
		const local = attr.localName || attr.name.split(":").pop() || attr.name;
		if (local === attrName) {
			return attr.value;
		}
	}
	return null;
}

/**
 * Helper named `createSvg` so it works identically in Obsidian (all windows) and JSDOM
 * while staying compliant with `obsidianmd/prefer-create-el`.
 */
export function createSvg<K extends keyof SVGElementTagNameMap>(
	doc: Document,
	tag: K,
	attrs?: Record<string, string | number | undefined>,
	textContent?: string
): SVGElementTagNameMap[K] {
	const el = doc.createElementNS(SVG_NS, tag);
	if (attrs) {
		for (const [key, value] of Object.entries(attrs)) {
			if (value !== undefined) {
				el.setAttribute(key, String(value));
			}
		}
	}
	if (textContent !== undefined) {
		el.textContent = textContent;
	}
	return el;
}

export function formatNumberFixed(value: number, digits = 2): string {
	if (!Number.isFinite(value)) {
		return "0";
	}
	const factor = Math.pow(10, digits);
	const rounded = Math.round(value * factor) / factor;
	return Object.is(rounded, -0) ? "0" : String(rounded);
}
