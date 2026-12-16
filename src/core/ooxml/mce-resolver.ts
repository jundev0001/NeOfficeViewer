export const MCE_NAMESPACE =
	"http://schemas.openxmlformats.org/markup-compatibility/2006";

const XMLNS_NAMESPACE = "http://www.w3.org/2000/xmlns/";
const XML_DECLARATION_PATTERN = /^(\s*<\?xml[^?]*\?>)(\r?\n)?/;

export const DEFAULT_MCE_PREFIX_NAMESPACE_MAP: Readonly<Record<string, string>> = {
	// Office 2010+ extensions explicitly supported by NeOfficeViewer
	a14: "http://schemas.microsoft.com/office/drawing/2010/main",
	m: "http://schemas.openxmlformats.org/officeDocument/2006/math",
	w14: "http://schemas.microsoft.com/office/word/2010/wordml",
	w15: "http://schemas.microsoft.com/office/word/2012/wordml",
	wps: "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
	wpg: "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
	wpc: "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
	wpi: "http://schemas.microsoft.com/office/word/2010/wordprocessingInk",
	p14: "http://schemas.microsoft.com/office/powerpoint/2010/main",
	p15: "http://schemas.microsoft.com/office/powerpoint/2012/main",
	asvg: "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
	c14: "http://schemas.microsoft.com/office/drawing/2007/8/2/chart",
	c15: "http://schemas.microsoft.com/office/drawing/2012/chart",
	// Core ISO/IEC 29500-1 OOXML namespaces
	a: "http://schemas.openxmlformats.org/drawingml/2006/main",
	c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
	pic: "http://schemas.openxmlformats.org/drawingml/2006/picture",
	p: "http://schemas.openxmlformats.org/presentationml/2006/main",
	r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
	w: "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
	wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
	x: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
};

export const DEFAULT_SUPPORTED_MCE_PREFIXES: readonly string[] = Object.keys(
	DEFAULT_MCE_PREFIX_NAMESPACE_MAP
);

export const DEFAULT_SUPPORTED_MCE_NAMESPACES: readonly string[] = Object.values(
	DEFAULT_MCE_PREFIX_NAMESPACE_MAP
);

export interface MceResolverOptions {
	/**
	 * Explicit allowlist of supported namespace URIs.
	 * When omitted, `DEFAULT_SUPPORTED_MCE_NAMESPACES` is used.
	 */
	supportedNamespaces?: Iterable<string>;
	/**
	 * Explicit allowlist of supported namespace prefixes.
	 * Checked when a prefix has no bound `xmlns:*` URI, or when explicitly provided by caller.
	 */
	supportedPrefixes?: Iterable<string>;
	/** Extra namespace URIs merged onto the active set. */
	additionalNamespaces?: Iterable<string>;
	/** Extra namespace prefixes merged onto the active set. */
	additionalPrefixes?: Iterable<string>;
}

export interface MceResolveXmlResult {
	xml: string;
	resolvedCount: number;
}

interface NormalizedMceConfig {
	namespaces: Set<string>;
	prefixes: Set<string>;
	explicitPrefixes: Set<string>;
}

function normalizeOptions(options?: MceResolverOptions): NormalizedMceConfig {
	const namespaces = new Set<string>(
		options?.supportedNamespaces ?? DEFAULT_SUPPORTED_MCE_NAMESPACES
	);
	const prefixes = new Set<string>(
		options?.supportedPrefixes ?? DEFAULT_SUPPORTED_MCE_PREFIXES
	);
	const explicitPrefixes = new Set<string>();

	if (options?.supportedPrefixes) {
		for (const prefix of options.supportedPrefixes) {
			explicitPrefixes.add(prefix);
			const knownNs = DEFAULT_MCE_PREFIX_NAMESPACE_MAP[prefix];
			if (knownNs && !options.supportedNamespaces) {
				namespaces.add(knownNs);
			}
		}
	}
	if (options?.additionalNamespaces) {
		for (const ns of options.additionalNamespaces) {
			namespaces.add(ns);
		}
	}
	if (options?.additionalPrefixes) {
		for (const prefix of options.additionalPrefixes) {
			prefixes.add(prefix);
			explicitPrefixes.add(prefix);
			const knownNs = DEFAULT_MCE_PREFIX_NAMESPACE_MAP[prefix];
			if (knownNs) {
				namespaces.add(knownNs);
			}
		}
	}

	return { namespaces, prefixes, explicitPrefixes };
}

function isMceElement(el: Element, localName: string): boolean {
	if (el.localName !== localName) {
		return false;
	}
	if (el.namespaceURI === MCE_NAMESPACE) {
		return true;
	}
	return el.tagName === `mc:${localName}`;
}

function resolvePrefixNamespaceUri(el: Element, prefix: string): string | null {
	const attrName = `xmlns:${prefix}`;
	let current: Element | null = el;
	while (current) {
		const declared = current.getAttribute(attrName);
		if (declared !== null) {
			return declared;
		}
		current = current.parentElement;
	}
	if (typeof el.lookupNamespaceURI === "function") {
		return el.lookupNamespaceURI(prefix);
	}
	return null;
}

function isChoiceSupported(choiceEl: Element, config: NormalizedMceConfig): boolean {
	const requiresAttr = choiceEl.getAttribute("Requires")?.trim() ?? "";
	if (!requiresAttr) {
		return false;
	}
	const requiredPrefixes = requiresAttr.split(/\s+/).filter((token) => token.length > 0);
	if (requiredPrefixes.length === 0) {
		return false;
	}

	for (const prefix of requiredPrefixes) {
		const boundUri = resolvePrefixNamespaceUri(choiceEl, prefix);
		if (boundUri !== null && boundUri.length > 0) {
			if (config.namespaces.has(boundUri)) {
				continue;
			}
			if (config.explicitPrefixes.has(prefix)) {
				continue;
			}
			return false;
		}
		if (!config.prefixes.has(prefix)) {
			return false;
		}
	}

	return true;
}

function collectXmlnsDeclarations(elements: readonly Element[]): Map<string, string> {
	const declarations = new Map<string, string>();
	for (const el of elements) {
		for (let i = 0; i < el.attributes.length; i++) {
			const attr = el.attributes[i];
			if (!attr) {
				continue;
			}
			if (
				attr.name === "xmlns" ||
				attr.name.startsWith("xmlns:") ||
				attr.namespaceURI === XMLNS_NAMESPACE
			) {
				declarations.set(attr.name, attr.value);
			}
		}
	}
	return declarations;
}

function getElementDepth(node: Node): number {
	let depth = 0;
	let current: Node | null = node.parentNode;
	while (current) {
		depth++;
		current = current.parentNode;
	}
	return depth;
}

function collectAlternateContentElements(doc: Document): Element[] {
	const found: Element[] = [];
	const allElements = doc.getElementsByTagName("*");
	for (let i = 0; i < allElements.length; i++) {
		const el = allElements[i];
		if (el && isMceElement(el, "AlternateContent")) {
			found.push(el);
		}
	}
	// Resolve deepest nested mc:AlternateContent elements first (inside-out).
	found.sort((a, b) => getElementDepth(b) - getElementDepth(a));
	return found;
}

function selectAlternateContentBranch(
	acEl: Element,
	config: NormalizedMceConfig
): Element | null {
	let fallbackEl: Element | null = null;
	for (let child = acEl.firstElementChild; child; child = child.nextElementSibling) {
		if (isMceElement(child, "Choice")) {
			if (isChoiceSupported(child, config)) {
				return child;
			}
		} else if (isMceElement(child, "Fallback") && !fallbackEl) {
			fallbackEl = child;
		}
	}
	return fallbackEl;
}

function applyXmlnsDeclarations(targetEl: Element, declarations: ReadonlyMap<string, string>): void {
	for (const [attrName, uri] of declarations) {
		if (!targetEl.hasAttribute(attrName)) {
			targetEl.setAttributeNS(XMLNS_NAMESPACE, attrName, uri);
		}
	}
}

function resolveSingleAlternateContent(
	doc: Document,
	acEl: Element,
	config: NormalizedMceConfig
): boolean {
	const parent = acEl.parentNode;
	if (!parent) {
		return false;
	}

	const selectedBranch = selectAlternateContentBranch(acEl, config);
	if (!selectedBranch) {
		parent.removeChild(acEl);
		return true;
	}

	const declarations = collectXmlnsDeclarations([acEl, selectedBranch]);
	const promotedNodes: Node[] = [];
	while (selectedBranch.firstChild) {
		const node = selectedBranch.firstChild;
		selectedBranch.removeChild(node);
		if (node.nodeType === 1) {
			applyXmlnsDeclarations(node as Element, declarations);
		}
		promotedNodes.push(node);
	}

	// If AlternateContent is the document root, promote only its first Element child.
	if (parent === doc) {
		const firstElement = promotedNodes.find((n): n is Element => n.nodeType === 1);
		if (firstElement) {
			doc.replaceChild(firstElement, acEl);
			return true;
		}
		return false;
	}

	const fragment = doc.createDocumentFragment();
	for (const node of promotedNodes) {
		fragment.appendChild(node);
	}
	parent.replaceChild(fragment, acEl);
	return true;
}

/**
 * Resolves all `mc:AlternateContent` elements inside an XML `Document` in-place
 * according to ISO/IEC 29500-3 Markup Compatibility and Extensibility (inside-out).
 *
 * Returns the number of `mc:AlternateContent` elements resolved.
 */
export function resolveMceDocument(doc: Document, options?: MceResolverOptions): number {
	const config = normalizeOptions(options);
	const targets = collectAlternateContentElements(doc);
	let resolvedCount = 0;

	for (const acEl of targets) {
		if (!acEl.parentNode) {
			continue;
		}
		if (resolveSingleAlternateContent(doc, acEl, config)) {
			resolvedCount++;
		}
	}

	return resolvedCount;
}

/**
 * Resolves `mc:AlternateContent` blocks in an XML string and returns both the
 * resolved XML and the number of blocks resolved.
 */
export function resolveMceXmlWithStats(
	xml: string,
	options?: MceResolverOptions
): MceResolveXmlResult {
	if (!xml.includes("AlternateContent")) {
		return { xml, resolvedCount: 0 };
	}

	const parser = new DOMParser();
	const doc = parser.parseFromString(xml, "application/xml");
	if (doc.getElementsByTagName("parsererror").length > 0) {
		return { xml, resolvedCount: 0 };
	}

	const resolvedCount = resolveMceDocument(doc, options);
	if (resolvedCount === 0) {
		return { xml, resolvedCount: 0 };
	}

	let serialized = new XMLSerializer().serializeToString(doc);
	const declMatch = XML_DECLARATION_PATTERN.exec(xml);
	if (declMatch && !serialized.trimStart().startsWith("<?xml")) {
		const decl = declMatch[1] ?? "";
		const newline = declMatch[2] ?? "";
		serialized = `${decl}${newline}${serialized}`;
	}

	return { xml: serialized, resolvedCount };
}

/**
 * Resolves ISO/IEC 29500-3 `mc:AlternateContent` elements in an XML string.
 */
export function resolveMceXml(xml: string, options?: MceResolverOptions): string {
	return resolveMceXmlWithStats(xml, options).xml;
}
