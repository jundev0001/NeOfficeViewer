export {
	assertNotEncrypted, CFB_SIGNATURE, decryptOoxmlPackage, detectOfficeEncryption,
	detectOoxmlEncryption, isCfbContainer, isZipContainer, sha1Sync, sha256Sync,
	type EncryptionDetectionResult, type EncryptionScheme,
} from "./encryption-detector";
export {
	DEFAULT_MCE_PREFIX_NAMESPACE_MAP, DEFAULT_SUPPORTED_MCE_NAMESPACES,
	DEFAULT_SUPPORTED_MCE_PREFIXES, MCE_NAMESPACE, resolveMceDocument,
	resolveMceXml, resolveMceXmlWithStats,
	type MceResolverOptions, type MceResolveXmlResult,
} from "./mce-resolver";
export {
	formatRelativeOoxmlTarget, getRelsBaseDir, isActiveXPath, isActiveXRelationshipType,
	isAllowedExternalHyperlinkType, isExternalNetworkUrl, isVbaExecutablePath,
	isVbaRelationshipType, normalizeZipPath, resolveOoxmlTargetPath,
	sanitizeContentTypesXml, sanitizeRelationshipsXml, sanitizeSvg,
	sanitizeSvgWithReport, upgradeSvgBlipsInXml,
	type ContentTypesUpdateOptions, type RelationshipsSanitizationOptions,
	type RelationshipsSanitizationResult, type SvgBlipUpgradeResult, type SvgSanitizationResult,
} from "./sanitizer";
export {
	preprocessOoxmlPackage,
	type PreprocessOoxmlOptions, type PreprocessOoxmlResult, type TranscodedMediaEntry,
} from "./package-preprocessor";
export {
	isLegacySymbolFont, mapSymbolFontText, normalizeSymbolFontsInXml,
	type LegacySymbolFontId, type MapSymbolFontOptions, type NormalizeSymbolFontsResult,
} from "./symbol-font-unicode";
export {
	deobfuscateOdttfFontBytes, extractWordEmbeddedFontFaces, hasValidSfntMagic,
	WORD_EMBEDDED_FONT_LIMITS,
	type EmbeddedFontExtractionLimits, type EmbeddedOoxmlFontFace,
} from "./embedded-fonts";
