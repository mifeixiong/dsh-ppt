import { type InstalledFontFace } from './font-files.ts';
export interface FontDescriptor {
    name: string;
    aliases?: readonly string[];
    language: string;
    style: string;
    characteristics: string;
    layer: FontLayer;
    platforms: readonly SupportedFontPlatform[];
    roles: readonly FontRole[];
}
export type FontLayer = 'portable' | 'system' | 'custom';
export type SupportedFontPlatform = 'darwin' | 'win32' | 'linux';
export type FontRole = 'latin-sans' | 'latin-serif' | 'cjk-sans' | 'cjk-serif' | 'display' | 'code';
export declare const FONT_LAYERS: readonly FontLayer[];
export declare const FONT_ROLES: readonly FontRole[];
export declare const FONT_REGISTRY: readonly FontDescriptor[];
export interface DiscoveredFont {
    name: string;
    file: string;
    sha256: string;
    familyName: string;
    postscriptName: string | null;
    weight: string;
    glyphCount: number;
    supportsLatin: boolean;
    supportsCjk: boolean;
    codePoints: ReadonlySet<number>;
}
/** Normalises a family or PostScript name for comparison: case, spaces, underscores, and hyphens are ignored. */
export declare function fontKey(value: string): string;
/**
 * Normalised keys a family or face answers to: every raw name (family,
 * PostScript name, registry alias) plus the canonical registry name it maps to.
 */
export declare function fontNameKeys(...names: ReadonlyArray<string | null | undefined>): string[];
/**
 * Resolves a raw font name against a pool of accepted name keys. Exact matches
 * win over a match that only adds a trailing weight/style suffix; `undefined`
 * means nothing in the pool names it. This is the single matcher shared by
 * outline resolution and the HTML font whitelist.
 */
export declare function matchFontName(keys: Iterable<string>, name: string): string | undefined;
/** True when any key in `keys` names `name` directly, by alias, or by weight/style suffix. */
export declare function fontNameMatches(keys: Iterable<string>, name: string): boolean;
/** Drops every cached discovery result; tests and long-lived hosts call this to isolate scans. */
export declare function clearFontDiscoveryCache(): void;
/** Cache counters, used by tests and diagnostics to prove a scan was reused or invalidated. */
export declare function fontDiscoveryCacheStats(): {
    hits: number;
    misses: number;
    entries: number;
};
export interface FontDiscoveryOptions {
    /** Replaces the platform's system font directories; tests use it to isolate the scan. */
    systemDirs?: readonly string[];
}
export declare function discoverRegisteredFonts(extraDirs?: readonly string[], platform?: SupportedFontPlatform, options?: FontDiscoveryOptions): Promise<DiscoveredFont[]>;
export declare const FONT_FALLBACKS: Readonly<Record<string, readonly string[]>>;
/**
 * Adapts the machine-wide font inventory onto the shape the outline resolver
 * already understands, so a deck may name any font that is actually installed
 * instead of only the families in the built-in registry. Coverage is rebuilt
 * from the face flags: a code point enters the set only when the face claims the
 * script covering it, which keeps `supportsText` meaningful without re-reading
 * every glyph table of every installed font. Pass `wanted` to restrict the
 * conversion to the families a deck actually names; the wanted names are raw
 * family names as authored, so both sides go through `fontKey` before they are
 * compared (the family, PostScript name, and registered alias of each face).
 */
export declare function installedFontsAsDiscovered(faces: readonly InstalledFontFace[], wanted?: ReadonlySet<string>): DiscoveredFont[];
export declare function registeredFont(name: string): FontDescriptor | undefined;
export declare function fontFallbackCandidates(name: string, text: string, platform?: NodeJS.Platform): readonly string[];
export declare function supportsText(font: DiscoveredFont, text: string): boolean;
export interface ResolvedFont {
    requested: string;
    resolved: DiscoveredFont;
    fallback: boolean;
    warning?: string;
}
export declare function resolveRegisteredFont(name: string, text: string, discovered: readonly DiscoveredFont[], platform?: NodeJS.Platform): ResolvedFont;
export interface FontAvailabilitySummary {
    scope: 'approved_registry';
    platform: SupportedFontPlatform;
    registryFamilies: number;
    availableFamilies: number;
    availableFaces: number;
    layers: Record<FontLayer, {
        registered: number;
        available: number;
        families: string[];
    }>;
    roles: Record<FontRole, {
        available: boolean;
        families: string[];
    }>;
}
export declare function summarizeFontAvailability(discovered: readonly DiscoveredFont[], platform?: NodeJS.Platform): FontAvailabilitySummary;
export interface FontCatalogOptions {
    text?: string;
    role?: FontRole | 'all';
    layer?: FontLayer | 'all';
    includeUnavailable?: boolean;
    platform?: NodeJS.Platform;
}
export interface FontCatalogEntry {
    name: string;
    layer: FontLayer;
    platforms: SupportedFontPlatform[];
    roles: FontRole[];
    recommended_for: FontRole[];
    language: string;
    style: string;
    characteristics: string;
    installed: boolean;
    weights: string[];
    supports_latin: boolean;
    supports_cjk: boolean;
    covers_text?: boolean;
}
export interface FontCatalog {
    scope: 'approved_registry';
    scope_note: string;
    platform: SupportedFontPlatform;
    registry_families: number;
    available_families: number;
    available_faces: number;
    returned_families: number;
    filters: {
        role: FontRole | 'all';
        layer: FontLayer | 'all';
        include_unavailable: boolean;
        text?: string;
    };
    recommendations: Record<FontRole, string[]>;
    fonts: FontCatalogEntry[];
    warnings: string[];
}
export declare function fontRecommendations(discovered: readonly DiscoveredFont[], platform?: NodeJS.Platform, text?: string): Record<FontRole, string[]>;
export declare function buildFontCatalog(discovered: readonly DiscoveredFont[], options?: FontCatalogOptions): FontCatalog;
