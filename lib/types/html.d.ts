import { type ArtDirection, type DesignFinding } from './art-direction.ts';
import type { BrowserRuntime } from './browser.ts';
import type { SessionOwner } from './session-resources.ts';
/**
 * How much of the layout the plugin is allowed to police. "warn" reports drift
 * and still builds the deck; "strict" restores the old gate; "off" stays quiet.
 */
export type GeometryPolicy = 'warn' | 'strict' | 'off';
export interface DeckPolicy {
    geometryPolicy?: GeometryPolicy;
    rasterizeShadows?: boolean;
}
export interface HtmlCreateResult {
    html_path: string;
    page_count: number;
    preview_paths: string[];
    fonts: string[];
    external_resources: 'none';
    warnings: string[];
    unsupported_css: string[];
    design_status: 'directed' | 'legacy';
    design_findings: DesignFinding[];
    design_validation_path: string;
    geometry_policy: GeometryPolicy;
    raster_targets: string[];
}
/** Resolve the URL path (not its query or fragment) relative to the deck. */
export declare function resolveDeckAsset(workspace: string, artifactRoot: string, reference: string): Promise<string>;
export declare function validateDeckHtmlSource(workspace: string, artifactRoot: string, html: string, outlineLength: number, designPlan?: ArtDirection, strictDesign?: boolean, policy?: DeckPolicy): Promise<{
    fonts: string[];
    primaryFonts: string[];
    unsupported: string[];
    designFindings: DesignFinding[];
    warnings: string[];
    rasterTargets: string[];
}>;
export declare function createHtmlDeck(browser: BrowserRuntime, owner: SessionOwner, workspace: string, outlinePathInput: string, html: string, signal?: AbortSignal, designPlanPathInput?: string, strictDesign?: boolean, fontDirs?: readonly string[], policy?: DeckPolicy): Promise<HtmlCreateResult>;
