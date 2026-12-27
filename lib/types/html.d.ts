import { type ArtDirection, type DesignFinding } from './art-direction.ts';
import type { BrowserRuntime } from './browser.ts';
import type { SessionOwner } from './session-resources.ts';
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
}
export declare const PPT_HTML_MAX_BYTES: number;
export interface DeckHtmlValidation {
    fonts: string[];
    primaryFonts: string[];
    unsupported: string[];
    designFindings: DesignFinding[];
    /** Approved registry families plus every installed family the validator accepts. */
    allowedFonts: string[];
    /** Families actually installed on this machine, including canonical registry names. */
    installedFonts: string[];
    /** Normalised keys of every installed face name (family, PostScript, alias) the primary-font check accepts. */
    installedFontKeys: string[];
    /** Normalised name key to canonical family key lookup covering the registry and installed inventory. */
    fontFamilyIndex: ReadonlyMap<string, string>;
}
export declare function validateDeckHtmlSource(workspace: string, artifactRoot: string, html: string, outlineLength: number, designPlan?: ArtDirection, strictDesign?: boolean, fontDirs?: readonly string[]): Promise<DeckHtmlValidation>;
export declare function createHtmlDeck(browser: BrowserRuntime, owner: SessionOwner, workspace: string, outlinePathInput: string, html: string, signal?: AbortSignal, designPlanPathInput?: string, strictDesign?: boolean, fontDirs?: readonly string[]): Promise<HtmlCreateResult>;
