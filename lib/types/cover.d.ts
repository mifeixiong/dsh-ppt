/**
 * Cover page templates derived from the rahoo.online cover studio.
 *
 * The studio's covers all share one vocabulary: a full-bleed field, an oversized
 * "ghost" word sitting behind the composition, one heavy display line, a bracketed
 * subtitle, a technical meta row, and corner registration marks plus a generated
 * texture that keeps the empty areas alive. Each template below rebuilds that
 * vocabulary with the constraints of the PPT deck format:
 *
 * - 1280x720 canvas, 72px horizontal and 64px vertical margins;
 * - every visible string lives in its own data-ppt-kind="text" leaf, so the PPTX
 *   keeps native, editable text instead of a flat picture;
 * - all artwork is one inline SVG leaf composed from the pattern generators, so
 *   decorations stay vector and resolve to a single named shape in PowerPoint;
 * - only the CSS properties the deck validator accepts are used: no transform,
 *   filter, mask, clip-path or box-shadow, so depth comes from borders, colour
 *   steps and type scale.
 *
 * Templates are a starting point, not a straitjacket: the returned markup is a
 * normal section the author edits (art-direction attributes, fonts, copy).
 */
export interface CoverSpec {
    title: string;
    kicker?: string;
    subtitle?: string;
    meta?: string[];
    index?: string;
    ghost?: string;
    accent?: string;
    ink?: string;
    paper?: string;
    font_display?: string;
    font_body?: string;
    seed?: number;
    texture?: string;
}
export interface CoverTemplate {
    readonly id: string;
    readonly name: string;
    readonly name_en: string;
    readonly tags: readonly string[];
    readonly description: string;
    readonly defaults: Readonly<CoverSpec>;
    readonly render: (spec: CoverSpec) => string;
}
export declare const COVER_TEMPLATES: readonly CoverTemplate[];
export declare function findCoverTemplate(id: string): CoverTemplate | undefined;
export declare function coverSpecWithDefaults(template: CoverTemplate, provided: Partial<CoverSpec> | undefined): CoverSpec;
export declare function coverCatalogue(): Array<{
    id: string;
    name: string;
    name_en: string;
    tags: string[];
    description: string;
    defaults: Record<string, string | number | string[]>;
}>;
