/**
 * Guide-based layout system.
 *
 * The deck contract used to treat geometry as a hard gate: a leaf outside the
 * 1280x720 frame failed the build, text that overflowed failed the build. That
 * turns the plugin into the designer. This module supplies the missing half of
 * the deal instead: an explicit reference frame (margins, columns, baseline,
 * bleed, optical zones, type ramp) plus an audit that reports drift without
 * blocking anything. The model decides whether to obey.
 */
export interface GuideZone {
    id: 'title' | 'visual' | 'body' | 'footer' | 'corner-tl' | 'corner-tr' | 'corner-bl' | 'corner-br';
    label: string;
    x: number;
    y: number;
    width: number;
    height: number;
}
export interface GuideTypeRole {
    role: 'cover' | 'page-title' | 'section' | 'lead' | 'body' | 'caption' | 'metric' | 'code';
    size: number;
    line_height: number;
    weight: number;
    letter_spacing: number;
}
export interface GuideSpec {
    canvas: {
        width: number;
        height: number;
    };
    margins: {
        x: number;
        y: number;
    };
    safe: {
        x: number;
        y: number;
        width: number;
        height: number;
    };
    bleed: number;
    columns: {
        count: number;
        gutter: number;
        width: number;
    };
    baseline: number;
    zones: GuideZone[];
    type_ramp: GuideTypeRole[];
    z_bands: Array<{
        name: string;
        z: number;
    }>;
    rules: string[];
}
export interface GuideOptions {
    columns?: number;
    gutter?: number;
    marginX?: number;
    marginY?: number;
    baseline?: number;
    bleed?: number;
    width?: number;
    height?: number;
}
export interface GuideBox {
    id: string;
    x: number;
    y: number;
    width: number;
    height: number;
    kind?: string;
}
export interface GuideFinding {
    id: string;
    code: 'COLUMN_MISALIGNED' | 'BASELINE_DRIFT' | 'MARGIN_DRIFT' | 'USES_BLEED' | 'OUTSIDE_SAFE' | 'OUTSIDE_CANVAS';
    message: string;
    delta: number;
}
export interface GuideAudit {
    elements: number;
    in_safe_area: number;
    using_bleed: number;
    outside_canvas: number;
    findings: GuideFinding[];
    summary: string;
}
export declare function buildGuideSpec(options?: GuideOptions): GuideSpec;
/** Convertible utilities use literal lengths; the guide values remain available in the plan. */
export declare function guideCss(spec: GuideSpec, selector?: string): string;
/** Overlay markup drawn on top of a slide: safe area, columns, baseline, bleed frame. */
export declare function guideOverlaySvg(spec: GuideSpec, color?: string): string;
/**
 * Measure how a set of leaf boxes sits against the guide frame. This is an
 * observation, not a gate: every finding carries a delta so the author can
 * decide whether the drift is intentional.
 */
export declare function auditLayout(spec: GuideSpec, boxes: readonly GuideBox[], tolerance?: number): GuideAudit;
