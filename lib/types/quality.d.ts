import type { SandboxProvider } from '@deepseek-ai/dsh-sandbox';
import type { SubprocessRuntime } from '@deepseek-ai/dsh-subprocess';
import { z } from 'zod';
import { type ArtDirection, type DesignFinding } from './art-direction.ts';
import { PptImageRuntime } from './ppt-image.ts';
import type { SessionOwner } from './session-resources.ts';
import { SessionResourceRegistry } from './session-resources.ts';
export { fontconfigDocument } from './ppt-image.ts';
export type QualityLayerStatus = 'passed' | 'failed' | 'not_available' | 'not_performed';
export type OverallQualityStatus = 'verified' | 'failed' | 'unverified';
export interface QualityFinding {
    code: string;
    severity: 'warning' | 'error';
    message: string;
    page?: number;
}
export interface PptQualityReport {
    version: 1;
    machine_owned: true;
    generated_at: string;
    pptx_path: string;
    pptx_sha256?: string;
    structural_status: QualityLayerStatus;
    render_status: QualityLayerStatus;
    automatic_visual_status: QualityLayerStatus;
    model_visual_status: QualityLayerStatus;
    overall_status: OverallQualityStatus;
    layers: {
        structural: {
            status: QualityLayerStatus;
            findings: QualityFinding[];
        };
        render: {
            status: QualityLayerStatus;
            name?: string;
            version?: string;
            findings: QualityFinding[];
        };
        automatic_visual: {
            status: QualityLayerStatus;
            findings: QualityFinding[];
            pages: Array<Record<string, unknown>>;
            html_comparison_pages: Array<Record<string, unknown>>;
            design_fidelity: {
                mode: 'directed' | 'legacy';
                checks: string[];
                pages: Array<Record<string, unknown>>;
                findings: DesignFinding[];
            };
        };
        model_visual: {
            status: QualityLayerStatus;
            findings: QualityFinding[];
        };
    };
    artifacts: {
        html_previews: string[];
        pptx_previews: string[];
        contact_sheets: string[];
        high_risk_previews: string[];
        visual_review: string;
    };
    conversion?: Record<string, unknown>;
}
export interface VisualReviewDocument {
    version: 1;
    status: 'not_performed' | 'passed' | 'failed' | 'not_available';
    checklist: string[];
    reviewed_assets: string[];
    findings: Array<{
        page?: number;
        severity: 'warning' | 'error';
        message: string;
    }>;
    completed_at?: string;
}
/**
 * The generated checklist holds four base checks, three design probes, and up to 31
 * art-direction items (summary, per-page items, and a truncation note). The schema
 * limit leaves headroom for a full 60-slide deck instead of silently clipping items.
 */
export declare const VISUAL_REVIEW_CHECKLIST_LIMIT = 120;
export declare const visualReviewSchema: z.ZodObject<{
    version: z.ZodLiteral<1>;
    status: z.ZodEnum<{
        passed: "passed";
        failed: "failed";
        not_available: "not_available";
        not_performed: "not_performed";
    }>;
    checklist: z.ZodArray<z.ZodString>;
    reviewed_assets: z.ZodArray<z.ZodString>;
    findings: z.ZodArray<z.ZodObject<{
        page: z.ZodOptional<z.ZodNumber>;
        severity: z.ZodEnum<{
            error: "error";
            warning: "warning";
        }>;
        message: z.ZodString;
    }, z.core.$strict>>;
    completed_at: z.ZodOptional<z.ZodISODateTime>;
}, z.core.$strict>;
/**
 * Human- and model-readable shape of visual-review.json. The apply step's
 * errors repeat it so a caller that only sees the message can still author a
 * valid review without reading this module.
 */
export declare const VISUAL_REVIEW_SCHEMA_DESCRIPTION: string;
/** A schema-valid starter document for visual-review.json. */
export declare function visualReviewTemplate(checklist?: readonly string[]): VisualReviewDocument;
/** True for an unfinished starter review (the template shape), which is not worth archiving. */
export declare function isTemplateVisualReview(value: unknown): boolean;
/**
 * Keep the last authored review before a quality pass resets visual-review.json.
 * Template-shaped placeholders are ignored; a malformed document is archived
 * verbatim so a human can still recover it.
 */
export declare function archiveVisualReview(reviewPath: string, previousPath?: string): Promise<boolean>;
/** Cap on concurrent per-page image analyses so large decks do not fan out unboundedly. */
export declare const PAGE_ANALYSIS_CONCURRENCY = 4;
/**
 * Build the model-review checklist. `artDirectionReviewChecklist` caps its own output,
 * so when a plan has more pages than the returned items cover, append an explicit note
 * telling the reviewer how many items were omitted rather than truncating silently.
 */
export declare function buildReviewChecklist(designPlan: ArtDirection | undefined): string[];
export declare function computeOverallStatus(report: Pick<PptQualityReport, 'structural_status' | 'render_status' | 'automatic_visual_status' | 'model_visual_status'>): OverallQualityStatus;
export declare class QualityRuntime {
    private readonly pptImage;
    constructor(subprocess: SubprocessRuntime | undefined, sandbox: SandboxProvider | undefined, resources: SessionResourceRegistry, executables?: {
        soffice?: readonly string[];
        pdftoppm?: readonly string[];
    }, fontDirs?: readonly string[], pptImage?: PptImageRuntime);
    refresh(owner: SessionOwner, workspace: string, pptxPathInput: string, modelReviewAvailable: boolean, signal?: AbortSignal, nativeAutomationApproved?: boolean): Promise<PptQualityReport | undefined>;
    evaluate(owner: SessionOwner, workspace: string, pptxPathInput: string, htmlPreviewInputs: string[], reportPathInput: string, visualReviewPathInput: string, expectedPages: number, modelReviewAvailable: boolean, conversion?: Record<string, unknown>, signal?: AbortSignal, nativeAutomationApproved?: boolean): Promise<PptQualityReport>;
    /**
     * Structural report for SVG conversion or when a revised deck still needs rendering.
     *
     * SVG has no HTML previews to compare against and this pass does not ask for
     * a PPTX render, so the two layers that *can* run without either — package
     * structure and image quality — are the two it runs. Everything else is
     * recorded as `not_performed`, which keeps the report honest: `overall_status`
     * stays `unverified` until someone actually calls `ppt_image`.
     */
    evaluateStructural(workspace: string, pptxPathInput: string, reportPathInput: string, visualReviewPathInput: string, expectedPages: number, modelReviewAvailable: boolean, conversion?: Record<string, unknown>, signal?: AbortSignal): Promise<PptQualityReport>;
}
export declare function applyVisualReview(workspace: string, reportPathInput: string, reviewPathInput: string, pptxPathInput?: string): Promise<PptQualityReport>;
