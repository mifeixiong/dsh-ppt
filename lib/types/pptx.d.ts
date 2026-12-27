import type { BrowserRuntime } from './browser.ts';
import type { DeckIR } from './ir.ts';
import { type PptOutline } from './outline.ts';
import type { SessionOwner } from './session-resources.ts';
import { type SlideTransitionPlan } from './transitions.ts';
import { type AnimationPlan } from './animation.ts';
import { type ShapeSpec } from './svg-ooxml.ts';
export type PptFallbackMode = 'reject' | 'rasterize-element';
export interface RasterizedElementRecord {
    page: number;
    element_id: string;
    reason: string;
    image_path: string;
}
export interface PptCreateResult {
    pptx_path: string;
    page_count: number;
    native_element_count: number;
    rasterized_elements: RasterizedElementRecord[];
    structural_status: 'passed';
}
export interface PptxPackageInspection {
    pageCount: number;
    widthEmu: number;
    heightEmu: number;
    entries: string[];
}
/**
 * Hard caps applied while a PPTX archive is decompressed. A hostile or corrupt
 * package can otherwise advertise huge uncompressed sizes and exhaust memory
 * before any structural check gets a chance to reject it.
 */
export interface PptxUnzipLimits {
    maxEntryBytes?: number;
    maxTotalBytes?: number;
}
export declare const PPTX_UNZIP_LIMITS: {
    readonly maxEntryBytes: number;
    readonly maxTotalBytes: number;
};
/**
 * Decompress a PPTX once under explicit size limits. Quality runs reuse the
 * returned map across structural, image, and CJK checks instead of unzipping
 * the same archive several times.
 */
export declare function unzipPptxPackage(data: Uint8Array, limits?: PptxUnzipLimits): Record<string, Uint8Array>;
export declare function inspectPptxPackage(data: Uint8Array, expectedPages: number, preloaded?: Record<string, Uint8Array>): PptxPackageInspection;
export declare function createPptx(browser: BrowserRuntime, owner: SessionOwner, workspace: string, htmlPathInput: string, outlinePathInput: string, outputPathInput: string, fallbackMode?: PptFallbackMode, signal?: AbortSignal, transitions?: SlideTransitionPlan, animations?: AnimationPlan, fontDirs?: readonly string[]): Promise<PptCreateResult>;
export interface WriteDeckPptxOptions {
    /** The slide tree to write. Every authoring lane produces one. */
    ir: DeckIR;
    outline: PptOutline;
    workspace: string;
    artifactRoot: string;
    outputPath: string;
    signal?: AbortSignal;
    transitions?: SlideTransitionPlan;
    animations?: AnimationPlan;
    /** Elements already degraded to images by the caller; the writer only records them. */
    rasterized?: readonly RasterizedElementRecord[];
    /**
     * Native DrawingML replacements, keyed by page. Each spec replaces the
     * placeholder `<p:sp>` whose name matches its id, after pptxgenjs has written
     * the package. Used by the SVG lane; the other lanes never set it.
     */
    nativeShapes?: ReadonlyMap<number, readonly ShapeSpec[]>;
    subject?: string;
}
/** Both HTML and SVG share this writer, OOXML validation and atomic commit. */
export declare function writeDeckPptx(options: WriteDeckPptxOptions): Promise<PptCreateResult>;
