export interface ElementEditReplace {
    /** Literal text to find, matched across run boundaries inside one paragraph. */
    find: string;
    /** Literal replacement; it inherits the formatting of the run where the match starts. */
    with: string;
    /** Replace every occurrence when true; only the first occurrence otherwise. */
    all?: boolean;
}
export interface ElementEdit {
    /** 1-based slide number. */
    page: number;
    /** Shape name (`p:cNvPr/@name`), which is the authored `data-ppt-id`. */
    id: string;
    /** Replace the whole text, keeping the first paragraph/run formatting; `\n` splits paragraphs. */
    text?: string;
    /** Literal text replacement across runs, preserving each run's formatting. */
    replace?: ElementEditReplace;
    /** `#RRGGBB` sets a solid fill; `null` or `'none'` removes the fill. */
    fill?: string | null;
    /** `#RRGGBB` recolours every run (and paragraph-end run properties) in the text body. */
    text_color?: string;
    /** Position/size in px on the 1280x720 canvas; converted at 9525 EMU per px. */
    x?: number;
    y?: number;
    w?: number;
    h?: number;
}
export interface ElementEditChange {
    page: number;
    id: string;
    /** Edit fields that actually changed the slide XML. */
    fields: string[];
}
export interface ElementEditResult {
    bytes: Uint8Array;
    updated_pages: number[];
    edits_applied: number;
    changes: ElementEditChange[];
    warnings: string[];
}
/**
 * Apply literal edits to named shapes in an existing deck. The input bytes are
 * never modified; the returned package reuses every untouched zip entry as-is
 * and only re-encodes slide parts whose XML changed.
 */
export declare function applyElementEdits(pptx: Uint8Array, edits: readonly ElementEdit[]): ElementEditResult;
