export interface ArtifactPaths {
    root: string;
    outline: string;
    designPlan: string;
    html: string;
    pptx: string;
    assets: string;
    images: string;
    sourceManifest: string;
    preview: string;
    report: string;
    visualReview: string;
}
export declare function slugify(value: string): string;
/** Fixed file layout inside one artifact directory, independent of how it was allocated. */
export declare function artifactPathsForRoot(root: string): ArtifactPaths;
export declare function allocateArtifactDirectory(workspace: string, title: string, outputRoot?: string): Promise<ArtifactPaths>;
/**
 * Reopen an artifact directory a previous call already allocated, so a retried
 * `ppt_outline` updates the same outline.json / design-plan.json instead of
 * leaving `-2`, `-3` orphan directories behind. The existing source manifest is
 * kept; the directory layout is repaired when a subdirectory is missing.
 *
 * Reuse is deliberately narrow: the directory must live strictly below the
 * configured output root, must already carry an artifact marker (outline.json
 * or assets/source-manifest.json), and every fixed subpath must resolve back
 * inside that directory so symlinks cannot redirect writes or the stale-plan
 * cleanup outside it.
 */
export declare function prepareExistingArtifactDirectory(workspace: string, artifactDir: string, outputRoot?: string): Promise<ArtifactPaths>;
export interface SourceAssetRecord {
    original_url: string;
    source_page: string;
    fetched_at: string;
    author: string | null;
    license: string;
    license_url: string | null;
    local_path: string;
    sha256: string;
}
export declare class SourceManifest {
    private readonly workspace;
    readonly path: string;
    private queue;
    constructor(workspace: string, path: string);
    append(record: Omit<SourceAssetRecord, 'local_path' | 'sha256'> & {
        localFile: string;
    }): Promise<SourceAssetRecord>;
}
export declare function assertFileLimit(path: string, maxBytes: number): Promise<void>;
export declare function safeAssetFilename(title: string, url: URL, fallback?: string): string;
