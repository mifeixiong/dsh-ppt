/**
 * Deterministic value-noise toolbox shared by the generative artwork: contours,
 * the noise-driven polygon grid and the isometric prism terrain all sample the
 * same field so a deck that mixes them reads as one landscape.
 *
 * Everything here is pure and seeded: the same seed and scale always produce the
 * same field, which is what lets a regenerated deck keep its artwork byte for
 * byte.
 */
export declare function clamp01(value: number): number;
/** Deterministic 32-bit PRNG (mulberry32). */
export declare function prng(seed: number): () => number;
/** Bilinearly interpolated value noise in [0, 1). */
export declare function valueNoise(x: number, y: number, seed: number): number;
export interface FbmOptions {
    octaves?: number;
    seed?: number;
    gain?: number;
    lacunarity?: number;
}
/** Fractal Brownian motion built from value noise, normalised to [0, 1]. */
export declare function fbm2(x: number, y: number, options?: FbmOptions): number;
/** Ridged variant: sharp crests instead of rolling hills. */
export declare function ridge2(x: number, y: number, options?: FbmOptions): number;
/** Sample a rectangular field into a rows x columns matrix. */
export declare function noiseField(rows: number, columns: number, scale: number, options?: FbmOptions): number[][];
/**
 * Pick a cutoff that fills approximately "ratio" of a field: the value is the
 * matching quantile, so "fill 40% of the cells" is a parameter instead of a
 * magic threshold that depends on the noise settings.
 */
export declare function quantileCutoff(field: number[][], ratio: number): number;
