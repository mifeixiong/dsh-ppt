/**
 * The second wave of rahoo.online asset generators: sunburst rays, nested
 * polygons, symbol fields, ring arrays, Y2K rings, HUD arcs, the noise-driven
 * polygon grid and the full barcode tool.
 *
 * They live in their own module because each one carries a specific geometry
 * vocabulary; the registry in pattern.ts merges them into one catalogue so the
 * PPT visual tool keeps a single surface.
 */
import type { PatternGenerator } from './pattern.ts';
export declare const EXTRA_PATTERNS: readonly PatternGenerator[];
