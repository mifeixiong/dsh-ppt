import type { Context } from '@deepseek-ai/cordis';
/**
 * Read the tool names a scope sees across DSH tool-registry generations.
 *
 * 0.2.2 exposed `ctx.tools.schemas()`; 0.2.3 replaces it with the root
 * registry's `getAll()` and removes `schemas()`. A composition without a
 * selected root makes `getAll()` throw, so that failure falls through to the
 * legacy reader and finally to an empty list.
 * @param ctx - plugin context whose `tools` service is read.
 * @param scope - viewing Agent or preset; omitted reads the unscoped view.
 * @returns tool names in registration order.
 */
export declare function visibleToolNames(ctx: Context, scope?: unknown): string[];
