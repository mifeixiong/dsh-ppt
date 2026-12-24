//#region src/tool-surface.ts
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
function visibleToolNames(ctx, scope) {
	const tools = ctx.tools;
	if (typeof tools.getAll === "function") try {
		return tools.getAll(scope).map((tool) => tool.name);
	} catch {}
	if (typeof tools.schemas === "function") return tools.schemas(scope).map((tool) => tool.name);
	return [];
}
//#endregion
export { visibleToolNames as t };

//# sourceMappingURL=tool-surface-CwKrNlDF.mjs.map