import { a as tools_exports, o as visibleToolNames } from "./tools-DO_TYlTA.mjs";
import { vt as PptError } from "./quality-C4AE1mB3.mjs";
import { PPT_CORE_TOOL_NAMES, PPT_MODE_TOOL_NAMES } from "./schemas.mjs";
import z from "schemastery";
//#region src/headless.ts
const name = "ppt-headless-bridge";
const inject = ["agentPresets", "tools"];
const Config = z.object({ presetId: z.string().pattern(/^[a-z0-9][a-z0-9-]*$/).default("ppt") });
/**
* The PTC presentation transport. The tool registry synthesizes it into every
* mode-aware view, it is reserved against registration, and it is the host's
* presentation rather than a tool another plugin registered.
*/
const RESERVED_PTC_TRANSPORT = "run_code";
/**
* `tool-web` shows `web_search` per Agent only while that Agent's model route
* can authenticate a search provider. The Web preset has the same property, so
* its absence at mount time is not a composition defect; the tool-web row
* itself is still checked by the preset and by the remaining core names.
*/
const ROUTE_GATED_TOOL_NAMES = /* @__PURE__ */ new Set(["web_search"]);
/**
* Compose one top-level Agent with the PPT tool surface and verify it.
* @param ctx - bridge context carrying the preset registry and tool service.
* @param config - preset identity whose composition this bridge reproduces.
* @param agent - Agent the stock runner created for this one-shot run.
*/
async function compose(ctx, config, agent) {
	if (agent.session.header.origin === "subagent") return;
	await ctx.agentPresets.resolve(config.presetId);
	await agent.ctx.plugin(tools_exports).await();
	const visible = visibleToolNames(ctx, agent).sort();
	if (visible.length === 0) throw new PptError("PPT_CAPABILITY_UNAVAILABLE", "PPT headless tool surface unavailable: the host exposes no readable tool registry");
	const allowed = new Set(PPT_MODE_TOOL_NAMES);
	const unexpected = visible.filter((toolName) => !allowed.has(toolName) && toolName !== RESERVED_PTC_TRANSPORT);
	const missing = PPT_CORE_TOOL_NAMES.filter((toolName) => !visible.includes(toolName) && !ROUTE_GATED_TOOL_NAMES.has(toolName));
	if (unexpected.length > 0 || missing.length > 0) throw new PptError("PPT_CAPABILITY_UNAVAILABLE", `PPT headless tool surface mismatch; unexpected: ${unexpected.join(", ") || "none"}; missing: ${missing.join(", ") || "none"}`);
}
function apply(ctx, config) {
	ctx.on("agent/created", async ({ agent }) => {
		await compose(ctx, config, agent);
	});
}
//#endregion
export { Config, apply, inject, name };

//# sourceMappingURL=headless.mjs.map