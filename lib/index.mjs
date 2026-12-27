import { ut as isSupportedPlatform, vt as PPT_ERROR_CODES, yt as PptError } from "./quality-rq_vwbDO.mjs";
import { t as createPptRuntime } from "./runtime-z1lhzfKr.mjs";
import { PPT_CORE_TOOL_NAMES, PPT_MODE_TOOL_NAMES, PPT_OFFICE_TOOL_NAMES, PPT_TOOL_NAMES } from "./schemas.mjs";
import z from "schemastery";
//#region src/index.ts
/*!
* DSH PPT — host-plane entry for the PPT design plugin.
*
* Project home : https://github.com/mifeixiong/dsh-ppt
*
* DSH PPT is an independent project. It originated from yejiming/dsh-ppt (MIT);
* that attribution is kept in LICENSE and the READMEs. Keep this header in step
* with package.json (repository / homepage / bugs / dsh.install) and
* dsh-plugin.json (id / source.repository).
*/
const name = "dsh-ppt";
const inject = ["sandbox", "subprocess"];
const Config = z.object({
	presetId: z.string().pattern(/^[a-z0-9][a-z0-9-]*$/).default("ppt"),
	pythonExecutable: z.string().default(process.platform === "win32" ? "python" : "python3"),
	browserExecutable: z.string().default(""),
	fontDirs: z.array(z.string()).default([]),
	outputRoot: z.string().default("ppt-output"),
	nativeRenderApproval: z.union([z.const("ask"), z.const("allow")]).default("ask")
});
function assertSupportedPlatform(platform = process.platform) {
	if (!isSupportedPlatform(platform)) throw new PptError("PPT_PLATFORM_UNSUPPORTED", `PPT mode supports macOS, Linux, and Windows; unsupported platform: ${platform}`);
}
/**
* Provide the host-plane PPT runtime. The model-facing PPT preset is declared by
* this package's `cordis.patch.yml`, because the DSH agent-preset registry
* composes presets from ordinary plugin rows and no longer scans
* `<dshHome>/.agent-presets`.
*/
async function apply(ctx, config) {
	assertSupportedPlatform();
	const runtime = createPptRuntime({
		context: ctx,
		pythonExecutable: config.pythonExecutable,
		browserExecutable: config.browserExecutable || void 0,
		fontDirs: config.fontDirs,
		outputRoot: config.outputRoot,
		nativeRenderApproval: config.nativeRenderApproval
	});
	ctx.provide("pptRuntime", runtime);
	ctx.effect(() => () => runtime.dispose(), "dsh-ppt: dispose runtime resources");
}
//#endregion
export { Config, PPT_CORE_TOOL_NAMES, PPT_ERROR_CODES, PPT_MODE_TOOL_NAMES, PPT_OFFICE_TOOL_NAMES, PPT_TOOL_NAMES, PptError, apply, assertSupportedPlatform, createPptRuntime, inject, name };

//# sourceMappingURL=index.mjs.map