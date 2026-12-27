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
import type { Context } from '@deepseek-ai/cordis';
import z from 'schemastery';
import { PptError, PPT_ERROR_CODES, type PptErrorCode } from './errors.ts';
import { createPptRuntime, type NativeRenderApproval, type PptRuntime, type PptRuntimeOptions } from './runtime.ts';
import { PPT_CORE_TOOL_NAMES, PPT_MODE_TOOL_NAMES, PPT_OFFICE_TOOL_NAMES, PPT_TOOL_NAMES, type PptToolName } from './schemas.ts';
declare module '@deepseek-ai/cordis' {
    interface Context {
        pptRuntime: PptRuntime;
    }
}
export { createPptRuntime, PptError, PPT_ERROR_CODES, PPT_CORE_TOOL_NAMES, PPT_MODE_TOOL_NAMES, PPT_OFFICE_TOOL_NAMES, PPT_TOOL_NAMES, };
export type { NativeRenderApproval, PptErrorCode, PptRuntime, PptRuntimeOptions, PptToolName };
export declare const name = "dsh-ppt";
export declare const inject: string[];
export interface Config {
    presetId: string;
    pythonExecutable: string;
    browserExecutable: string;
    fontDirs: string[];
    outputRoot: string;
    nativeRenderApproval: NativeRenderApproval;
}
export declare const Config: z<Schemastery.ObjectS<{
    presetId: z<string, string>;
    pythonExecutable: z<string, string>;
    browserExecutable: z<string, string>;
    fontDirs: z<string[], string[]>;
    outputRoot: z<string, string>;
    nativeRenderApproval: z<"allow" | "ask", "allow" | "ask">;
}>, Schemastery.ObjectT<{
    presetId: z<string, string>;
    pythonExecutable: z<string, string>;
    browserExecutable: z<string, string>;
    fontDirs: z<string[], string[]>;
    outputRoot: z<string, string>;
    nativeRenderApproval: z<"allow" | "ask", "allow" | "ask">;
}>>;
export declare function assertSupportedPlatform(platform?: NodeJS.Platform): void;
/**
 * Provide the host-plane PPT runtime. The model-facing PPT preset is declared by
 * this package's `cordis.patch.yml`, because the DSH agent-preset registry
 * composes presets from ordinary plugin rows and no longer scans
 * `<dshHome>/.agent-presets`.
 */
export declare function apply(ctx: Context, config: Config): Promise<void>;
