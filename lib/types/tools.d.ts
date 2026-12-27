import type { Context } from '@deepseek-ai/cordis';
export declare const name = "dsh-ppt-tools";
export declare const inject: string[];
/**
 * Native-app backends this call would actually attempt to launch. LibreOffice
 * renders headless inside the sandbox and never needs the native-automation
 * approval; a native backend whose application is absent on this machine is
 * skipped by renderer discovery before any process is launched.
 */
export declare function requestedNativeBackends(platform: NodeJS.Platform, backend: string, exists?: (candidates: readonly string[]) => Promise<boolean>): Promise<Array<'keynote' | 'powerpoint'>>;
/** Register the package-owned surface. Individual executors replace these stubs as their tasks land. */
export declare function apply(ctx: Context): void;
