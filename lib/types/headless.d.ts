/**
 * Headless compatibility bridge for the DSH 0.4 one-shot runner.
 *
 * DSH 0.4's stock `headless-runner` owns the one-shot contract: stdin tasks,
 * `--json`, `--session-id`, permission and approval options, `--add-dir` grants,
 * output, and exit codes. It creates its Agent with no agent preset, and it
 * refuses to adopt a Session that records one, so the PPT preset cannot be
 * mounted through the preset registry here without losing `--session-id`.
 * Instead, `cordis.patch.yml` puts the preset's persona and ask-user rows on
 * the headless host plane, and this bridge mounts the preset's `ppt-tools` row
 * in each top-level Agent's own scope before the stock runner submits the
 * task. The Agent scope is what `tools.restrict()` and the tool-surface audit
 * need, and the Session records no `agent-preset/selected`, so a later
 * `--session-id` run can adopt it. This plugin never reads stdin, writes
 * output, or exits the process itself.
 */
import type { Context } from '@deepseek-ai/cordis';
import z from 'schemastery';
export declare const name = "ppt-headless-bridge";
export declare const inject: string[];
export interface Config {
    presetId: string;
}
export declare const Config: z<Schemastery.ObjectS<{
    presetId: z<string, string>;
}>, Schemastery.ObjectT<{
    presetId: z<string, string>;
}>>;
export declare function apply(ctx: Context, config: Config): void;
