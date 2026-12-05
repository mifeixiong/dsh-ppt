import type { Context } from '@deepseek-ai/cordis';
export declare const DESIGN_REFERENCE_NAME = "dsh-ppt-design-reference";
export declare function readDesignReference(signal?: AbortSignal): Promise<{
    description: string;
    content: string;
} | undefined>;
export declare function registerDesignReference(ctx: Context): void;
