export type AskOptions = {
    scope?: "selection" | "document";
    onText?: (delta: string) => void;
    onTool?: (name: string) => void;
};
import type { WordAPI, ExcelAPI, PowerPointAPI, StylePatch } from "./office-api";
export declare const providers: {
    readonly openai: {
        readonly name: "OpenAI";
        readonly url: "https://api.openai.com/v1/chat/completions";
        readonly env: "OPENAI_API_KEY";
        readonly model: "gpt-4.1-mini";
    };
    readonly deepseek: {
        readonly name: "DeepSeek";
        readonly url: "https://api.deepseek.com/chat/completions";
        readonly env: "DEEPSEEK_API_KEY";
        readonly model: "deepseek-flash";
    };
    readonly doubao: {
        readonly name: "豆包 · 火山方舟";
        readonly url: "https://ark.cn-beijing.volces.com/api/v3/chat/completions";
        readonly env: "ARK_API_KEY";
        readonly model: "";
    };
    readonly qwen: {
        readonly name: "通义千问 · 北京";
        readonly url: "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions";
        readonly env: "DASHSCOPE_API_KEY";
        readonly model: "qwen-plus";
    };
};
type Provider = keyof typeof providers;
type Editor = WordAPI | ExcelAPI | PowerPointAPI;
type Selection = Awaited<ReturnType<Editor["getSelection"]>>;
type Edit = {
    style?: StylePatch;
    text?: string;
    values?: (number | string)[][];
};
export declare function createAssistant(api: Editor, transport?: typeof fetch): {
    list(): ({
        id: "openai" | "deepseek" | "doubao" | "qwen";
        name: "OpenAI" | "DeepSeek" | "豆包 · 火山方舟" | "通义千问 · 北京";
        model: "" | "gpt-4.1-mini" | "deepseek-flash" | "qwen-plus";
        configured: boolean;
        saved: boolean;
        locked: boolean;
    } | {
        id: "openai" | "deepseek" | "doubao" | "qwen";
        name: "OpenAI" | "DeepSeek" | "豆包 · 火山方舟" | "通义千问 · 北京";
        model: string;
        configured: boolean;
        saved: boolean;
        locked?: undefined;
    })[];
    configure(id: Provider, model: string, key: string, remember?: boolean): void;
    forget(id: Provider): void;
    check(id: Provider): Promise<{
        ok: boolean;
        reply: string;
        edit: Edit;
        selection: Selection | undefined;
        proposal: string | undefined;
        model: string;
        requests: number;
        steps: number;
    }>;
    cancel(): void;
    clear: () => void;
    ask(id: Provider, prompt: string, options?: AskOptions): Promise<{
        ok: boolean;
        reply: string;
        edit: Edit;
        selection: Selection | undefined;
        proposal: string | undefined;
        model: string;
        requests: number;
        steps: number;
    }>;
    apply(proposal: string): Promise<void>;
};
export {};
