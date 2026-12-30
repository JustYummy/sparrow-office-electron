import { WordAPI, ExcelAPI, PowerPointAPI } from "./office-api";
export * from "./office-api";
import { BrowserWindow } from "electron";
export declare function registerOffice(): void;
export declare const officeExtensions: ("docx" | "doc" | "xlsx" | "xls" | "pptx" | "ppt" | "md" | "markdown" | "pdf")[];
export declare function selectOfficeFile(parent?: BrowserWindow, family?: string): Promise<string | undefined>;
export declare function pickOffice(): Promise<{
    close: () => Promise<boolean>;
    window: BrowserWindow;
    file: string;
    source: string;
    api: WordAPI | PowerPointAPI | ExcelAPI | {
        kind: "markdown" | "pdf";
        getDocumentText: () => Promise<string>;
    };
    save: () => Promise<void>;
} | undefined>;
export declare function convertLegacy(path: string): Promise<string>;
export declare function openOffice(path: string, options?: {
    show?: boolean;
    debug?: boolean;
}): Promise<{
    close: () => Promise<boolean>;
    window: BrowserWindow;
    file: string;
    source: string;
    api: WordAPI | PowerPointAPI | ExcelAPI | {
        kind: "markdown" | "pdf";
        getDocumentText: () => Promise<string>;
    };
    save: () => Promise<void>;
}>;
export { createOfficeTools } from "./tools";
export { createAssistant, providers } from "./ai";
export { attachAssistant } from "./panel";
export type { AskOptions } from "./ai";
