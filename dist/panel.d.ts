import { WebContentsView, type BrowserWindow } from "electron";
import { createAssistant } from "./ai";
export declare function attachAssistant(doc: {
    window: BrowserWindow;
    api: Parameters<typeof createAssistant>[0];
}, transport?: typeof fetch): Promise<{
    toggle: () => Promise<void>;
    view: WebContentsView;
}>;
