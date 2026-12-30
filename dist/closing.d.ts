import { BrowserWindow } from "electron";
export declare function protectDocument(win: BrowserWindow, name: string, state: () => {
    dirty: boolean;
    busy: boolean;
}): () => Promise<boolean>;
