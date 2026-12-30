import type { WebContents } from "electron";
export type TextStyle = {
    bold: boolean;
    italic: boolean;
    fontSize: number;
};
export type StylePatch = Partial<TextStyle>;
type StyleState = {
    [K in keyof TextStyle]: TextStyle[K] | null;
};
export type WordSelection = {
    kind: "word";
    text: string;
    style: StyleState;
    start: number[];
    end: number[];
};
export type SlideSelection = {
    kind: "powerpoint";
    text: string;
    style: StyleState;
    slide: number;
    shapeId: string;
    start: number[];
    end: number[];
};
export type ExcelSelection = {
    kind: "excel";
    sheet: string;
    address: string;
    values: string[][];
    formulas: string[][];
    style: StyleState;
};
type Selection = WordSelection | SlideSelection | ExcelSelection;
export type Snapshot<S extends Selection> = S & {
    selectionId: string;
};
type Matrix = (string | number)[][];
type Operation = {
    op: "read";
} | {
    op: "style";
    style: StylePatch;
} | {
    op: "values";
    values: Matrix;
} | {
    op: "text";
    text: string;
};
declare class Selected<S extends Selection> {
    private readonly wc;
    readonly kind: S["kind"];
    private last?;
    constructor(wc: WebContents, kind: S["kind"]);
    protected execute(action: Operation, id?: string): Promise<Snapshot<S>>;
    getDocumentText(): Promise<string>;
    getSelection(): Promise<Snapshot<S>>;
    setStyle(selectionId: string, style: StylePatch): Promise<Snapshot<S>>;
}
declare class TextAPI<S extends WordSelection | SlideSelection> extends Selected<S> {
    replaceText(selectionId: string, text: string): Promise<void>;
}
export declare class WordAPI extends TextAPI<WordSelection> {
    constructor(wc: WebContents);
}
export declare class PowerPointAPI extends TextAPI<SlideSelection> {
    constructor(wc: WebContents);
}
export declare class ExcelAPI extends Selected<ExcelSelection> {
    constructor(wc: WebContents);
    setValues(selectionId: string, values: Matrix): Promise<Snapshot<ExcelSelection>>;
}
export {};
