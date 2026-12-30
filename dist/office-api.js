"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.ExcelAPI = exports.PowerPointAPI = exports.WordAPI = void 0;
const document_1 = require("./document");
const node_crypto_1 = require("node:crypto");
// Serialized as a fixed function in the isolated document window. Only JSON
// arguments cross the boundary. Never evaluate a caller-supplied method name.
function inEditor(kind, action, expected) {
    const { editor: e, ew: w } = _getEditor();
    if (!e)
        throw Error("EDITOR_NOT_READY");
    const excel = kind === "excel";
    const doc = e.WordControl?.m_oLogicDocument;
    const ctrl = kind === "powerpoint" ? doc.GetCurrentController() : null;
    const shape = ctrl?.selectedObjects?.[0];
    const target = ctrl?.getTargetDocContent();
    const sheet = excel ? e.wbModel.getWorksheet(e.wbModel.getActive()) : null;
    const box = sheet?.selectionRange.getLast();
    const positions = (start) => (target || doc)
        .GetContentPosition(true, start, [])
        .map((x) => x.Position);
    function read() {
        if (excel) {
            if (_eoEditingCell ||
                e.wb.getWorksheet().objectRender.selectedGraphicObjectsExists() ||
                sheet.selectionRange.ranges.length !== 1)
                throw Error("SELECT_ONE_CELL_RANGE");
            const { r1, r2, c1, c2 } = box;
            if ((r2 - r1 + 1) * (c2 - c1 + 1) > 1000)
                throw Error("RANGE_LIMIT_1000");
            const values = [], formulas = [];
            let style;
            for (let r = r1; r <= r2; r++) {
                const row = [], fx = [];
                for (let c = c1; c <= c2; c++) {
                    const cell = sheet.getRange3(r, c, r, c);
                    if (cell.hasMerged())
                        throw Error("MERGED_CELLS_UNSUPPORTED");
                    row.push(String(cell.getValue() ?? ""));
                    fx.push(cell.getFormula() || "");
                    const font = cell.getFont();
                    const current = {
                        bold: !!font.getBold(),
                        italic: !!font.getItalic(),
                        fontSize: font.getSize(),
                    };
                    if (!style)
                        style = current;
                    else
                        for (const key of ["bold", "italic", "fontSize"])
                            if (style[key] !== current[key])
                                style[key] = null;
                }
                values.push(row);
                formulas.push(fx);
            }
            return {
                kind,
                sheet: e.asc_getWorksheetName(e.asc_getActiveWorksheetIndex()),
                address: box.getName(),
                values,
                formulas,
                style,
            };
        }
        if (ctrl &&
            (!shape ||
                ctrl.selectedObjects.length !== 1 ||
                !target ||
                target !== shape.getDocContent?.()))
            throw Error("SELECT_SLIDE_TEXT");
        const raw = e.asc_GetSelectedText(false, { NewLineSeparator: "\n" });
        if (typeof raw !== "string" || !raw.length)
            throw Error("SELECT_TEXT");
        if (raw.length > 50000)
            throw Error("TEXT_LIMIT_50000");
        const props = doc.GetCalculatedTextPr();
        const style = {
            bold: props.Bold ?? null,
            italic: props.Italic ?? null,
            fontSize: props.FontSize ?? null,
        };
        return {
            kind,
            text: raw.replace(/\r?\n$/, ""),
            style,
            start: positions(true),
            end: positions(false),
            ...(ctrl
                ? { slide: doc.CurPage + 1, shapeId: String(shape.Get_Id()) }
                : {}),
        };
    }
    const before = read();
    if (action.op === "read")
        return before;
    if (JSON.stringify(before) !== expected)
        throw Error("STALE_SELECTION");
    if (!e.canEdit() || e.collaborativeEditing?.getGlobalLock?.())
        throw Error("READ_ONLY");
    if (excel && sheet.getSheetProtection())
        throw Error("PROTECTED_SHEET");
    if (action.op === "style") {
        const { bold, italic, fontSize } = action.style;
        if (bold !== undefined)
            excel ? e.asc_setCellBold(bold) : e.put_TextPrBold(bold);
        if (italic !== undefined)
            excel ? e.asc_setCellItalic(italic) : e.put_TextPrItalic(italic);
        if (fontSize !== undefined)
            excel ? e.asc_setCellFontSize(fontSize) : e.put_TextPrFontSize(fontSize);
        const after = read();
        for (const k of Object.keys(action.style))
            if (after.style?.[k] !== action.style[k])
                throw Error("STYLE_NOT_APPLIED");
        return after;
    }
    if (action.op === "text" && !excel) {
        return new Promise((resolve, reject) => {
            const timeout = setTimeout(() => reject(Error("PASTE_TIMEOUT")), 5000);
            const done = () => {
                clearTimeout(timeout);
                resolve(null);
            };
            e.asc_PasteData(w.AscCommon.c_oAscClipboardDataFormat.Text, action.text, null, action.text, false, done, true, () => {
                clearTimeout(timeout);
                reject(Error("PASTE_REFUSED"));
            });
        });
    }
    if (action.op === "values" && excel) {
        if (action.values.length !== box.r2 - box.r1 + 1 ||
            action.values.some((row) => row.length !== box.c2 - box.c1 + 1))
            throw Error("RANGE_SIZE_MISMATCH");
        const history = w.AscCommon.History;
        history.Create_NewPoint();
        history.StartTransaction();
        try {
            const range = w.AscBuilder.Cell.Api.GetActiveSheet().GetRange(box.getName());
            if (!range.SetValue(action.values))
                throw Error("VALUES_NOT_APPLIED");
        }
        finally {
            history.EndTransaction();
        }
        e.wb.getWorksheet().draw();
        return read();
    }
    throw Error("WRONG_EDITOR");
}
class Selected {
    wc;
    kind;
    last;
    constructor(wc, kind) {
        this.wc = wc;
        this.kind = kind;
    }
    async execute(action, id) {
        if (this.wc.isDestroyed())
            throw Error("EDITOR_CLOSED");
        let expected;
        if (action.op !== "read") {
            if (!this.last || this.last.selectionId !== id)
                throw Error("STALE_SELECTION");
            expected = this.last.json;
            this.last = undefined;
        }
        const args = JSON.stringify([this.kind, action, expected]);
        const result = await this.wc.executeJavaScript("(async()=>{try{return {data:await (" +
            inEditor.toString() +
            ")(..." +
            args +
            ")}}catch(e){return {error:e.message||String(e)}}})()");
        if (result.error)
            throw Error(result.error);
        const data = result.data;
        if (!data)
            return data;
        const selectionId = (0, node_crypto_1.randomUUID)();
        this.last = { selectionId, json: JSON.stringify(data) };
        return { ...data, selectionId };
    }
    getDocumentText() {
        return (0, document_1.documentText)(this.wc, this.kind);
    }
    getSelection() {
        return this.execute({ op: "read" });
    }
    setStyle(selectionId, style) {
        if (!style ||
            typeof style !== "object" ||
            !Object.keys(style).length ||
            Object.entries(style).some(([k, v]) => k === "fontSize"
                ? typeof v !== "number" || !Number.isInteger(v) || v < 6 || v > 96
                : !["bold", "italic"].includes(k) || typeof v !== "boolean"))
            throw Error("INVALID_STYLE");
        return this.execute({ op: "style", style }, selectionId);
    }
}
class TextAPI extends Selected {
    async replaceText(selectionId, text) {
        if (typeof text !== "string" ||
            !text.length ||
            text.length > 10000 ||
            /[\x00-\x1f]/.test(text))
            throw Error("INVALID_PLAIN_TEXT");
        await this.execute({ op: "text", text }, selectionId);
    }
}
class WordAPI extends TextAPI {
    constructor(wc) {
        super(wc, "word");
    }
}
exports.WordAPI = WordAPI;
class PowerPointAPI extends TextAPI {
    constructor(wc) {
        super(wc, "powerpoint");
    }
}
exports.PowerPointAPI = PowerPointAPI;
class ExcelAPI extends Selected {
    constructor(wc) {
        super(wc, "excel");
    }
    setValues(selectionId, values) {
        if (!Array.isArray(values) ||
            !values.length ||
            values.length > 1000 ||
            values.some((row) => !Array.isArray(row) ||
                !row.length ||
                row.length > 1000 ||
                row.some((v) => typeof v === "number"
                    ? !Number.isFinite(v)
                    : typeof v !== "string" || v.length > 10000 || /^\s*=/.test(v))) ||
            JSON.stringify(values).length > 100000)
            throw Error("INVALID_CELL_VALUES");
        return this.execute({ op: "values", values }, selectionId);
    }
}
exports.ExcelAPI = ExcelAPI;
