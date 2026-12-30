"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.documentText = documentText;
// Runs in the editor. Read the live model without moving the selection.
function extract(kind) {
    const { editor, ew } = _getEditor();
    const builder = ew.AscBuilder;
    let content = "";
    const add = (s) => {
        if (content.length + s.length > 240000)
            throw Error("全文超过 24 万字符，请改用选区。");
        content += s;
    };
    try {
        if (kind === "word")
            add(builder.Word.Api.GetDocument().GetText({ ParaSeparator: "\n" }));
        if (kind === "excel") {
            let budget = 30000;
            for (const sheet of builder.Cell.Api.GetSheets()) {
                if (!sheet.GetVisible())
                    continue;
                const range = sheet.GetUsedRange(), box = range.range.bbox;
                budget -= (box.r2 + 1) * (box.c2 + 1);
                if (budget < 0)
                    throw Error("工作表使用范围超过 30000 格，请改用选区。");
                add("工作表 " + sheet.GetName() + "\n");
                const values = range.GetValue();
                for (const row of Array.isArray(values) ? values : [[values]])
                    add(JSON.stringify(row) + "\n");
            }
        }
        if (kind === "powerpoint") {
            const visit = (shape) => {
                const body = shape.getDocContent?.();
                if (body)
                    add(body.GetText({ ParaSeparator: "\n" }) + "\n");
                for (const child of shape.spTree ?? [])
                    visit(child);
                for (const row of shape.graphicObject?.Content ?? []) {
                    if (Array.isArray(row.Content))
                        for (const cell of row.Content) {
                            if (typeof cell.Content?.GetText === "function")
                                add(cell.Content.GetText({}) + "\t");
                        }
                    add("\n");
                }
            };
            const slides = editor.WordControl.m_oLogicDocument.Slides;
            slides.forEach((slide, i) => {
                add("第 " + (i + 1) + " 页\n");
                slide.cSld.spTree.forEach(visit);
            });
        }
        if (!content.trim())
            throw Error("未提取到文档文字。");
        return { content };
    }
    catch (e) {
        return { error: e instanceof Error ? e.message : String(e) };
    }
}
async function documentText(wc, kind) {
    if (wc.isDestroyed())
        throw Error("EDITOR_CLOSED");
    const result = await wc.executeJavaScript("(" + extract.toString() + ")(" + JSON.stringify(kind) + ")");
    if (result.error)
        throw Error(result.error);
    return result.content;
}
