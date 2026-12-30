"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.protectDocument = protectDocument;
const electron_1 = require("electron");
const documents = new Map();
const approved = new Set();
const closing = new Map();
let reviewing = false;
let committed = false;
async function review(windows) {
    let current = windows[0];
    try {
        for (const win of windows) {
            current = win;
            if (!(await documents.get(win)?.prepare()))
                return false;
        }
        for (const win of windows) {
            current = win;
            if (!(await documents.get(win)?.valid()))
                throw Error("文档在确认期间发生了变化，请检查后再关闭。");
        }
        return true;
    }
    catch (error) {
        if (current && !current.isDestroyed()) {
            await electron_1.dialog.showMessageBox(current, {
                type: "warning",
                message: "未关闭文档",
                detail: error instanceof Error ? error.message : "请检查文件是否已保存。",
                buttons: ["返回编辑"],
            });
        }
        return false;
    }
}
async function quitAll() {
    const focused = electron_1.BrowserWindow.getFocusedWindow();
    const windows = [...documents.keys()].sort((a, b) => Number(b === focused) - Number(a === focused));
    if (!(await review(windows)) ||
        documents.size !== windows.length ||
        windows.some((w) => !documents.has(w)))
        return;
    for (const w of windows)
        approved.add(w);
    committed = true;
    electron_1.app.quit();
    // Another host listener may have vetoed this quit.
    setImmediate(() => {
        committed = false;
        approved.clear();
    });
}
electron_1.app.on("before-quit", (event) => {
    if (committed || !documents.size)
        return;
    event.preventDefault();
    if (reviewing || closing.size)
        return;
    reviewing = true;
    void quitAll().finally(() => {
        reviewing = false;
    });
});
function protectDocument(win, name, state) {
    const project = () => win.templateProject;
    const wc = win.webContents;
    const snapshot = async () => {
        // Read the live edit state too. Cell input and queued saves can precede IPC.
        const changed = await wc.executeJavaScript(`(async()=>{
      if(window.markdownState)return window.markdownState.snapshot();
      if(_eoPrintRunning)await _eoPrintRunning.ended;
      const writes=Array.from(_eoWrites);
      if(writes.length && !(await Promise.all(writes)).every(Boolean))
        throw Error("保存未完成，请检查文件后重试。");
      window.__sparrowCloseRevision = _eoRevision();
      return _eoHasUnsavedChanges();
   })()`);
        if (state().busy)
            throw Error("文档正在保存，请稍后重试。");
        return changed || state().dirty || !!project()?.dirty();
    };
    let discard = false;
    const valid = async () => !state().busy &&
        (await wc.executeJavaScript(`window.markdownState ? window.markdownState.valid(${discard}) : _eoSameRevision(window.__sparrowCloseRevision) && !_eoPrintRunning && !_eoWrites.size && !_eoSavesPending && (${discard} || !_eoHasUnsavedChanges())`)) &&
        !state().busy &&
        !project()?.busy() && (discard || (!state().dirty && !project()?.dirty()));
    documents.set(win, {
        valid,
        async prepare() {
            discard = false;
            if (!(await snapshot()))
                return true;
            if (win.isMinimized())
                win.restore();
            win.show();
            const { response } = await electron_1.dialog.showMessageBox(win, {
                type: "question",
                message: "要保存对“" + name + "”的修改吗？",
                detail: "如果不保存，本次未保存的修改将丢失。",
                buttons: ["保存", "不保存", "取消"],
                defaultId: 0,
                cancelId: 2,
                noLink: true,
            });
            if (response === 1) {
                discard = true;
                return true;
            }
            if (response !== 0)
                return false;
            if (project()) {
                if (!await project().save())
                    return false;
            }
            else
                await wc.executeJavaScript(`(async()=>{
        const request = window.__sparrowClosingSave = {};
        try { await window.sparrowSave() }
        catch (err) { throw new Error(request.error || err.message) }
        finally { delete window.__sparrowClosingSave }
      })()`);
            if (await snapshot())
                throw Error("修改尚未完全保存，请检查文档。");
            return true;
        },
    });
    function close() {
        if (win.isDestroyed())
            return Promise.resolve(true);
        if (reviewing)
            return Promise.resolve(false);
        const job = closing.get(win);
        if (job)
            return job;
        const task = review([win])
            .then(async (ok) => {
            if (!ok || win.isDestroyed())
                return win.isDestroyed();
            approved.add(win);
            return new Promise((resolve) => {
                win.once("closed", () => resolve(true));
                win.close();
            });
        })
            .finally(() => closing.delete(win));
        closing.set(win, task);
        return task;
    }
    win.on("close", (event) => {
        if (approved.has(win))
            return;
        event.preventDefault();
        void close();
    });
    wc.on("will-prevent-unload", (event) => {
        if (approved.has(win))
            event.preventDefault();
    });
    win.once("closed", () => {
        documents.delete(win);
        approved.delete(win);
    });
    return close;
}
