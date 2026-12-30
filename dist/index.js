"use strict";
var __createBinding = (this && this.__createBinding) || (Object.create ? (function(o, m, k, k2) {
    if (k2 === undefined) k2 = k;
    var desc = Object.getOwnPropertyDescriptor(m, k);
    if (!desc || ("get" in desc ? !m.__esModule : desc.writable || desc.configurable)) {
      desc = { enumerable: true, get: function() { return m[k]; } };
    }
    Object.defineProperty(o, k2, desc);
}) : (function(o, m, k, k2) {
    if (k2 === undefined) k2 = k;
    o[k2] = m[k];
}));
var __exportStar = (this && this.__exportStar) || function(m, exports) {
    for (var p in m) if (p !== "default" && !Object.prototype.hasOwnProperty.call(exports, p)) __createBinding(exports, m, p);
};
Object.defineProperty(exports, "__esModule", { value: true });
exports.attachAssistant = exports.providers = exports.createAssistant = exports.createOfficeTools = exports.officeExtensions = void 0;
exports.registerOffice = registerOffice;
exports.selectOfficeFile = selectOfficeFile;
exports.pickOffice = pickOffice;
exports.convertLegacy = convertLegacy;
exports.openOffice = openOffice;
const font_cache_1 = require("./font-cache");
const closing_1 = require("./closing");
const office_api_1 = require("./office-api");
__exportStar(require("./office-api"), exports);
const electron_1 = require("electron");
const node_fs_1 = require("node:fs");
const node_path_1 = require("node:path");
const node_url_1 = require("node:url");
const node_child_process_1 = require("node:child_process");
const node_util_1 = require("node:util");
const node_crypto_1 = require("node:crypto");
const run = (0, node_util_1.promisify)(node_child_process_1.execFile);
const root = (0, node_path_1.resolve)(__dirname, "..");
const native = (0, node_path_1.join)(root, "native");
let fontCache;
function getFonts() {
    fontCache ??= (0, font_cache_1.createFontCache)((0, node_path_1.join)(native, "Resources/binaries"), (0, node_path_1.join)(electron_1.app.getPath("userData"), "font-cache"), electron_1.app.getPath("temp"));
    return fontCache();
}
const scheme = "sparrow-office";
function registerOffice() {
    electron_1.protocol.registerSchemesAsPrivileged([
        {
            scheme,
            privileges: {
                standard: true,
                secure: true,
                supportFetchAPI: true,
                corsEnabled: true,
            },
        },
    ]);
}
const families = {
    docx: ["docx", "doc"],
    xlsx: ["xlsx", "xls"],
    pptx: ["pptx", "ppt"],
    md: ["md", "markdown"],
    pdf: ["pdf"],
};
exports.officeExtensions = Object.values(families).flat();
async function selectOfficeFile(parent, family) {
    const extensions = family && Object.hasOwn(families, family)
        ? families[family]
        : exports.officeExtensions;
    const options = {
        title: "打开文件",
        buttonLabel: "打开",
        properties: ["openFile"],
        filters: [{ name: "支持的文档", extensions: [...extensions] }],
    };
    const result = parent
        ? await electron_1.dialog.showOpenDialog(parent, options)
        : await electron_1.dialog.showOpenDialog(options);
    const file = result.filePaths[0];
    if (result.canceled || !file)
        return;
    if (!extensions.includes((0, node_path_1.extname)(file).slice(1).toLowerCase()))
        throw Error("请选择此入口支持的文件。");
    return file;
}
async function pickOffice() {
    const file = await selectOfficeFile();
    return file ? openOffice(file) : undefined;
}
async function convertLegacy(path) {
    const source = await node_fs_1.promises.realpath(path);
    const suffix = (0, node_path_1.extname)(source), legacy = suffix.slice(1).toLowerCase();
    if (!["doc", "xls", "ppt"].includes(legacy))
        throw Error("UNSUPPORTED_LEGACY");
    const ext = legacy + "x";
    const cwd = await node_fs_1.promises.mkdtemp((0, node_path_1.join)(electron_1.app.getPath("temp"), "sparrow-convert-"));
    const stage = (0, node_path_1.join)(source, "..", "." + (0, node_crypto_1.randomUUID)() + "." + ext);
    try {
        await node_fs_1.promises.copyFile(source, (0, node_path_1.join)(cwd, "legacy." + legacy));
        await run((0, node_path_1.join)(native, "office-sidecar"), ["upgrade", ext], {
            cwd,
            timeout: 120000,
        });
        const out = (0, node_path_1.join)(cwd, "input." + ext);
        await run("/usr/bin/unzip", ["-tqq", out]);
        const part = ext === "docx"
            ? "word/document.xml"
            : ext === "xlsx"
                ? "xl/workbook.xml"
                : "ppt/presentation.xml";
        await run("/usr/bin/unzip", ["-tqq", out, part]);
        await node_fs_1.promises.writeFile(stage, await node_fs_1.promises.readFile(out), {
            flag: "wx",
            mode: 0o600,
        });
        for (let n = 0; n < 1000; n++) {
            const dest = source.slice(0, -suffix.length) + (n ? " (" + n + ")" : "") + "." + ext;
            try {
                await node_fs_1.promises.link(stage, dest);
                return dest;
            }
            catch (e) {
                if (["EPERM", "ENOTSUP", "EOPNOTSUPP"].includes(e.code)) {
                    try {
                        await node_fs_1.promises.copyFile(stage, dest, node_fs_1.promises.constants.COPYFILE_EXCL);
                        return dest;
                    }
                    catch (err) {
                        if (err.code !== "EEXIST")
                            throw err;
                    }
                }
                else if (e.code !== "EEXIST")
                    throw e;
            }
        }
        throw Error("TOO_MANY_COPIES");
    }
    finally {
        await node_fs_1.promises.rm(stage, { force: true });
        await node_fs_1.promises.rm(cwd, { recursive: true, force: true });
    }
}
async function openOffice(path, options = {}) {
    await electron_1.app.whenReady();
    const source = await node_fs_1.promises.realpath(path);
    const file = /\.(doc|xls|ppt)$/i.test(source)
        ? await convertLegacy(source)
        : source;
    const ext = (0, node_path_1.extname)(file).toLowerCase().slice(1);
    const md = ext === "md" || ext === "markdown", pdf = ext === "pdf";
    if (!md && !Object.hasOwn(families, ext))
        throw Error("不支持此文件类型");
    const name = (0, node_path_1.basename)(file);
    let original = await node_fs_1.promises.readFile(file);
    if (pdf && !original.subarray(0, 1024).includes("%PDF-"))
        throw Error("PDF 文件无效");
    let mdText = "";
    if (md) {
        if (original.length > 10 * 1024 * 1024 || original.includes(0))
            throw Error("请选择 10 MB 以内的 UTF-8 Markdown 文件。");
        try {
            mdText = new TextDecoder("utf-8", { fatal: true }).decode(original);
        }
        catch {
            throw Error("请选择 UTF-8 编码的 Markdown 文件。");
        }
    }
    const cwd = await node_fs_1.promises.mkdtemp((0, node_path_1.join)(electron_1.app.getPath("temp"), "sparrow-"));
    const bin = (0, node_path_1.join)(cwd, "Editor.bin");
    const converter = (op) => run((0, node_path_1.join)(native, "office-sidecar"), [op, ext], { cwd, timeout: 120000 });
    const preparingFonts = md ? undefined : getFonts();
    // Attach a rejection handler even when the converter fails first.
    preparingFonts?.catch(() => { });
    try {
        if (!md) {
            await node_fs_1.promises.writeFile((0, node_path_1.join)(cwd, "input." + ext), original);
            if (!pdf)
                await converter("open");
        }
    }
    catch (e) {
        await node_fs_1.promises.rm(cwd, { recursive: true, force: true });
        throw e;
    }
    const catalog = md
        ? { script: "", allowed: new Set() }
        : await preparingFonts;
    const ses = electron_1.session.fromPartition("office-" + (0, node_crypto_1.randomUUID)());
    ses.setPermissionRequestHandler((_wc, _perm, cb) => cb(false));
    ses.webRequest.onBeforeRequest({
        urls: [
            "http://*/*",
            "https://*/*",
            "ws://*/*",
            "wss://*/*",
            "file://*/*",
        ],
    }, (_, cb) => cb({ cancel: true }));
    ses.protocol.handle(scheme, async (req) => {
        try {
            const url = new URL(req.url);
            if (url.host !== "local")
                return new Response(null, { status: 403 });
            let rel = decodeURIComponent(url.pathname.slice(1)), base = (0, node_path_1.join)(root, "engine");
            if (rel === "host/doc-key")
                return new Response("session");
            if (rel.startsWith("host/abs//")) {
                const font = rel.slice("host/abs/".length);
                if (!catalog.allowed.has(font))
                    throw Error("unknown font");
                return electron_1.net.fetch((0, node_url_1.pathToFileURL)(font).href);
            }
            if (rel.startsWith("host/abs/fonts/")) {
                base = (0, node_path_1.join)(native, "Resources/binaries/fonts");
                rel = (0, node_path_1.basename)(rel);
            }
            else if (rel.startsWith("host/docmedia/session/")) {
                base = (0, node_path_1.join)(cwd, "media");
                rel = rel
                    .slice("host/docmedia/session/".length)
                    .replace(/^media\//, "");
            }
            else if (rel.startsWith("host/dictionaries/"))
                rel = rel.slice(5);
            rel = rel.replace("/help/zh/Contents.json", "/help/en/Contents.json");
            const target = await node_fs_1.promises.realpath((0, node_path_1.join)(base, rel));
            if (!target.startsWith(base + node_path_1.sep))
                throw Error("invalid path");
            return await electron_1.net.fetch((0, node_url_1.pathToFileURL)(target).href);
        }
        catch (e) {
            if (options.debug)
                console.warn("missing", req.url.slice(0, 180));
            return new Response(null, { status: 404 });
        }
    });
    const win = new electron_1.BrowserWindow({
        width: 1280,
        height: 840,
        show: options.show !== false,
        title: name,
        titleBarStyle: "hidden",
        trafficLightPosition: { x: 15, y: 15 },
        autoHideMenuBar: true,
        backgroundColor: electron_1.nativeTheme.shouldUseDarkColors ? "#222222" : "#ffffff",
        ...(process.platform === "darwin"
            ? {}
            : { titleBarOverlay: { height: 44 } }),
        webPreferences: {
            session: ses,
            preload: (0, node_path_1.join)(root, "src/preload.cjs"),
            contextIsolation: true,
            sandbox: true,
            nodeIntegration: false,
        },
    });
    const wc = win.webContents;
    win.on("page-title-updated", (e) => e.preventDefault());
    wc.setWindowOpenHandler(() => ({ action: "deny" }));
    wc.on("will-navigate", (e) => e.preventDefault());
    if (options.debug)
        wc.on("console-message", (e) => console.log(e.message.slice(0, 480), e.lineNumber, e.sourceId.slice(-80)));
    let dirty = false, writing = false, closed = false, pending = 0;
    const bom = original.subarray(0, 3).equals(Buffer.from([239, 187, 191]));
    const eol = mdText.match(/\r\n|\n|\r/)?.[0] ?? "\n";
    async function renderPdf(encoded) {
        if (!pdf || typeof encoded !== "string")
            throw Error("PDF 数据无效");
        const changes = Buffer.from(encoded, "base64");
        if (changes.length < 8 || changes.toString("ascii", 0, 4) !== "%PDF")
            throw Error("PDF 修改数据无效");
        await node_fs_1.promises.mkdir((0, node_path_1.join)(cwd, "changes"), { recursive: true });
        await node_fs_1.promises.writeFile((0, node_path_1.join)(cwd, "changes", "changes0.bin"), changes);
        await converter("pdf");
        const output = await node_fs_1.promises.readFile((0, node_path_1.join)(cwd, "preview.pdf"));
        if (!output.subarray(0, 1024).includes("%PDF-") ||
            !output.subarray(-2048).includes("%%EOF"))
            throw Error("PDF 输出无效");
        return output;
    }
    async function save(content) {
        if (writing)
            throw Error("正在保存");
        writing = true;
        const dest = (0, node_path_1.join)(file, "..", "." + (0, node_crypto_1.randomUUID)() + "." + ext);
        try {
            let data;
            if (md) {
                if (typeof content !== "string" || content.includes("\0"))
                    throw Error("无效文本");
                data = Buffer.from((bom ? "\uFEFF" : "") + content.replace(/\r\n|\r|\n/g, eol));
                if (data.length > 10 * 1024 * 1024)
                    throw Error("文件超过 10 MB");
            }
            else if (pdf) {
                data = await renderPdf(content);
                if (data.equals(await node_fs_1.promises.readFile((0, node_path_1.join)(cwd, "input.pdf"))))
                    throw Error("PDF 修改未写入");
            }
            else {
                await converter("save");
                const output = (0, node_path_1.join)(cwd, "output." + ext);
                await run("/usr/bin/unzip", ["-tqq", output]);
                data = await node_fs_1.promises.readFile(output);
            }
            await node_fs_1.promises.writeFile(dest, data, { flag: "wx", mode: 0o600 });
            if (!(await node_fs_1.promises.readFile(file)).equals(original))
                throw Error("文件已被外部修改，已取消覆盖");
            await node_fs_1.promises.chmod(dest, (await node_fs_1.promises.stat(file)).mode & 0o777);
            await node_fs_1.promises.rename(dest, file);
            original = data;
            return "ok";
        }
        finally {
            writing = false;
            await node_fs_1.promises.rm(dest, { force: true });
        }
    }
    let ready;
    const loaded = new Promise((r) => (ready = r));
    wc.ipc.handle("office", async (event, cmd, a = {}) => {
        if (event.senderFrame !== wc.mainFrame)
            throw Error("Unexpected frame");
        if (options.debug && cmd !== "js_log")
            console.log("ipc", cmd);
        switch (cmd) {
            case "request_window_close":
                setImmediate(() => {
                    if (!win.isDestroyed())
                        win.close();
                });
                return;
            case "ready":
                ready();
                return;
            case "current_document":
                return { name, token: "session" };
            case "open_pdf":
                if (pdf)
                    return original.toString("base64");
                throw Error("Invalid document");
            case "save_pdf":
                if (!pdf || a.token)
                    throw Error("Invalid document");
                return save(a.data);
            case "save_markdown":
                if (!md)
                    throw Error("Invalid document");
                return save(a.text);
            case "print_markdown":
                if (md)
                    wc.print({ printBackground: true });
                return;
            case "open_file":
                return node_fs_1.promises.readFile(bin, "base64");
            case "fonts_status":
                return "ready";
            case "bundled_fonts_dir":
                return "fonts";
            case "get_system_fonts":
                return catalog.script;
            case "set_save_pending":
                pending = Math.max(0, pending + (a.pending ? 1 : -1));
                return;
            case "set_document_modified":
                dirty = !!a.modified;
                if (process.platform === "darwin")
                    win.setDocumentEdited(dirty);
                return;
            case "write_editor_bin":
                await node_fs_1.promises.writeFile(bin, Buffer.from(a.data, "base64"));
                return "ok";
            case "print_document":
                if (pdf)
                    await renderPdf(a.pdfChanges);
                else
                    await converter("print");
                return;
            case "print_with_system_dialog":
            case "print_to_printer": {
                const pdf = (0, node_path_1.join)(cwd, "preview.pdf");
                const { stdout } = await run((0, node_path_1.join)(native, "office-print"), [pdf, name]);
                return stdout.trim();
            }
            case "save_file":
                if (pdf || md)
                    throw Error("Invalid document");
                return save();
            case "message":
                if (!options.debug)
                    electron_1.dialog.showErrorBox(name, String(a));
                else
                    console.error(a);
                return;
            case "js_log":
                if (options.debug)
                    console.log(a.msg?.slice(0, 360));
                return;
            case "pick_save_target":
                throw Error("暂不支持另存为，请使用 ⌘S");
            case "save_changes":
                return "no-session";
            case "recovery_candidates":
            case "list_user_dictionaries":
            case "list_recent_files":
            case "recovery_list":
                return [];
            default:
                if (/^(save|write|export|create|convert)/.test(cmd))
                    throw Error("暂不支持 " + cmd);
                return null;
        }
    });
    win.on("closed", () => {
        closed = true;
        ses.protocol.unhandle(scheme);
        void node_fs_1.promises.rm(cwd, { recursive: true, force: true });
    });
    try {
        if (md) {
            await win.loadURL(scheme + "://local/markdown/sparrow.html");
            await wc.executeJavaScript("window.loadMarkdown(" +
                JSON.stringify(name) +
                "," +
                JSON.stringify(mdText) +
                ")");
        }
        else {
            await win.loadURL(scheme + "://local/index.html");
            await wc.executeJavaScript("window._eoOpenWithEditor(" +
                JSON.stringify({ name, token: "session" }) +
                ",window._eoOpenPhases.begin())");
            await new Promise((res, rej) => {
                const timer = setTimeout(() => rej(Error("文档加载超时")), 45000);
                loaded.then(() => {
                    clearTimeout(timer);
                    res();
                });
            });
            // Spreadsheet UI readiness may precede the end of workbook initialization.
            // Do not bypass read-only or protection checks when initialization times out.
            if (ext === "xlsx") {
                for (let tick = 0; tick < 50; tick++) {
                    if (await wc.executeJavaScript("(()=>{const {editor:e}=_getEditor();return !!e?.canEdit()&&!e.collaborativeEditing?.getGlobalLock?.()})()"))
                        break;
                    await new Promise((r) => setTimeout(r, 60));
                }
            }
            await wc.executeJavaScript("window.installTitlebar(" + JSON.stringify(name) + ")");
        }
        const close = (0, closing_1.protectDocument)(win, name, () => ({
            dirty,
            busy: writing || pending > 0,
        }));
        return {
            close,
            window: win,
            file,
            source,
            api: md || pdf
                ? {
                    kind: md ? "markdown" : "pdf",
                    getDocumentText: async () => {
                        const text = md
                            ? await wc.executeJavaScript("document.getElementById('source').value")
                            : (await run((0, node_path_1.join)(native, "office-print"), [file, "--text"], { maxBuffer: 2000000 })).stdout;
                        if (pdf && !text.trim())
                            throw Error("NO_EXTRACTABLE_TEXT");
                        if (text.length > 240000)
                            throw Error("全文超过 24 万字符");
                        return text;
                    },
                }
                : ext === "docx"
                    ? new office_api_1.WordAPI(wc)
                    : ext === "xlsx"
                        ? new office_api_1.ExcelAPI(wc)
                        : new office_api_1.PowerPointAPI(wc),
            save: () => wc.executeJavaScript("window.sparrowSave()"),
        };
    }
    catch (e) {
        if (!closed)
            win.destroy();
        throw e;
    }
}
var tools_1 = require("./tools");
Object.defineProperty(exports, "createOfficeTools", { enumerable: true, get: function () { return tools_1.createOfficeTools; } });
var ai_1 = require("./ai");
Object.defineProperty(exports, "createAssistant", { enumerable: true, get: function () { return ai_1.createAssistant; } });
Object.defineProperty(exports, "providers", { enumerable: true, get: function () { return ai_1.providers; } });
var panel_1 = require("./panel");
Object.defineProperty(exports, "attachAssistant", { enumerable: true, get: function () { return panel_1.attachAssistant; } });
