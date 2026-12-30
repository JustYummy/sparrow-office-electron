"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.createFontCache = createFontCache;
const node_fs_1 = require("node:fs");
const node_child_process_1 = require("node:child_process");
const node_util_1 = require("node:util");
const node_crypto_1 = require("node:crypto");
const node_path_1 = require("node:path");
const node_os_1 = require("node:os");
const run = (0, node_util_1.promisify)(node_child_process_1.execFile);
const keys = [
    "__all_fonts_js_version__",
    "__fonts_files",
    "__fonts_infos",
    "__fonts_ranges",
    "g_fonts_selection_bin",
];
const font = /\.(ttf|otf|ttc|otc)$/i;
// The converter emits JSON assignments. Never evaluate executable cache content.
function parse(raw) {
    const data = {};
    for (const line of raw
        .replace(/^\/\/[^\n]*\n/, "")
        .trim()
        .split(/;\s*(?=window\[|$)/)) {
        if (!line)
            continue;
        const match = /^window\["(\w+)"\]\s*=\s*/.exec(line);
        if (!match || !keys.includes(match[1]))
            throw Error("字体索引格式不支持");
        data[match[1]] = JSON.parse(line.slice(match[0].length));
    }
    return data;
}
function catalog(data, inventory) {
    const files = data.__fonts_files, infos = data.__fonts_infos;
    if (!Array.isArray(files) ||
        !files.length ||
        !Array.isArray(infos) ||
        !infos.length ||
        typeof data.g_fonts_selection_bin !== "string" ||
        (inventory &&
            (!Array.isArray(data.__fonts_ranges) ||
                !data.__fonts_ranges.every(Number.isInteger) ||
                !data.g_fonts_selection_bin)) ||
        !infos.every((row) => Array.isArray(row) &&
            row.length === 9 &&
            typeof row[0] === "string" &&
            row.slice(1).every(Number.isInteger)))
        throw Error("字体索引无效");
    const allowed = new Set();
    for (const f of files) {
        if (typeof f !== "string" || !font.test(f))
            throw Error("字体文件无效");
        if ((0, node_path_1.isAbsolute)(f)) {
            if (!inventory?.has(f) || !font.test(f))
                throw Error("字体路径不在本机清单 " +
                    (process.env.SPARROW_FONT_DEBUG
                        ? f.split("/").slice(0, 5).join("/")
                        : ""));
            allowed.add(f);
        }
        else if ((0, node_path_1.basename)(f) !== f)
            throw Error("字体路径无效");
    }
    return { script: JSON.stringify(data), allowed };
}
async function inventory(roots, binary) {
    const files = new Map();
    const hash = (0, node_crypto_1.createHash)("sha256").update("sparrow-fonts-2:" + (0, node_os_1.release)());
    async function record(file) {
        const st = await node_fs_1.promises.stat(file);
        files.set(file, [st.ino, st.size, st.mtimeMs, st.ctimeMs].join(":"));
    }
    async function visit(dir) {
        const entries = await node_fs_1.promises
            .readdir(dir, { withFileTypes: true })
            .catch((err) => {
            if (err.code === "ENOENT")
                return [];
            throw err;
        });
        for (const entry of entries) {
            const path = (0, node_path_1.join)(dir, entry.name);
            if (entry.isDirectory())
                await visit(path);
            else if (entry.isFile() && font.test(entry.name))
                await record(path);
        }
    }
    await Promise.all([...roots.map(visit), record(binary)]);
    for (const item of [...files].sort(([a], [b]) => a < b ? -1 : a > b ? 1 : 0))
        hash.update(JSON.stringify(item));
    return { files, key: hash.digest("hex") };
}
const digest = (data) => (0, node_crypto_1.createHash)("sha256").update(JSON.stringify(data)).digest("hex");
function createFontCache(bin, cache, temp, roots = [
    "/System/Library/Fonts",
    "/System/Library/AssetsV2/com_apple_MobileAsset_Font7",
    "/System/Library/AssetsV2/com_apple_MobileAsset_Font8",
    "/Library/Fonts",
    (0, node_path_1.join)((0, node_os_1.homedir)(), "Library/Fonts"),
    (0, node_path_1.join)(bin, "fonts"),
]) {
    const file = (0, node_path_1.join)(cache, "catalog.json"), binary = (0, node_path_1.join)(bin, "x2t");
    let pending;
    let last;
    async function load() {
        const { files, key } = await inventory(roots, binary);
        if (last?.key === key)
            return last.catalog;
        try {
            const st = await node_fs_1.promises.lstat(file);
            if (st.isFile() && st.size < 32 * 1024 * 1024) {
                const saved = JSON.parse(await node_fs_1.promises.readFile(file, "utf8"));
                if (saved.key === key && saved.digest === digest(saved.data)) {
                    const result = catalog(saved.data, files);
                    last = { key, catalog: result };
                    return result;
                }
            }
        }
        catch {
            /* A missing or damaged cache is rebuilt below. */
        }
        const work = await node_fs_1.promises.mkdtemp((0, node_path_1.join)(temp, "sparrow-fonts-"));
        try {
            await run(binary, ["-create-allfonts", work, (0, node_path_1.join)(bin, "fonts")], {
                cwd: bin,
                timeout: 60000,
            });
            const data = parse(await node_fs_1.promises.readFile((0, node_path_1.join)(work, "AllFonts.js"), "utf8"));
            const result = catalog(data, files);
            last = { key, catalog: result };
            const scratch = file + "." + (0, node_crypto_1.randomUUID)();
            try {
                await node_fs_1.promises.mkdir(cache, { recursive: true, mode: 0o700 });
                await node_fs_1.promises.writeFile(scratch, JSON.stringify({ key, digest: digest(data), data }), { flag: "wx", mode: 0o600 });
                await node_fs_1.promises.rename(scratch, file);
            }
            catch {
                await node_fs_1.promises.rm(scratch, { force: true }).catch(() => { });
            }
            return result;
        }
        finally {
            await node_fs_1.promises.rm(work, { recursive: true, force: true });
        }
    }
    return () => {
        if (!pending)
            pending = load()
                .catch(async (err) => {
                if (process.env.SPARROW_FONT_DEBUG)
                    console.warn(err);
                console.warn("无法建立系统字体索引，使用随应用提供的字体");
                return catalog(parse(await node_fs_1.promises.readFile((0, node_path_1.join)(bin, "AllFonts.js"), "utf8")));
            })
                .finally(() => {
                pending = undefined;
            });
        return pending;
    };
}
