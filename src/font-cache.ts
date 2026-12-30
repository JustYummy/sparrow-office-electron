import { promises as fs } from "node:fs";
import { execFile } from "node:child_process";
import { promisify } from "node:util";
import { createHash, randomUUID } from "node:crypto";
import { join, basename, isAbsolute } from "node:path";
import { homedir, release } from "node:os";

const run = promisify(execFile);
const keys = [
  "__all_fonts_js_version__",
  "__fonts_files",
  "__fonts_infos",
  "__fonts_ranges",
  "g_fonts_selection_bin",
];
const font = /\.(ttf|otf|ttc|otc)$/i;
type Catalog = { script: string; allowed: Set<string> };
type Inventory = Map<string, string>;

// The converter emits JSON assignments. Never evaluate executable cache content.
function parse(raw: string) {
  const data: Record<string, unknown> = {};
  for (const line of raw
    .replace(/^\/\/[^\n]*\n/, "")
    .trim()
    .split(/;\s*(?=window\[|$)/)) {
    if (!line) continue;
    const match = /^window\["(\w+)"\]\s*=\s*/.exec(line);
    if (!match || !keys.includes(match[1])) throw Error("字体索引格式不支持");
    data[match[1]] = JSON.parse(line.slice(match[0].length));
  }
  return data;
}
function catalog(
  data: Record<string, unknown>,
  inventory?: Inventory,
): Catalog {
  const files = data.__fonts_files,
    infos = data.__fonts_infos;
  if (
    !Array.isArray(files) ||
    !files.length ||
    !Array.isArray(infos) ||
    !infos.length ||
    typeof data.g_fonts_selection_bin !== "string" ||
    (inventory &&
      (!Array.isArray(data.__fonts_ranges) ||
        !data.__fonts_ranges.every(Number.isInteger) ||
        !data.g_fonts_selection_bin)) ||
    !infos.every(
      (row) =>
        Array.isArray(row) &&
        row.length === 9 &&
        typeof row[0] === "string" &&
        row.slice(1).every(Number.isInteger),
    )
  )
    throw Error("字体索引无效");
  const allowed = new Set<string>();
  for (const f of files) {
    if (typeof f !== "string" || !font.test(f)) throw Error("字体文件无效");
    if (isAbsolute(f)) {
      if (!inventory?.has(f) || !font.test(f))
        throw Error(
          "字体路径不在本机清单 " +
            (process.env.SPARROW_FONT_DEBUG
              ? f.split("/").slice(0, 5).join("/")
              : ""),
        );
      allowed.add(f);
    } else if (basename(f) !== f) throw Error("字体路径无效");
  }
  return { script: JSON.stringify(data), allowed };
}
async function inventory(roots: string[], binary: string) {
  const files: Inventory = new Map();
  const hash = createHash("sha256").update("sparrow-fonts-2:" + release());
  async function record(file: string) {
    const st = await fs.stat(file);
    files.set(file, [st.ino, st.size, st.mtimeMs, st.ctimeMs].join(":"));
  }
  async function visit(dir: string) {
    const entries = await fs
      .readdir(dir, { withFileTypes: true })
      .catch((err) => {
        if (err.code === "ENOENT") return [];
        throw err;
      });
    for (const entry of entries) {
      const path = join(dir, entry.name);
      if (entry.isDirectory()) await visit(path);
      else if (entry.isFile() && font.test(entry.name)) await record(path);
    }
  }
  await Promise.all([...roots.map(visit), record(binary)]);
  for (const item of [...files].sort(([a], [b]) =>
    a < b ? -1 : a > b ? 1 : 0,
  ))
    hash.update(JSON.stringify(item));
  return { files, key: hash.digest("hex") };
}
const digest = (data: unknown) =>
  createHash("sha256").update(JSON.stringify(data)).digest("hex");

export function createFontCache(
  bin: string,
  cache: string,
  temp: string,
  roots = [
    "/System/Library/Fonts",
    "/System/Library/AssetsV2/com_apple_MobileAsset_Font7",
    "/System/Library/AssetsV2/com_apple_MobileAsset_Font8",
    "/Library/Fonts",
    join(homedir(), "Library/Fonts"),
    join(bin, "fonts"),
  ],
) {
  const file = join(cache, "catalog.json"),
    binary = join(bin, "x2t");
  let pending: Promise<Catalog> | undefined;
  let last: { key: string; catalog: Catalog } | undefined;
  async function load() {
    const { files, key } = await inventory(roots, binary);
    if (last?.key === key) return last.catalog;
    try {
      const st = await fs.lstat(file);
      if (st.isFile() && st.size < 32 * 1024 * 1024) {
        const saved = JSON.parse(await fs.readFile(file, "utf8"));
        if (saved.key === key && saved.digest === digest(saved.data)) {
          const result = catalog(saved.data, files);
          last = { key, catalog: result };
          return result;
        }
      }
    } catch {
      /* A missing or damaged cache is rebuilt below. */
    }
    const work = await fs.mkdtemp(join(temp, "sparrow-fonts-"));
    try {
      await run(binary, ["-create-allfonts", work, join(bin, "fonts")], {
        cwd: bin,
        timeout: 60000,
      });
      const data = parse(await fs.readFile(join(work, "AllFonts.js"), "utf8"));
      const result = catalog(data, files);
      last = { key, catalog: result };
      const scratch = file + "." + randomUUID();
      try {
        await fs.mkdir(cache, { recursive: true, mode: 0o700 });
        await fs.writeFile(
          scratch,
          JSON.stringify({ key, digest: digest(data), data }),
          { flag: "wx", mode: 0o600 },
        );
        await fs.rename(scratch, file);
      } catch {
        await fs.rm(scratch, { force: true }).catch(() => {});
      }
      return result;
    } finally {
      await fs.rm(work, { recursive: true, force: true });
    }
  }
  return () => {
    if (!pending)
      pending = load()
        .catch(async (err) => {
          if (process.env.SPARROW_FONT_DEBUG) console.warn(err);
          console.warn("无法建立系统字体索引，使用随应用提供的字体");
          return catalog(
            parse(await fs.readFile(join(bin, "AllFonts.js"), "utf8")),
          );
        })
        .finally(() => {
          pending = undefined;
        });
    return pending;
  };
}
