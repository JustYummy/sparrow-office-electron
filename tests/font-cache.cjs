const { createFontCache } = require("../dist/font-cache");
const assert = require("node:assert/strict");
const fs = require("node:fs"),
  path = require("node:path"),
  os = require("node:os");
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "sparrow-font-test-"));
const cache = path.join(tmp, "local"),
  file = path.join(cache, "catalog.json");
const bin = path.resolve(__dirname, "../native/Resources/binaries");
const roots = [
  "/System/Library/Fonts",
  "/Library/Fonts",
  path.join(os.homedir(), "Library/Fonts"),
  ...["7", "8"].map(
    (n) => "/System/Library/AssetsV2/com_apple_MobileAsset_Font" + n,
  ),
  path.join(bin, "fonts"),
  tmp,
];
const init = () => createFontCache(bin, cache, tmp, roots);
async function test() {
  const get = init();
  const [first, other] = await Promise.all([get(), get()]);
  assert.equal(first, other);
  const data = JSON.parse(first.script);
  for (const name of ["Noto Sans CJK SC", "Noto Serif CJK SC"])
    assert(data.__fonts_infos.some((row) => row[0] === name));
  assert(first.allowed.size >= 18);
  const stat = fs.statSync(file);
  assert.equal(stat.mode & 0o777, 0o600);
  assert.equal((await init()()).script, first.script);
  assert.equal(fs.statSync(file).ino, stat.ino);
  const marker = path.join(tmp, "marker.ttf");
  fs.writeFileSync(marker, "change");
  await get();
  assert.notEqual(fs.statSync(file).ino, stat.ino);
  const key = JSON.parse(fs.readFileSync(file)).key;
  fs.unlinkSync(marker);
  await get();
  assert.notEqual(JSON.parse(fs.readFileSync(file)).key, key);
  fs.writeFileSync(file, "invalid cache");
  assert.equal((await init()()).script, first.script);
  fs.copyFileSync(path.join(bin, "AllFonts.js"), path.join(tmp, "AllFonts.js"));
  const fallback = await createFontCache(tmp, cache, tmp, [])();
  assert.equal(fallback.allowed.size, 0);
  assert.equal(JSON.parse(fallback.script).__fonts_files.length, 18);
  const verify = require("../scripts/check-fonts.cjs"),
    names = Object.keys(require("../scripts/fonts.json"));
  assert.throws(() => verify(names.concat("engine/other.ttf")), /未许可/);
  assert.throws(() => verify(names.slice(1)), /缺失/);
  console.log(
    "PASS local font cache, reuse, invalidation, recovery, fallback, packaging guards",
  );
}
test()
  .catch((e) => {
    console.error(e);
    process.exitCode = 1;
  })
  .finally(() => fs.rmSync(tmp, { recursive: true, force: true }));
