const fs = require("node:fs"),
  crypto = require("node:crypto"),
  path = require("node:path");
const expected = require("./fonts.json");
function verify(files) {
  const set = new Set(files);
  for (const name of files)
    if (
      /\.(?:ttf|otf|woff2?|ttc|otc|eot|dfont|pfa|pfb)$/i.test(name) &&
      !Object.hasOwn(expected, name)
    )
      throw Error("未许可打包的字体：" + name);
  for (const [name, hash] of Object.entries(expected)) {
    if (
      !set.has(name) ||
      !fs.lstatSync(name).isFile() ||
      crypto
        .createHash("sha256")
        .update(fs.readFileSync(name))
        .digest("hex") !== hash
    )
      throw Error("字体或授权文件缺失或已更改：" + name);
  }
  console.error("PASS 18 approved fonts and all font notices");
}
module.exports = verify;
if (require.main === module) {
  // Use the same packlist implementation as the npm CLI invoking prepack.
  const npmRequire = require("node:module").createRequire(
    fs.realpathSync(process.env.npm_execpath),
  );
  const Arborist = npmRequire("@npmcli/arborist");
  const packlist = npmRequire("npm-packlist");
  new Arborist({ path: process.cwd() })
    .loadActual()
    .then((tree) => packlist(tree))
    .then(verify)
    .catch((e) => {
      console.error(e);
      process.exitCode = 1;
    });
}
