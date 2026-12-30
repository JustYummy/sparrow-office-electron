const { app, dialog, BrowserWindow } = require("electron"),
  assert = require("node:assert/strict"),
  fs = require("node:fs"),
  path = require("node:path");
const tmp = fs.mkdtempSync(path.join(app.getPath("temp"), "contracts-"));
app.setPath("userData", tmp);
require("../dist").registerOffice();
const { createWorkspace } = require("../src/home/main.cjs");
const { inspect } = require("../src/home/contracts.cjs");
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
app
  .whenReady()
  .then(async () => {
    const ws = createWorkspace(),
      home = ws.show(),
      js = (code) => home.webContents.executeJavaScript(code);
    await new Promise((r) => home.webContents.once("did-finish-load", r));
    async function until(fn) {
      for (let i = 0; i < 250; i++) {
        if (await fn()) return;
        await wait(100);
      }
      throw Error(await js("document.body.innerText"));
    }
    for (const ext of ["docx", "xlsx"]) {
      const file = path.join(__dirname, "fixtures", "sample." + ext),
        dest = path.join(tmp, "result." + ext);
      const bytes = fs.readFileSync(file);
      const { fields, render } = await inspect(bytes, ext);
      console.log(
        ext,
        fields.map((f) => f.name),
      );
      assert.equal(fields.length, ext === "docx" ? 7 : 6);
      await assert.rejects(render(fields.map(() => "")));
      dialog.showOpenDialog = async (_, opts) => {
        assert.deepEqual(opts.filters[0].extensions, ["docx", "xlsx"]);
        return { filePaths: [file] };
      };
      dialog.showSaveDialog = async () => ({ filePath: file });
      await js("document.getElementById('contracts').click()");
      await until(() => js("document.getElementById('contract').open"));
      const values = fields.map(
        (f) =>
          ({
            客户: "万象 & 星海",
            供应商: "云舟科技",
            地址: "深圳市南山区",
            数量: "12",
            金额: "300.50",
            单价: "25",
            付款方式: "银行转账",
            签订日期: "2026-12-27",
          })[f.name],
      );
      await js(
        JSON.stringify(values) +
          ".forEach((v,i)=>document.getElementById('contractValue'+i).value=v)",
      );
      await wait(300);
      if (process.env.CONTRACT_CAPTURE && ext === "docx")
        fs.writeFileSync(
          process.env.CONTRACT_CAPTURE,
          (await home.webContents.capturePage()).toPNG(),
        );
      await js("document.getElementById('generateContract').click()");
      await until(() =>
        js(
          "document.getElementById('contractError').textContent.includes('文件已存在')",
        ),
      );
      dialog.showSaveDialog = async () => ({ filePath: dest });
      await js("document.getElementById('generateContract').click()");
      await until(() => js("state.entries.some(e=>e.active)"));
      await until(() => js("!document.getElementById('contract').open"));
      assert.deepEqual(bytes, fs.readFileSync(file));
      const doc = ws.active?.() || {
        file: await js("state.entries[0].path"),
        window: BrowserWindow.getAllWindows().find((w) => w !== home),
      };
      assert.equal(fs.realpathSync(dest), doc.file);
      doc.window.destroy();
      console.log("PASS", dest);
    }
    app.exit(0);
  })
  .catch((e) => {
    console.error(e);
    app.exit(1);
  });
