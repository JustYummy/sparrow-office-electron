const { app, dialog } = require("electron"),
  sdk = require("../dist"),
  assert = require("node:assert/strict"),
  path = require("node:path"),
  fs = require("node:fs");
const tmp = fs.mkdtempSync(path.join(app.getPath("temp"), "sparrow-formats-"));
app.setPath("userData", tmp);
sdk.registerOffice();
app.on("window-all-closed", () => {});
const pause = (ms) => new Promise((r) => setTimeout(r, ms));
const capture = async (win, key) => {
  if (process.env.CAPTURE) {
    await pause(450);
    fs.writeFileSync(
      process.env.CAPTURE + key + ".png",
      (await win.capturePage()).toPNG(),
    );
  }
};
app
  .whenReady()
  .then(async () => {
    for (const [family, extensions] of [
      ["md", ["md", "markdown"]],
      ["pdf", ["pdf"]],
      ["xlsx", ["xlsx", "xls"]],
      [undefined, sdk.officeExtensions],
    ]) {
      dialog.showOpenDialog = async (opts) => {
        assert.deepEqual(opts.filters, [{ name: "支持的文档", extensions }]);
        return { filePaths: ["test.exe"], canceled: false };
      };
      await assert.rejects(sdk.selectOfficeFile(undefined, family), /请选择/);
    }
    console.log("PASS restricted filters");
    for (const ext of ["md", "MARKDOWN"]) {
      const file = path.join(tmp, "项目计划." + ext);
      const text =
        "\ufeff# 项目计划\r\n\r\n## 本周安排\r\n\r\n- 复核 **预算**\r\n- 更新进度\r\n\r\n| 事项 | 状态 |\r\n| --- | --- |\r\n| 设计 | 已完成 |\r\n| 研发 | 进行中 |\r\n";
      fs.writeFileSync(file, text);
      const d = await sdk.openOffice(file, { debug: true });
      const js = (s) => d.window.webContents.executeJavaScript(s);
      assert.equal(
        await js('document.querySelector("article h1").textContent'),
        "项目计划",
      );
      assert.equal(
        await js('document.querySelectorAll("article tbody tr").length'),
        2,
      );
      if (ext === "md") await capture(d.window, "markdown");
      await js(
        'document.getElementById("source").value+="\\n新内容<script>window.unsafe=1</script>";document.getElementById("source").dispatchEvent(new Event("input"))',
      );
      await pause(300);
      assert(
        await js(
          '!window.unsafe&&!document.querySelector("article script")&&document.querySelector("article").textContent.includes("新内容")',
        ),
      );
      dialog.showMessageBox = async () => ({ response: 2 });
      assert.equal(await d.close(), false);
      dialog.showMessageBox = async () => ({ response: 0 });
      assert(await d.close());
      assert(fs.readFileSync(file, "utf8").startsWith(text + "\r\n新内容"));
      const reopened = await sdk.openOffice(file, { show: false });
      assert((await reopened.api.getDocumentText()).includes("新内容"));
      assert(await reopened.close());
      console.log("PASS Markdown", ext);
    }
    const file = path.join(tmp, "PDF 示例.PDF");
    fs.copyFileSync(path.join(__dirname, "fixtures/pages.pdf"), file);
    for (let n = 0; n < 2; n++) {
      const d = await sdk.openOffice(file);
      const js = (s) =>
        d.window.webContents.executeJavaScript(
          "(()=>{const e=_getEditor().editor;" + s + "})()",
        );
      await pause(650);
      assert.equal(
        await js("return e.getDocumentRenderer().file.pages.length"),
        5,
      );
      assert.equal(await js("return e.asc_GetPageRotate(0)"), 90 * n);
      if (!n) {
        await capture(d.window, "pdf");
        await js("e.asc_RotatePage(90,[0])");
        await pause(300);
        await d.save();
      }
      assert((await d.api.getDocumentText()).includes("PAGE 1"));
      assert(await d.close());
    }
    console.log("PASS PDF open, edit, save, extract and reopen");
    fs.rmSync(tmp, { recursive: true, force: true });
    app.exit(0);
  })
  .catch((err) => {
    console.error("FAIL", err);
    app.exit(1);
  });
