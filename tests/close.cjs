const { app, Menu, dialog, BrowserWindow } = require("electron");
const fs = require("node:fs"),
  path = require("node:path"),
  assert = require("node:assert/strict");
const tmp = fs.mkdtempSync(path.join(app.getPath("temp"), "sparrow-close-"));
app.setPath("userData", tmp);
const sdk = require("../dist");
sdk.registerOffice();
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
async function until(fn) {
  for (let i = 0; i < 200; i++) {
    if (fn()) return;
    await sleep(50);
  }
  throw Error("timeout: " + fn);
}
const replies = [],
  asked = [],
  warnings = [];
dialog.showMessageBox = async (w, opts) => {
  if (opts.type === "warning") {
    warnings.push(opts.detail);
    console.log("warning", opts.detail);
    return { response: 0 };
  }
  asked.push(opts.message);
  console.log("prompt", opts.message);
  assert.deepEqual(opts.buttons, ["保存", "不保存", "取消"]);
  assert.equal(opts.cancelId, 2);
  return { response: replies.shift() ?? 2 };
};
dialog.showErrorBox = (name, msg) =>
  console.log("expected save error", name, msg);
async function create(ext, label) {
  const file = path.join(tmp, label + "." + ext);
  fs.copyFileSync(
    path.join(__dirname, "../native/Resources/templates/blank." + ext),
    file,
  );
  return sdk.openOffice(file);
}
async function edit(d) {
  await sleep(320);
  const op = {
    word: '_eoPasteText(_getEditor(),"修改测试")',
    excel: '_eoPasteText(_getEditor(),"修改测试")',
    powerpoint: "_getEditor().editor.AddSlide(0)",
  }[d.api.kind];
  await d.window.webContents.executeJavaScript(op + ";void 0");
  await sleep(380);
}
app.on("window-all-closed", () => {});
app
  .whenReady()
  .then(async () => {
    const ws = require("../src/home/main.cjs").createWorkspace();
    const home = ws.show();
    const menu = Menu.getApplicationMenu();
    const close = menu.getMenuItemById("closeWindow");
    const quit = menu.getMenuItemById("quitOffice");
    assert.equal(close.accelerator, "CmdOrCtrl+W");
    assert.equal(quit.accelerator, "CmdOrCtrl+Q");
    const a = await create("docx", "保存");
    await edit(a);
    replies.push(2);
    close.click(undefined, a.window);
    await until(() => asked.length === 1);
    await sleep(150);
    assert(!a.window.isDestroyed());
    replies.push(0);
    close.click(undefined, a.window);
    await until(() => a.window.isDestroyed());
    assert(!home.isDestroyed());
    const saved = await sdk.openOffice(a.file);
    assert((await saved.api.getDocumentText()).includes("修改测试"));
    assert(await saved.close());
    assert.equal(asked.length, 2);
    console.log("PASS close cancel, save, reopen, clean close");
    const conflict = await create("docx", "冲突");
    await edit(conflict);
    fs.appendFileSync(conflict.file, "external");
    replies.push(0);
    assert.equal(await conflict.close(), false);
    assert(!conflict.window.isDestroyed());
    assert.equal(warnings.length, 1);
    assert.match(warnings[0], /文件已被外部修改/);
    assert(fs.readFileSync(conflict.file).toString().endsWith("external"));
    replies.push(1);
    assert(await conflict.close());
    console.log("PASS failed save keeps window and external data");
    const x = await create("xlsx", "表格");
    await edit(x);
    const p = await create("pptx", "幻灯片");
    await edit(p);
    const before = asked.length;
    replies.push(1, 2);
    quit.click();
    await until(() => asked.length === before + 2);
    await sleep(150);
    assert(
      !home.isDestroyed() && !p.window.isDestroyed() && !x.window.isDestroyed(),
    );
    console.log("PASS quit cancel kept every window");
    close.click(undefined, home);
    await until(() => home.isDestroyed());
    assert(!x.window.isDestroyed() && !p.window.isDestroyed());
    console.log("PASS closing workspace kept both documents");
    const x0 = fs.readFileSync(x.file),
      p0 = fs.readFileSync(p.file);
    replies.push(0, 0);
    app.once("will-quit", (e) => {
      e.preventDefault();
      try {
        assert.equal(BrowserWindow.getAllWindows().length, 0);
        assert(!x0.equals(fs.readFileSync(x.file)));
        assert(!p0.equals(fs.readFileSync(p.file)));
        assert.equal(asked.length, before + 4);
        console.log("PASS quit saved both and closed all");
        fs.rmSync(tmp, { recursive: true });
        app.exit(0);
      } catch (err) {
        console.error(err);
        app.exit(1);
      }
    });
    quit.click();
    await sleep(20000);
    throw Error("quit blocked");
  })
  .catch((e) => {
    console.error(e);
    app.exit(1);
  });
