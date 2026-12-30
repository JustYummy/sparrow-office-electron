const { app, BrowserWindow, dialog } = require("electron"),
  fs = require("fs"),
  path = require("path"),
  assert = require("node:assert/strict"),
  Zip = require("jszip");
const tmp = fs.mkdtempSync(path.join(app.getPath("temp"), "template-ai-"));
app.setPath("userData", tmp);
require("../dist").registerOffice();
const wait = (n) => new Promise((r) => setTimeout(r, n));
app
  .whenReady()
  .then(async () => {
    const home = require("../src/home/main.cjs").createWorkspace().show();
    await new Promise((r) => home.webContents.once("did-finish-load", r));
    await home.webContents.executeJavaScript(
      "workspace.run('launchDesigner',{mode:'sample',provider:'openai',key:'test-only'})",
    );
    const win = BrowserWindow.getAllWindows().find((w) => w.templateProject),
      panel = win.templateProject.view.webContents;
    panel.setBackgroundThrottling(false);
    const js = (s) => panel.executeJavaScript(s),
      word = (s) => win.webContents.executeJavaScript(s);
    await wait(500);
    const shot = async (name) => {
      if (process.env.CAPTURE)
        fs.writeFileSync(
          path.join(process.env.CAPTURE, name + ".png"),
          (await panel.capturePage()).toPNG(),
        );
    };
    const dest = path.join(tmp, "product"),
      params = path.join(dest, "parameters.json"),
      doc = path.join(dest, "template.docx");
    let dialogs = 0;
    dialog.showSaveDialog = async () => {
      dialogs++;
      return { filePath: dest };
    };
    async function until(fn) {
      for (let i = 0; i < 100; i++) {
        if (await fn()) return;
        await wait(80);
      }
      throw Error(
        await js(
          "[$('customError').textContent,$('status').textContent].join(' ')",
        ),
      );
    }
    assert(
      await word(
        "!!document.querySelector('#sp-actions #sp-save')&&!document.querySelector('#sp-bar nav #sp-save')",
      ),
    );
    await js("$('addCustom').click();$('asProduct').click()");
    await wait(450);
    await shot("Product");
    assert.equal(
      win.templateProject.view.getBounds().width,
      win.getContentSize()[0],
    );
    await js("$('create').click()");
    await until(() => js("!$('custom').open||!$('create').disabled"));
    assert(
      !(await js("$('custom').open")),
      await js("$('customError').textContent"),
    );
    await wait(500);
    if (process.env.CAPTURE)
      fs.writeFileSync(
        path.join(process.env.CAPTURE, "Table.png"),
        (await win.webContents.capturePage()).toPNG(),
      );
    async function shortcut(web, modifier) {
      win.focus();
      web.focus();
      for (const type of ["keyDown", "keyUp"])
        web.sendInputEvent({ type, keyCode: "S", modifiers: [modifier] });
    }
    await shortcut(win.webContents, "meta");
    await until(() => fs.existsSync(params));
    await js("fields.at(-1).width=50;update();pending");
    await shortcut(panel, "control");
    await until(
      () => JSON.parse(fs.readFileSync(params)).fields.at(-1).width === 50,
    );
    assert.equal(dialogs, 1);
    await js("$('trial').click()");
    await until(() => js("trial"));
    await js(
      `const grid=[...document.querySelectorAll('.group')].find(g=>g.querySelector('b').textContent==='产品信息');grid.querySelector('.line button:last-child').click();grid.querySelector('.line button').click();void 0`,
    );
    await wait(400);
    const raw = await js(
      `[...grid.querySelectorAll('tbody tr')].forEach((r,i)=>{const a=r.querySelectorAll('input');a[0].value='产品'+i;a[1].value='12.50';a[2].value=String(i+1);a[2].dispatchEvent(new Event('input',{bubbles:true}))});values()`,
    );
    await wait(250);
    assert.equal(await js("grid.querySelector('output').textContent"), "37.50");
    await shot("Rows");
    const config = JSON.parse(fs.readFileSync(params));
    const { resolve } = require("../src/home/template-model.cjs");
    const model = await resolve(fs.readFileSync(doc), config.fields);
    for (const f of model.fields) {
      if (f.group === "产品信息") continue;
      const v =
        f.type === "date"
          ? "2026-12-01"
          : f.type === "number"
            ? "1"
            : f.type === "select"
              ? f.options[0]
              : f.type === "toggle"
                ? false
                : "样例";
      raw[f.id] = f.group ? [v] : v;
    }
    const output = await (await Zip.loadAsync(await model.render(raw)))
      .file("word/document.xml")
      .async("string");
    for (const text of [
      "产品0",
      "产品1",
      "12.50",
      "25.00",
      "37.50",
      "总价格",
      "重量(吨)",
    ])
      assert(output.includes(text), text);
    assert(!output.includes("sp2:"));
    console.log("PASS product table, shortcuts, formatted totals, full window");
    win.destroy();
    dialog.showOpenDialog = async () => ({ filePaths: [doc] });
    await home.webContents.executeJavaScript("workspace.run('template')");
    const next = BrowserWindow.getAllWindows().find((w) => w.templateProject);
    const view = next.templateProject.view.webContents;
    await wait(400);
    await view.executeJavaScript("fields.at(-1).width=33;update();pending");
    await next.webContents.executeJavaScript(
      "document.querySelector('#sp-actions #sp-save').click()",
    );
    await until(
      () => JSON.parse(fs.readFileSync(params)).fields.at(-1).width === 33,
    );
    assert.equal(dialogs, 1);
    console.log("PASS reopen and save in place");
    app.exit(0);
  })
  .catch((e) => {
    console.error(e);
    app.exit(1);
  });
