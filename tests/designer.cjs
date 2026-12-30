const { app, BrowserWindow, dialog } = require("electron"),
  fs = require("node:fs"),
  path = require("node:path"),
  assert = require("node:assert/strict"),
  Zip = require("jszip");
const tmp = fs.mkdtempSync(path.join(app.getPath("temp"), "project-test-"));
app.setPath("userData", tmp);
require("../dist").registerOffice();
const { sample } = require("../src/home/blueprint.js"),
  { compile } = require("../src/home/studio.cjs");
const wait = (n) => new Promise((r) => setTimeout(r, n));
const xml = async (file) =>
  (await Zip.loadAsync(fs.readFileSync(file)))
    .file("word/document.xml")
    .async("string");
app
  .whenReady()
  .then(async () => {
    const ws = require("../src/home/main.cjs").createWorkspace(),
      home = ws.show();
    const js = (s) => home.webContents.executeJavaScript(s);
    await new Promise((r) => home.webContents.once("did-finish-load", r));
    const dest = path.join(tmp, "采购模板"),
      source = path.join(tmp, "existing.docx"),
      output = path.join(tmp, "合同测试.docx");
    console.log(tmp);
    let selected = source,
      target = dest,
      win,
      panel;
    const p = (s) => panel.executeJavaScript(s),
      word = (s) => win.webContents.executeJavaScript(s);
    async function until(fn) {
      for (let i = 0; i < 400; i++) {
        if (await fn()) return;
        await wait(75);
      }
      throw Error(
        String(fn) +
          " " +
          (await js("$('stError').textContent")) +
          " " +
          (panel && !panel.isDestroyed()
            ? await p("document.body.innerText")
            : ""),
      );
    }
    dialog.showOpenDialog = async () => ({ filePaths: [selected] });
    dialog.showSaveDialog = async () => ({ filePath: target });
    dialog.showMessageBox = async (_, opts) => {
      console.log(opts.message);
      return { response: 0 };
    };
    const original = await compile({
      title: "采购协议",
      body: "编号：合同123　日期：2026-01-01\n供应商：云帆科技\n客户：远山商贸\n供方签章：云帆科技\n其他约定以书面确认为准。\n{{备注}}",
    });
    fs.writeFileSync(source, original);
    const originalFetch = global.fetch;
    global.fetch = async (url, req) => {
      const prompt = JSON.parse(req.body).messages[1].content;
      let data = sample;
      if (prompt.startsWith("[")) {
        const items = JSON.parse(prompt),
          fields = [];
        for (const { index, text } of items)
          for (const [name, value, type] of [
            ["合同编号", "合同123"],
            ["签订日期", "2026-01-01", "date"],
            ["供应商", "云帆科技"],
          ])
            if (text.includes(value)) fields.push({ index, value, type, name });
        data = {
          fields: [...fields, { index: 0, name: "错误", value: "不存在" }],
        };
      }
      return Response.json({
        choices: [{ message: { content: JSON.stringify(data) } }],
      });
    };
    async function launch(id) {
      await js(
        "$('newStudio').click();$('stKey').value='mock';$('" +
          id +
          "').click()",
      );
      await until(
        async () =>
          !(await js("$('studio').open")) ||
          !!(await js("$('stError').textContent&&!$('stStart').inert")),
      );
      const err = await js("$('stError').textContent");
      if (err) throw Error(err);
      win = BrowserWindow.getAllWindows().find((w) => w.templateProject);
      panel = win.templateProject.view.webContents;
      panel.setBackgroundThrottling(false);
      await until(() => p("fields.length>0"));
      await wait(400);
    }
    await launch("aiImport");
    console.log(
      await p("$('status').textContent"),
      await p("fields.map(f=>f.name)"),
    );
    assert.equal(await p("fields.length"), 4);
    await word(
      '_getEditor().ew.AscBuilder.Word.Api.GetDocument().Search("远山商贸")[0].Select();void 0',
    );
    await wait(200);
    await p("$('name').value='客户';$('add').click()");
    await wait(500);
    console.log("bind", await p("$('status').textContent"));
    assert.equal(await p("fields.length"), 5);
    await p(
      "const idx=fields.findIndex(f=>f.name==='客户');fields[idx].source={kind:'database',key:'customers.name'};fields[idx].width=50;reorder(idx,1-idx)",
    );
    await p("document.querySelector('details').open=true");
    await word("document.getElementById('sp-save').click()");
    await until(
      async () =>
        fs.existsSync(path.join(dest, "parameters.json")) ||
        (await p("$('status').textContent.includes('Error')")),
    );
    const params = JSON.parse(
      fs.readFileSync(path.join(dest, "parameters.json")),
    );
    const template = path.join(dest, "template.docx");
    const saved = await xml(template);
    assert(
      params.fields.every(
        (f, i) =>
          saved.includes("sp2:" + f.id) && f.wordIds.length && f.order === i,
      ),
    );
    assert.equal(
      params.fields.find((f) => f.name === "供应商").wordIds.length,
      2,
    );
    assert.equal(params.fields[1].width, 50);
    assert.deepEqual(original, fs.readFileSync(source));
    console.log("PASS extract, live bind, package");
    win.destroy();
    selected = template;
    await launch("localImport");
    assert.equal(await p("fields[1].source.key"), "customers.name");
    await p("$('trial').click()");
    await until(() => p("trial"));
    await p(
      "document.querySelectorAll('#values input').forEach(n=>n.value=n.type==='date'?'2027-01-01':'替换值')",
    );
    target = output;
    await p("$('test').click()");
    await until(() => fs.existsSync(output));
    const result = await xml(output);
    assert(
      !result.includes("云帆科技") &&
        !result.includes("sp2:") &&
        !result.includes("远山商贸") &&
        result.includes("替换值"),
    );
    await until(() => js("state.entries[0]?.active"));
    console.log("PASS reopen, generate and open");
    win.destroy();
    await launch("stAI");
    assert.equal(await p("fields.length"), 15);
    await p("document.querySelectorAll('details')[2].open=true");
    await wait(500);
    if (process.env.CAPTURE) {
      fs.writeFileSync(
        path.join(process.env.CAPTURE, "Template-Designer.png"),
        (await win.capturePage()).toPNG(),
      );
      for (const [name, c] of [
        ["Editor", win.webContents],
        ["Controls", panel],
      ])
        fs.writeFileSync(
          path.join(process.env.CAPTURE, name + ".png"),
          (await c.capturePage()).toPNG(),
        );
    }
    await p("$('trial').click()");
    await until(() => p("trial"));
    console.log(
      "PASS suggested draft and trial",
      await p("fields.map(f=>f.name)"),
    );
    await p(
      "document.querySelectorAll('.group button:first-child').forEach(b=>b.click());document.querySelectorAll('.group>.line button').forEach(b=>b.click());document.querySelectorAll('#values input,#values select').forEach(v=>{if(v.type==='checkbox')return;v.value=v.type==='date'?'2027-01-02':v.type==='number'?'12':v.tagName==='SELECT'?'银行转账':'已填写'});",
    );
    target = path.join(tmp, "sample-result.docx");
    await p("$('test').click()");
    await until(() => fs.existsSync(target));
    const testXml = await xml(target);
    assert(
      !testXml.includes("质量保证") &&
        !testXml.includes("sp2:") &&
        testXml.match(/<w:tr>/g).length === 3,
    );
    console.log("PASS table loop, repeat and condition");
    await until(() =>
      js("state.entries[0].path.endsWith('sample-result.docx')"),
    );
    target = path.join(tmp, "关闭保存");
    win.close();
    await until(() => win.isDestroyed());
    assert(fs.existsSync(path.join(target, "parameters.json")));
    console.log("PASS close with project save");
    global.fetch = originalFetch;
    app.exit(0);
  })
  .catch((e) => {
    console.error(e);
    app.exit(1);
  });
