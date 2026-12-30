const { app, dialog, BrowserWindow } = require("electron"),
  path = require("node:path"),
  fs = require("node:fs"),
  Zip = require("jszip"),
  assert = require("node:assert/strict");
const tmp = fs.mkdtempSync(path.join(app.getPath("temp"), "native-sdt-"));
app.setPath("userData", tmp);
const sdk = require("../dist");
sdk.registerOffice();
const { prepare, resolve } = require("../src/home/template-model.cjs");
const wait = (n) => new Promise((r) => setTimeout(r, n));
const xml = async (bytes) =>
  (await Zip.loadAsync(bytes)).file("word/document.xml").async("string");
app.on("window-all-closed", () => {});
app
  .whenReady()
  .then(async () => {
    const x = path.join(tmp, "hint.xlsx");
    fs.copyFileSync(
      path.join(__dirname, "../native/Resources/templates/blank.xlsx"),
      x,
    );
    const sheet = await sdk.openOffice(x, { show: false });
    const hint = async (w, id) =>
      w.webContents.executeJavaScript(
        `(()=>{const d=frames.frameEditor,t=d.Common.UI.TooltipManager;t.showTip('${id}');return [!!t.getNeedShow('${id}'),!!d.document.querySelector('.tip-header span,.highlight-tip')]})()`,
      );
    assert.deepEqual(await hint(sheet.window, "cellFormat"), [false, false]);
    sheet.window.destroy();
    console.log("PASS disabled new feature tour");
    const z = await Zip.loadAsync(
      fs.readFileSync(
        path.join(__dirname, "../native/Resources/templates/blank.docx"),
      ),
    );
    let id = 9;
    function control(name, tag, prop, text, block = false) {
      const r = "<w:r><w:t>" + text + "</w:t></w:r>";
      return (
        "<w:sdt><w:sdtPr>" +
        (name ? '<w:alias w:val="' + name + '"/>' : "") +
        (tag ? '<w:tag w:val="' + tag + '"/>' : "") +
        '<w:id w:val="' +
        ++id +
        '"/>' +
        prop +
        "</w:sdtPr><w:sdtContent>" +
        (block ? "<w:p>" + r + "</w:p>" : r) +
        "</w:sdtContent></w:sdt>"
      );
    }
    const company = () =>
      control("参数 供方公司名称", "{{abcXYZ}}", "<w:text/>", "myCompanyName");
    const body =
      "<w:p>" +
      company() +
      "</w:p><w:p>" +
      company() +
      "</w:p><w:p>" +
      control(
        "签约时间",
        "",
        '<w:date><w:dateFormat w:val="yyyy-MM-dd"/></w:date>',
        "签约时间",
      ) +
      "</w:p><w:p>" +
      control(
        "付款方式",
        "",
        '<w:dropDownList><w:listItem w:displayText="现金" w:value="1"/><w:listItem w:displayText="转账" w:value="2"/></w:dropDownList>',
        "现金",
      ) +
      "</w:p><w:p>" +
      control(
        "已验收",
        "",
        '<w14:checkbox><w14:checked w14:val="0"/></w14:checkbox>',
        "☐",
      ) +
      "</w:p>" +
      control("收货地址", "", "", "收货地址", true) +
      "<w:p>" +
      control("", "{{数量}}", "<w:text/>", "数量") +
      "</w:p>";
    z.file(
      "word/document.xml",
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>' +
        body +
        "<w:sectPr/></w:body></w:document>",
    );
    const bytes = await z.generateAsync({ type: "nodebuffer" }),
      src = path.join(tmp, "合同.docx"),
      dest = path.join(tmp, "新版模板");
    fs.writeFileSync(src, bytes);
    const model = await prepare(bytes);
    const mixed = await Zip.loadAsync(bytes);
    mixed.file(
      "word/document.xml",
      (await xml(bytes)).replace(
        "<w:sectPr/>",
        "<w:p><w:r><w:t>合同编号：A001</w:t></w:r></w:p><w:sectPr/>",
      ),
    );
    const mixedBytes = await mixed.generateAsync({ type: "nodebuffer" });
    let sent;
    const plus = await prepare(mixedBytes, null, async (input) => {
      sent = input;
      return [
        {
          index: input[0].index,
          name: "合同编号",
          value: "A001",
          type: "text",
        },
      ];
    });
    assert.deepEqual(
      sent.map((s) => s.text),
      ["合同编号：A001"],
    );
    assert.equal(plus.fields.length, 7);
    const fallback = await prepare(mixedBytes, null, async () => {
      throw Error("offline");
    });
    assert.equal(fallback.fields.length, 6);
    await assert.rejects(
      prepare(mixedBytes, null, async () => {
        throw Error("已取消提取");
      }),
      /已取消提取/,
    );
    console.log(
      "PASS existing controls excluded from AI, offline fallback and cancellation",
    );
    const types = ["text", "date", "select", "checkbox", "text", "number"];
    assert.deepEqual(
      model.fields.map((f) => f.type),
      types,
    );
    assert.equal(model.fields[0].name, "供方公司名称");
    assert.deepEqual(model.fields[2].options, ["现金", "转账"]);
    const workspace = require("../src/home/main.cjs").createWorkspace(),
      home = workspace.show();
    await new Promise((r) => home.webContents.once("did-finish-load", r));
    dialog.showOpenDialog = async () => ({ filePaths: [src] });
    dialog.showSaveDialog = async () => ({ filePath: dest });
    await home.webContents.executeJavaScript(
      'workspace.run("launchDesigner",{mode:"import",ai:false})',
    );
    const win = BrowserWindow.getAllWindows().find((w) => w.templateProject),
      panel = win.templateProject.view.webContents;
    const js = (s) => panel.executeJavaScript(s);
    await wait(400);
    assert.deepEqual(await hint(win, "multipageViewStatusbar"), [false, false]);
    assert.deepEqual(await js("fields.map(f=>f.type)"), types);
    assert.equal(await js("document.querySelectorAll('details').length"), 6);
    const count = await win.webContents.executeJavaScript(
      "_getEditor().ew.AscBuilder.Word.Api.GetDocument().GetAllContentControls().length",
    );
    assert.equal(count, 7);
    await js("project.run('locate',{id:fields[0].id})");
    await js("$('trial').click()");
    for (let i = 0; i < 100 && !(await js("trial")); i++) await wait(50);
    assert.equal(
      await js(
        "document.querySelectorAll('#values select,#values input').length",
      ),
      6,
    );
    assert.equal(
      await js(
        "document.querySelectorAll('#values input[type=checkbox]').length",
      ),
      1,
    );
    await js("project.run('save')");
    const edited = fs.readFileSync(path.join(dest, "template.docx")),
      config = JSON.parse(fs.readFileSync(path.join(dest, "parameters.json")));
    assert.equal(config.fields[0].wordIds.length, 2);
    assert.deepEqual(bytes, fs.readFileSync(src));
    const restored = await prepare(edited, config);
    assert.equal(restored.fields.length, 6);
    const result = await resolve(restored.bytes, restored.fields);
    const output = await result.render(
      Object.fromEntries(
        result.fields.map((f, i) => [
          f.id,
          ["供方示例", "2026-12-28", "转账", true, "深圳市", "10"][i],
        ]),
      ),
    );
    const content = await xml(output);
    assert.equal(content.split("供方示例").length, 3);
    assert(
      content.includes("☑") &&
        content.includes("深圳市") &&
        content.includes("转账") &&
        !content.includes("sp2:"),
    );
    const standalone = await prepare(edited);
    assert.equal(standalone.fields.length, 6);
    console.log(
      "PASS imported seven Word SDTs as six fields, locate, save, reload, fill, standalone",
    );
    app.exit(0);
  })
  .catch((e) => {
    console.error(e);
    app.exit(1);
  });
