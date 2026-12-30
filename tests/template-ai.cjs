const { app, BrowserWindow, dialog } = require("electron"),
  fs = require("fs"),
  path = require("path"),
  assert = require("node:assert/strict"),
  Zip = require("jszip");
const tmp = fs.mkdtempSync(path.join(app.getPath("temp"), "template-ai-"));
app.setPath("userData", tmp);
require("../dist").registerOffice();
const wait = (n) => new Promise((r) => setTimeout(r, n));
let answer, request;
global.fetch = async (url, req) => {
  assert.equal(req.headers.Authorization, "Bearer test-only");
  request = JSON.parse(JSON.parse(req.body).messages[1].content);
  return Response.json({
    choices: [{ message: { content: JSON.stringify(answer) } }],
  });
};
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
    await shot("Template-AI");
    const count = await js("fields.length");
    answer = {
      op: "edit",
      body: "收货人：{{收货人}}\n{{#服务|项目|单价|数量|小计}}\n服务总额：{{服务总额}}\n{{?免费配送}}免配送费",
      fields: [
        {
          name: "小计",
          group: "服务",
          type: "number",
          formula: "[单价]*[数量]",
        },
        { name: "服务总额", type: "number", formula: "SUM([服务.小计])" },
        {
          name: "免费配送",
          condition: {
            field: "服务总额",
            operator: "greaterEqual",
            compareValue: "100",
          },
        },
      ],
    };
    await js(
      "$('prompt').value='加入收货人和服务明细，计算小计和服务总额，满100免配送费';$('ask').click()",
    );
    await wait(550);
    assert(await js("!$('apply').hidden"), await js("$('status').textContent"));
    assert.equal(request.selection, undefined);
    assert.equal(await js("fields.length"), count);
    await shot("Template-Preview");
    await js("$('apply').click()");
    for (let i = 0; i < 50 && (await js("$('apply').disabled")); i++)
      await wait(100);
    assert.equal(
      await js("fields.length"),
      count + 7,
      await js("$('status').textContent"),
    );
    const propose = (selection) =>
      js(
        "project.run('ai-propose',{provider:'openai',prompt:'测试',selection:" +
          selection +
          "})",
      );
    const apply = (job) =>
      js("project.run('ai-apply',{token:'" + job.token + "'})");
    answer = { op: "edit", body: "不得写入" };
    const discarded = await propose(false);
    await js("project.run('ai-cancel')");
    await assert.rejects(apply(discarded));
    const stale = await propose(false);
    await js("project.run('update',{fields})");
    await assert.rejects(apply(stale));
    async function select(text) {
      await word(
        '_getEditor().ew.AscBuilder.Word.Api.GetDocument().Search("' +
          text +
          '")[0].Select();void 0',
      );
      await wait(200);
    }
    await select("产品采购合同");
    answer = { op: "replace", text: "服务采购协议" };
    await assert.rejects(propose(false));
    await apply(await propose(true));
    assert.equal(request.selection, "产品采购合同");
    await select("服务采购协议");
    answer = { op: "style", style: { bold: true, fontSize: 16 } };
    await apply(await propose(true));
    await select("验收标准");
    answer = { op: "bind", fields: [{ name: "验收要求" }] };
    await apply(await propose(true));
    dialog.showSaveDialog = async () => ({ filePath: path.join(tmp, "saved") });
    await js("project.run('save')");
    const bytes = fs.readFileSync(path.join(tmp, "saved", "template.docx"));
    const xml = await (await Zip.loadAsync(bytes))
      .file("word/document.xml")
      .async("string");
    for (const name of ["验收要求", "服务总额", "服务采购协议", "免配送费"])
      assert(xml.includes(name), name);
    assert(!xml.includes("不得写入"));
    const config = JSON.parse(
      fs.readFileSync(path.join(tmp, "saved", "parameters.json")),
    );
    assert(!JSON.stringify(config).includes("test-only"));
    const { prepare, resolve } = require("../src/home/template-model.cjs");
    const reopened = await prepare(bytes, config);
    assert(reopened.reopened);
    for (const [qty, amount, visible] of [
      ["3", "115.00", true],
      ["1", "65.00", false],
    ]) {
      const model = await resolve(reopened.bytes, reopened.fields);
      const data = {};
      for (const f of model.fields) {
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
        data[f.id] =
          f.group === "服务"
            ? { 项目: ["物流", "安装"], 单价: ["20", "25"], 数量: ["2", qty] }[
                f.name
              ]
            : f.group
              ? [v]
              : v;
      }
      const output = await (await Zip.loadAsync(await model.render(data)))
        .file("word/document.xml")
        .async("string");
      assert(output.includes(amount), amount);
      assert.equal(output.includes("免配送费"), visible);
      assert(!output.includes("sp2:"));
    }
    console.log("AI template integration passed", Object.keys(config));
    app.exit(0);
  })
  .catch((e) => {
    console.error(e);
    app.exit(1);
  });
