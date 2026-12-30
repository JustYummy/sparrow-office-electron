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
    async function select(text) {
      await word(
        '_getEditor().ew.AscBuilder.Word.Api.GetDocument().Search("' +
          text +
          '")[0].Select();void 0',
      );
      await wait(200);
    }
    const A = "_getEditor().ew.AscBuilder.Word.Api.GetDocument()";
    const click = async (name) => {
      const id = await js(
        "fields.find(x=>x.name===" + JSON.stringify(name) + ").id",
      );
      const point = await word(`(()=>{
 const {editor:e,ew:w}=_getEditor()
 const c=w.AscBuilder.Word.Api.GetDocument().GetAllContentControls().find(n=>n.GetTag()?.startsWith('sp2:${id}'))
 const rect=c.Sdt.GetBoundingRect(),draw=e.WordControl.m_oDrawingDocument
 const pos=draw.ConvertCoordsToCursorWR(rect.X+rect.W/2,rect.Y+rect.H/2,rect.Page)
 let x=pos.X+e.WordControl.X,y=pos.Y+e.WordControl.Y
 for(let f=w;f!==window;f=f.parent){const r=f.frameElement.getBoundingClientRect();x+=r.x;y+=r.y}
 return {x:Math.round(x),y:Math.round(y)}
 })()`);
      console.log(name, point);
      win.focus();
      win.webContents.focus();
      for (const type of ["mouseMove", "mouseDown", "mouseUp"])
        win.webContents.sendInputEvent({
          type,
          ...point,
          button: "left",
          clickCount: 1,
        });
      await wait(720);
      console.log(
        await word(
          "_getEditor().ew.AscBuilder.Word.Api.GetDocument().GetCurrentContentControl()?.GetTag()",
        ),
        await js(
          "document.querySelector('details.target summary')?.textContent",
        ),
      );
      assert(
        (
          await js(
            "document.querySelector('details.target[open] summary')?.textContent",
          )
        )?.includes(name),
        name,
      );
    };
    await click("合同编号");
    await click("付款方式");
    await shot("Custom-Focus");
    await select("验收标准");
    await js(
      "$('addCustom').click();$('asRadio').click();$('customName').value='验收方式';$('choiceValue').value='标准'",
    );
    await wait(200);
    await shot("Custom-Radio");
    async function submit() {
      await js("$('create').click()");
      for (let i = 0; i < 60 && (await js("$('create').disabled")); i++)
        await wait(80);
      assert(
        !(await js("$('custom').open")),
        await js("$('customError').textContent"),
      );
    }
    await submit();
    await select("双方确认的规格");
    await js(
      "$('addCustom').click();$('asRadio').click();$('choiceKey').value=fields.find(f=>f.name==='验收方式').id;$('choiceKey').onchange();$('choiceValue').value='双方'",
    );
    await submit();
    await select("产品采购合同");
    await js(
      "$('addCustom').click();$('linkSource').value=fields.find(f=>f.name==='金额').id;$('linkSource').onchange();$('format').value='cny';$('format').onchange();$('customName').value='大写金额'",
    );
    await wait(200);
    await shot("Custom-Format");
    await submit();
    await select("确认的规格");
    await js(
      "$('addCustom').click();$('asRadio').click();$('customName').value='复核';$('choiceValue').value='确定'",
    );
    await submit();
    await wait(300);
    if (process.env.CAPTURE)
      fs.writeFileSync(
        path.join(process.env.CAPTURE, "Custom-Word.png"),
        (await win.webContents.capturePage()).toPNG(),
      );
    await word(
      "_getEditor().editor.WordControl.m_oLogicDocument.MoveCursorToEndPos(false);void 0",
    );
    await js("$('addCustom').click();$('customName').value='补充说明'");
    await submit();
    await js("$('trial').click()");
    await wait(850);
    assert.equal(
      await js("document.querySelectorAll('.radioGroup input').length"),
      3,
      await js("$('status').textContent"),
    );
    await js(
      "document.querySelectorAll('.radioGroup input')[1].click();document.querySelectorAll('.radioGroup input')[2].click();document.querySelector('.radioGroup').scrollIntoView()",
    );
    await wait(300);
    await shot("Custom-Trial");
    dialog.showSaveDialog = async () => ({ filePath: path.join(tmp, "saved") });
    await js("project.run('save')");
    const bytes = fs.readFileSync(path.join(tmp, "saved", "template.docx"));
    const config = JSON.parse(
      fs.readFileSync(path.join(tmp, "saved", "parameters.json")),
    );
    assert(!JSON.stringify(config).includes("test-only"));
    const { prepare, resolve } = require("../src/home/template-model.cjs");
    const reopened = await prepare(bytes, config);
    assert(reopened.reopened);
    const xml = await (await Zip.loadAsync(bytes))
      .file("word/document.xml")
      .async("string");
    assert.match(xml, /336bd6[^<]*[^]*?【验收方式=标准】/i);
    assert.equal(
      reopened.fields.find((f) => f.name === "验收方式").radio[0].color,
      "#336bd6",
    );
    assert.deepEqual(
      reopened.fields
        .find((f) => f.name === "验收方式")
        .radio.map((m) => m.level),
      [1, 1],
    );
    assert.equal(
      reopened.fields.find((f) => f.name === "复核").radio[0].level,
      2,
    );
    assert(xml.includes("a24cbb"));
    const { present } = require("../src/home/rules.js");
    for (const [value, format, out] of [
      ["2026-12-01", "YYYY年MM月DD日", "2026年12月01日"],
      ["10000.555", "money", "10,000.56"],
      ["0.125", "percent", "12.50%"],
      ["10001.01", "cny", "壹万零壹元零壹分"],
    ])
      assert.equal(present(value, { format, precision: 2 }), out);
    for (const option of ["标准", "双方"]) {
      const model = await resolve(reopened.bytes, reopened.fields);
      const data = {};
      for (const f of model.fields) {
        const v =
          f.type === "date"
            ? "2026-12-01"
            : f.type === "number"
              ? "1234.50"
              : f.type === "select"
                ? f.radio
                  ? f.name === "复核"
                    ? "确定"
                    : option
                  : f.options[0]
                : f.type === "toggle"
                  ? false
                  : "样例";
        data[f.id] = f.group ? [v] : v;
      }
      const output = await (await Zip.loadAsync(await model.render(data)))
        .file("word/document.xml")
        .async("string");
      assert(output.includes("壹仟贰佰叁拾肆元伍角"));
      assert.equal(output.includes("验收标准"), option === "标准");
      assert.equal(output.includes("双方"), option === "双方");
      assert.equal(output.includes("确认的规格"), option === "双方");
      assert(!output.includes("sp2:") && !output.includes("【"));
    }
    console.log("PASS custom controls");
    app.exit(0);
  })
  .catch((e) => {
    console.error(e);
    app.exit(1);
  });
