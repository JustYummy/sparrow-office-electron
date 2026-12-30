const { app, dialog, BrowserWindow } = require("electron"),
  fs = require("node:fs"),
  path = require("node:path"),
  assert = require("node:assert/strict");
const tmp = fs.mkdtempSync(path.join(app.getPath("temp"), "studio-"));
app.setPath("userData", tmp);
const sdk = require("../dist");
sdk.registerOffice();
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const { inspect } = require("../src/home/contracts.cjs"),
  { sample } = require("../src/home/blueprint.js");
const file = path.join(tmp, "template.docx"),
  dest = path.join(tmp, "result.docx");
const zip = require("jszip");
async function xml(buffer) {
  return (await zip.loadAsync(buffer))
    .file("word/document.xml")
    .async("string");
}
app
  .whenReady()
  .then(async () => {
    const home = require("../src/home/main.cjs").createWorkspace().show();
    const js = (s) => home.webContents.executeJavaScript(s);
    await new Promise((r) => home.webContents.once("did-finish-load", r));
    async function until(s) {
      for (let i = 0; i < 420; i++) {
        if (await js(s)) return;
        await wait(80);
      }
      throw Error(s + " " + (await js("document.body.innerText")));
    }
    // Legacy sp1 imports remain supported. The native designer flow is tested in designer.cjs.
    const legacy = {...sample,body:sample.body+"\n约定备注：{{备注}}",fields:[...sample.fields,{name:"备注",required:false}]};
    fs.writeFileSync(file,await require("../src/home/studio.cjs").compile(legacy));
    const original = fs.readFileSync(file);
    const m = await inspect(original, "docx");
    assert(m.studio);
    assert.equal(m.fields.at(-1).required, false);
    console.log("PASS legacy native template", file);
    const doc = await sdk.openOffice(file, { show: false });
    const exec = (s) => doc.window.webContents.executeJavaScript(s);
    await wait(500);
    const count = await exec(
      "_getEditor().ew.AscBuilder.Word.Api.GetDocument().GetAllContentControls().length",
    );
    console.log("controls", count);
    assert(count >= 16);
    await exec(
      '_getEditor().ew.AscBuilder.Word.Api.GetDocument().Search("产品采购合同")[0].Select()',
    );
    await wait(150);
    const sel = await doc.api.getSelection();
    await sdk
      .createOfficeTools(doc.api)
      .execute("replace_text", {
        selectionId: sel.selectionId,
        text: "定制采购合同",
      });
    await wait(300);
    await doc.save();
    doc.window.destroy();
    const saved = fs.readFileSync(file);
    const after = await inspect(saved, "docx");
    assert.equal(after.fields.length, m.fields.length);
    assert(after.studio);
    const custom = structuredClone(after.fields);
    custom[0].type = "select";
    custom[0].options = ["A", "B"];
    const updated = await inspect(await after.configure(custom), "docx");
    assert.equal(updated.fields[0].type, "select");
    assert.deepEqual(updated.fields[0].options, ["A", "B"]);
    console.log("PASS reconfigure");
    const vals = after.fields.map((f) =>
      f.kind === "q"
        ? false
        : f.group
          ? f.type === "date"
            ? ["2026-01-01", "2026-02-01"]
            : f.type === "number"
              ? ["10", "20"]
              : [f.name + "甲", f.name + "乙"]
          : f.type === "number"
            ? "30"
            : f.type === "date"
              ? "2026-01-01"
              : f.type === "select"
                ? f.options[0]
                : "测试" + f.name,
    );
    const out = await xml(await (await inspect(saved, "docx")).render(vals));
    assert(
      out.includes("定制采购合同") &&
        out.includes("品名乙") &&
        out.includes("交付地点乙") &&
        !out.includes("质量保证") &&
        !out.includes("sp1|"),
    );
    console.log("PASS edited roundtrip, table, repeat, excluded condition");
    dialog.showOpenDialog = async () => ({ filePaths: [file] });
    dialog.showSaveDialog = async () => ({ filePath: dest });
    await js("$('contracts').click()");
    await until("$('studio').open&&!$('stFill').hidden");
    await js("$('stReconfig').click()");
    assert(await js("$('studio').classList.contains('reconfig')"));
    await js("$('stBack').click()");
    await js(
      "document.querySelectorAll('#stValues input,#stValues select').forEach(v=>{if(v.type==='checkbox')v.click();else v.value=v.type==='date'?'2026-01-01':v.type==='number'?'20':v.tagName==='SELECT'?'银行转账':'样例'});$('stGenerate').click()",
    );
    await until("!$('studio').open&&state.entries[0]?.active");
    assert((await xml(fs.readFileSync(dest))).includes("质量保证"));
    console.log("PASS generated and opened", dest);
    if (process.env.CAPTURE)
      fs.writeFileSync(
        path.join(process.env.CAPTURE, "Studio-template.docx"),
        original,
      );
    app.exit(0);
  })
  .catch((e) => {
    console.error(e);
    app.exit(1);
  });
