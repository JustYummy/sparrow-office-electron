const { app } = require("electron");
const sdk = require("../dist");
const fs = require("node:fs"),
  p = require("node:path"),
  assert = require("node:assert/strict");
const { execFileSync } = require("node:child_process");
sdk.registerOffice();
app.on("window-all-closed", () => {});
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
app
  .whenReady()
  .then(async () => {
    const tmp = fs.mkdtempSync(p.join(app.getPath("temp"), "office-test-"));
    for (const ext of ["pptx", "docx", "xlsx"]) {
      const f = p.join(tmp, "测试 & 编辑." + ext);
      fs.copyFileSync(
        p.join(__dirname, "../native/Resources/templates/blank." + ext),
        f,
      );
      const read = {
        docx: "editor.asc_EditSelectAll();return editor.asc_GetSelectedText(false,{})",
        xlsx: 'editor.asc_findCell("A1");return editor.asc_getCellInfo().asc_getText()',
        pptx: "return editor.WordControl.m_oLogicDocument.Slides.length",
      };
      const edit = {
        docx: '_eoPasteText(_getEditor(),"中文Sparrow42")',
        xlsx: 'editor.asc_findCell("A1");_eoPasteText(_getEditor(),"中文Sparrow42")',
        pptx: "editor.AddSlide(0)",
      };
      for (const pass of [0, 1]) {
        const doc = await sdk.openOffice(f, {
          show: false,
          debug: !!process.env.DEBUG_OFFICE,
        });
        const js = (code) =>
          doc.window.webContents.executeJavaScript(
            "(()=>{const {editor,ew}=_getEditor();" + code + "})()",
          );
        await wait(300);
        console.log("OPEN", ext, pass);
        if (!pass) {
          await js(edit[ext]);
          await wait(500);
        }
        const value = await js(read[ext]);
        console.log("READ", value);
        if (ext === "pptx") assert.equal(value, 2);
        else assert.match(value, /中文Sparrow42/);
        if (!pass) {
          await doc.save();
          execFileSync("unzip", ["-tqq", f]);
          console.log("SAVE", f);
        }
        doc.window.destroy();
      }
      console.log("PASS", ext);
    }
    fs.rmSync(tmp, { recursive: true });
    app.exit(0);
  })
  .catch((e) => {
    console.error(e);
    app.exit(1);
  });
