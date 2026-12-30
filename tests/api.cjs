const { app } = require("electron");
const sdk = require("../dist");
const fs = require("node:fs"),
  path = require("node:path"),
  assert = require("node:assert/strict");
sdk.registerOffice();
app.on("window-all-closed", () => {});
const pause = (ms) => new Promise((r) => setTimeout(r, ms));
const style = { bold: true, italic: true, fontSize: 22 };
const text = '新内容 AI "测试"';
const matrix = [
  ["销售额", 2026],
  ["本月", 42],
];
const tmp = fs.mkdtempSync(path.join(app.getPath("temp"), "api-test-"));
async function run(ext) {
  const f = path.join(tmp, "中文." + ext);
  fs.copyFileSync(
    path.join(__dirname, "../native/Resources/templates/blank." + ext),
    f,
  );
  for (const pass of [0, 1]) {
    const doc = await sdk.openOffice(f, {
      show: false,
      debug: !!process.env.DEBUG_OFFICE,
    });
    try {
      const a = doc.api;
      const tools = sdk.createOfficeTools(a);
      assert.deepEqual(
        tools.definitions.map((d) => d.name),
        [
          "get_selection",
          "set_style",
          ext === "xlsx" ? "set_values" : "replace_text",
        ],
      );
      await assert.rejects(tools.execute("eval", {}), /UNKNOWN_TOOL/);
      await assert.rejects(
        tools.execute("get_selection", { bad: true }),
        /INVALID_ARGUMENTS/,
      );
      const js = (code) =>
        doc.window.webContents.executeJavaScript(
          "(()=>{const {editor:e}=_getEditor(),d=e.WordControl?.m_oLogicDocument;" +
            code +
            "})()",
        );
      await pause(300);
      const select = () =>
        js(
          {
            xlsx: 'e.asc_findCell("B2:C3")',
            docx:
              "_getEditor().ew.AscBuilder.Word.Api.GetDocument().Search(" +
              JSON.stringify(pass ? text : "原始文本") +
              ")[0].Select()",
            pptx: "const c=d.GetCurrentController(),shape=d.GetCurrentSlide().cSld.spTree.at(-1);shape.select(c,0);c.selection.textSelection=shape;shape.getDocContent().SelectAll()",
          }[ext],
        );
      if (!pass && ext !== "xlsx") {
        await js(
          ext === "docx"
            ? '_eoPasteText(_getEditor(),"前文原始文本后文")'
            : '_eoPasteText(_getEditor(),"原始文本")',
        );
        await pause(350);
      }
      await select();
      let s = await tools.execute("get_selection", {});
      console.log(ext, pass, s);
      if (!pass) {
        assert.throws(
          () => a.setStyle(s.selectionId, { fontSize: -2 }),
          /INVALID_STYLE/,
        );
        if (ext === "xlsx") {
          assert.equal(s.address, "B2:C3");
          await js('e.asc_findCell("A1")');
          const first = await a.getSelection();
          const changed = await a.setValues(first.selectionId, [["单格"]]);
          assert.deepEqual(changed.values, [["单格"]]);
          await select();
          s = await a.getSelection();
          await js('e.asc_findCell("D2:E3")');
          await assert.rejects(
            a.setValues(s.selectionId, matrix),
            /STALE_SELECTION/,
          );
          await select();
          s = await a.getSelection();
          await assert.rejects(
            a.setValues(s.selectionId, [[1]]),
            /RANGE_SIZE_MISMATCH/,
          );
          s = await a.getSelection();
          assert.throws(
            () => a.setValues(s.selectionId, [["=1"]]),
            /INVALID_CELL_VALUES/,
          );
          s = await tools.execute("set_values", {
            selectionId: s.selectionId,
            values: matrix,
          });
          console.log("Excel write", s);
        } else assert.equal(s.text, "原始文本");
        const styled = await tools.execute("set_style", {
          selectionId: s.selectionId,
          style,
        });
        assert.deepEqual(styled.style, style);
        await assert.rejects(
          a.setStyle(s.selectionId, { bold: false }),
          /STALE_SELECTION/,
        );
        if (ext !== "xlsx")
          await tools.execute("replace_text", {
            selectionId: styled.selectionId,
            text,
          });
        await pause(250);
        await doc.save();
      } else {
        if (ext === "xlsx")
          assert.deepEqual(
            s.values,
            matrix.map((row) => row.map(String)),
          );
        else assert.equal(s.text, text);
        assert.deepEqual(s.style, style);
        const full = await a.getDocumentText();
        assert(
          full.includes(ext === "xlsx" ? "销售额" : text),
          full.slice(0, 100),
        );
        if (ext === "docx") assert(full.includes("前文" + text + "后文"));
        assert.deepEqual((await a.getSelection()).style, s.style);
        console.log("全文提取通过", ext);
        if (ext === "xlsx") {
          await js('e.asc_findCell("A1")');
          assert.deepEqual((await a.getSelection()).values, [["单格"]]);
        }
        if (ext === "docx") {
          await js("e.asc_EditSelectAll()");
          assert.equal((await a.getSelection()).text, "前文" + text + "后文");
        }
      }
    } finally {
      doc.window.destroy();
    }
  }
  console.log("PASS", ext);
}
app.whenReady().then(async () => {
  let failures = 0;
  for (const ext of ["docx", "xlsx", "pptx"]) {
    try {
      await run(ext);
    } catch (e) {
      failures++;
      console.error("FAIL", ext, e);
    }
  }
  fs.rmSync(tmp, { recursive: true, force: true });
  app.exit(failures ? 1 : 0);
});
