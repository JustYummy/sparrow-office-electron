const { app } = require("electron");
const fs = require("node:fs"),
  path = require("node:path"),
  assert = require("node:assert/strict");
const tmp = fs.mkdtempSync(path.join(app.getPath("temp"), "sparrow-tip-"));
app.setPath("userData", tmp);
const office = require("../dist");
office.registerOffice();
app.on("window-all-closed", () => {});
app
  .whenReady()
  .then(async () => {
    for (const ext of ["docx", "pptx"]) {
      const file = path.join(tmp, "blank." + ext);
      fs.copyFileSync(
        path.join(__dirname, "../native/Resources/templates/blank." + ext),
        file,
      );
      const doc = await office.openOffice(file, { show: false });
      const result = await doc.window.webContents.executeJavaScript(`(()=>{
 const w=_getEditor().ew
 const controller=(w.DE||w.PE).getController('Common.Controllers.ReviewChanges')
 const shown=[],marked=[]
 let hidden=0
 const test=Object.create(controller)
 test.view={markSpellingDictionary:lang=>marked.push(lang)}
 test.showNoDictionaryTip=record=>shown.push(record.code)
 test.hideNoDictionaryTip=()=>hidden++
 test._state={noDictionaryTips:{}}
 for(const code of [2052,1028,3076,4100,5124,1036]){
 test.getLanguageWithoutDictionary=()=>({code,displayValue:code})
 test.updateSpellingDictionary(false)
 test.updateSpellingDictionary(true)
 }
 return {shown,hidden,marked:marked.length}
})()`);
      assert.deepEqual(result, { shown: [1036, 1036], hidden: 10, marked: 12 });
      console.log(
        "PASS",
        ext,
        "Chinese missing dictionary tip suppressed, other languages unchanged",
      );
      doc.window.destroy();
    }
    app.exit(0);
  })
  .catch((err) => {
    console.error(err);
    app.exit(1);
  });
