const assert = require("node:assert/strict");
const Zip = require("jszip");
const { compile } = require("../src/home/studio.cjs");
const { prepare, resolve } = require("../src/home/template-model.cjs");
async function test() {
  const z = await Zip.loadAsync(
    await compile({ title: "导入测试", body: "{{合同编号}}" }),
  );
  let id = 0;
  function control(alias, tag, content = alias) {
    return (
      '<w:sdt><w:sdtPr><w:alias w:val="' +
      alias +
      '"/><w:tag w:val="' +
      tag +
      '"/><w:id w:val="' +
      ++id +
      '"/></w:sdtPr><w:sdtContent><w:r><w:t>' +
      content +
      "</w:t></w:r></w:sdtContent></w:sdt>"
    );
  }
  const begin = (name, key) =>
    control("判断 单选框-" + name + " 开始", "{{?" + key + "}}");
  const end = (name, key) =>
    control("判断 单选框-" + name + " 结束", "{{/" + key + "}}");
  const p = (x) => "<w:p>" + x + "</w:p>",
    cell = (x) => "<w:tc>" + p(x) + "</w:tc>";
  const group = (key, param) =>
    p(begin("支付方式", key)) +
    p(
      begin("凭证", "inner" + key) +
        control("参数 " + param, "{{field" + key + "}}") +
        end("凭证", "inner" + key),
    ) +
    p(end("支付方式", key));
  const table =
    "<w:tbl><w:tr>" +
    cell(control("表格数据 货品", "{{items}}")) +
    "</w:tr><w:tr>" +
    cell(control("表格参数 名称", "[item]")) +
    "</w:tr></w:tbl>";
  const xml =
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
    group("a", "存单") +
    group("b", "回单") +
    table +
    "</w:body></w:document>";
  z.file("word/document.xml", xml);
  const imported = await prepare(await z.generateAsync({ type: "nodebuffer" }));
  const saved = await resolve(imported.bytes, imported.fields);
  assert.equal(saved.fields.length, 5);
  assert.equal(saved.fields.find((f) => f.name === "回单").paths[0].length, 2);
  const again = await prepare(saved.bytes, {
    version: 2,
    fields: saved.fields,
  });
  const fields = again.fields;
  const data = Object.fromEntries(
    fields.map((f) => [
      f.id,
      f.group
        ? ["货品甲", "货品乙"]
        : f.branches
          ? f.options[1]
          : f.name === "回单"
            ? "选中值"
            : "未选中值",
    ]),
  );
  const out = await (await resolve(again.bytes, again.fields)).render(data);
  const doc = await (await Zip.loadAsync(out))
    .file("word/document.xml")
    .async("string");
  assert(
    doc.includes("选中值") &&
      !doc.includes("未选中值") &&
      !doc.includes("sp2:") &&
      doc.includes("货品乙"),
  );
  z.file("word/document.xml", xml.replace("{{/a}}", "{{/wrong}}"));
  await assert.rejects(
    prepare(await z.generateAsync({ type: "nodebuffer" })),
    /判断/,
  );
  console.log(
    "PASS legacy nested decisions, table rows, save, reload and invalid pair",
  );
}
test().catch((e) => {
  console.error(e);
  process.exitCode = 1;
});
