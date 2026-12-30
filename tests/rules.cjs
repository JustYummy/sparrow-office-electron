const assert = require("node:assert/strict");
const R = require("../src/home/rules.js");
const { field, resolve } = require("../src/home/template-model.cjs");
const { compile } = require("../src/home/studio.cjs");
const { prepare } = require("../src/home/template-model.cjs");
const Zip = require("jszip");
async function test() {
  const m = await prepare(
    await compile({
      title: "商品清单",
      body: "{{#产品信息|单价|数量|总价}}\n合计：{{产品含税总价}}\n{{?复核}}需复核金额",
    }),
  );
  const get = (name) => m.fields.find((f) => f.name === name);
  const price = get("单价"),
    qty = get("数量"),
    total = get("总价"),
    amount = get("产品含税总价"),
    gate = get("复核");
  gate.rules = [
    { field: amount.id, operator: "greaterEqual", compareValue: "100.01" },
  ];
  const data = {
    [price.id]: ["12.345", "25.105"],
    [qty.id]: ["2", "3"],
    [total.id]: ["1", "2"],
    [amount.id]: "3",
    [gate.id]: false,
  };
  const model = await resolve(m.bytes, m.fields);
  const result = R.prepare(model.fields)(data);
  assert.deepEqual(result.data[total.id], ["24.69", "75.32"]);
  assert.equal(result.data[amount.id], "100.01");
  assert.equal(result.data[gate.id], true);
  const doc = await (await Zip.loadAsync(await model.render(data)))
    .file("word/document.xml")
    .async("string");
  assert(doc.includes("需复核金额") && doc.includes("100.01"));
  const reload = await prepare(model.bytes, {
    version: 2,
    fields: model.fields,
  });
  assert.equal(
    R.prepare(reload.fields)({ ...data, [qty.id]: ["1", "1"] }).data[gate.id],
    false,
  );
  price.name = "含税单价";
  m.fields.reverse();
  assert.equal(R.prepare(m.fields)(data).data[amount.id], "100.01");
  assert.equal(R.display(total, m.fields), "[含税单价] * [数量]");
  total.formula = R.bind(total, "([含税单价]+0.1)*[数量]/2", m.fields);
  assert.deepEqual(R.prepare(m.fields)(data).data[total.id], [
    "12.45",
    "37.81",
  ]);
  total.formula = R.bind(total, "[数量]/0", m.fields);
  assert.throws(() => R.prepare(m.fields)(data), /除数/);
  total.formula = R.bind(total, "[产品含税总价]", m.fields);
  assert.throws(() => R.prepare(m.fields), /循环依赖/);
  total.formula = R.bind(total, "[已删除]", m.fields);
  assert.throws(() => R.prepare(m.fields), /找不到/);
  for (const [type, operator, v, compareValue, ok] of [
    ["text", "includes", "A公司", "公司", true],
    ["text", "noIncludes", "B公司", "公司", false],
    ["text", "empty", "", "", true],
    ["text", "filled", "", "", false],
    ["date", "less", "2026-01-01", "2027-01-01", true],
    ["checkbox", "equal", false, "false", true],
    ["number", "equal", "1.00", "1", true],
    ["number", "greater", "9", "10", false],
    ["number", "lessEqual", "-3", "-3", true],
    ["text", "noEqual", "甲", "乙", true],
  ]) {
    const src = field("来源", type);
    gate.rules = [{ field: src.id, operator, compareValue }];
    assert.equal(R.prepare([gate, src])({ [src.id]: v }).data[gate.id], ok);
  }
  console.log(
    "PASS linked conditions, CRUD, rounding, aggregate, errors, DOCX render",
  );
}
test().catch((e) => {
  console.error(e);
  process.exit(1);
});
