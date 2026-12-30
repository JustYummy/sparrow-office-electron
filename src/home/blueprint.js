(function () {
  const sample = {
    title: "产品采购合同",
    body: `合同编号：{{合同编号}}　　签订日期：{{签订日期}}
供方（甲方）：{{供应商}}
需方（乙方）：{{客户}}
## 一、采购明细
{{#商品|品名|规格|数量|单价}}
合同总金额：人民币 {{金额}} 元。
## 二、交付安排
{{*交付计划|交付日期|交付地点|交付数量}}
## 三、结算与验收
需方按 {{付款方式}} 结算，验收标准以双方确认的规格为准。
{{?质保条款}}供方按双方约定提供 {{质保月数}} 个月的质量保证。
## 四、签署
供方签章：{{供应商}}　　　　需方签章：{{客户}}`,
    fields: [
      {
        name: "付款方式",
        type: "select",
        options: ["银行转账", "分期付款", "货到付款"],
      },
    ],
  };
  function checkName(s) {
    if (!s || s.length > 28 || /[{}|#*?\x00-\x1f]/.test(s))
      throw Error("请检查字段名或分组名");
    return s;
  }
  function parse({ title, body, fields = [] }, allowText = false) {
    if (
      !title?.trim() ||
      title.length > 80 ||
      !body?.trim() ||
      body.length > 16000 ||
      !Array.isArray(fields)
    )
      throw Error("请填写标题与正文，正文最多 16000 字");
    const list = [],
      groups = new Set();
    function add(name, kind = "f", group = "") {
      checkName(name);
      const found = list.find((f) => f.name === name && f.group === group);
      if (found) {
        if (kind !== "f" || found.kind !== kind)
          throw Error("名称重复：" + name);
        return found;
      }
      const def =
        fields.find((f) => f.name === name && (f.group || "") === group) || {};
      const type =
        kind === "q"
          ? "toggle"
          : ["text", "number", "date", "select"].includes(def.type)
            ? def.type
            : /日期/.test(name)
              ? "date"
              : /数量|金额|单价|总价|月数/.test(name)
                ? "number"
                : "text";
      const f = {
        name,
        kind,
        group,
        type,
        required: kind !== "q" && def.required !== false,
        options: Array.isArray(def.options) ? def.options.map(String) : [],
      };
      list.push(f);
      return f;
    }
    const blocks = body.split(/\r?\n/).map((l) => {
      let line = l.trim();
      const m = line.match(/^\{\{([#*])([^{}]+)\}\}$/);
      if (m) {
        const [group, ...cols] = m[2].split("|").map((x) => x.trim());
        checkName(group);
        if (groups.has(group) || !cols.length || cols.length > 8)
          throw Error("每组使用唯一名称和 1–8 列");
        groups.add(group);
        return {
          table: m[1] === "#",
          group,
          cols: cols.map((n) => add(n, m[1] === "#" ? "t" : "r", group)),
        };
      }
      const heading = line.startsWith("## ");
      if (heading) line = line.slice(3);
      const cond = line.match(/^\{\{\?([^{}]+)\}\}/);
      const gate = cond ? add(cond[1].trim(), "q") : null;
      if (cond) line = line.slice(cond[0].length);
      const parts = line.split(/\{\{([^{}]+)\}\}/).map((x, i) => {
        if (i % 2) return add(x.trim());
        if (/[{}]/.test(x)) throw Error("请检查括号，明细和循环需要独占一行");
        return x;
      });
      return { heading, gate, parts };
    });
    if ((!list.length && !allowText) || list.length > 120)
      throw Error("请添加 1–120 个组件");
    return { title: title.trim(), blocks, fields: list };
  }
  if (typeof module !== "undefined")
    module.exports = { sample, parse, checkName };
  else window.blueprint = { sample, parse };
})();
