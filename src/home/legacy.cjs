// Emerge templates store pairing and names in the document. The original
// comparison operators live outside the DOCX, so expose explicit choices.
const ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const all = (n, k) => Array.from(n.getElementsByTagNameNS(ns, k));
const children = (n) => Array.from(n.childNodes);
const child = (n, k) => children(n).find((x) => x.localName === k);
function ancestor(n, k) {
  while (n && n.localName !== k) n = n.parentNode;
  return n;
}
const text = (n) =>
  all(n, "t")
    .map((t) => t.textContent)
    .join("")
    .trim();
function meta(n) {
  const pr = child(n, "sdtPr");
  const prop = (k) => pr && child(pr, k);
  const tag = prop("tag"),
    alias = prop("alias")?.getAttributeNS(ns, "val")?.trim() || "";
  return { n, tag, alias, raw: tag?.getAttributeNS(ns, "val") || "" };
}
function describe(content, i) {
  if (/公司(账户|银行)/.test(content)) return "对公付款";
  if (/私人(账户|银行)/.test(content)) return "对私付款";
  if (/收货后付款|货物到达指定地点/.test(content)) return "收货后付款";
  if (/预付日期/.test(content) && /预付天数/.test(content)) return "收货前付款";
  if (/预付日期/.test(content)) return "按日期";
  if (/预付天数/.test(content)) return "按天数";
  if (/预付百分比/.test(content)) return "按比例";
  if (/预付金额/.test(content)) return "按金额";
  return "分支 " + (i + 1) + " · " + content.trim().slice(0, 18);
}
function scan(doc, field) {
  const list = all(doc, "sdt").map(meta),
    stack = [],
    groups = new Map(),
    marked = new Map(),
    tables = new Map();
  for (const [index, m] of list.entries()) {
    const { raw, alias, n } = m;
    const match = raw.match(/^\{\{([?/])([^{}]+)\}\}$/);
    if (match) {
      const [, op, key] = match;
      if (op === "?") {
        const label =
          alias
            .replace(/^判断\s*/, "")
            .replace(/\s*开始$/, "")
            .trim() || key;
        const name =
          label.replace(/^(单选框|checkbox|复选框)\s*[-：:]?\s*/i, "") || label;
        if (!groups.has(label)) groups.set(label, { name, pairs: [] });
        const group = groups.get(label);
        const pair = { key, start: m, index };
        group.pairs.push(pair);
        stack.push(pair);
      } else {
        const pair = stack.pop();
        if (pair?.key !== key) throw Error("判断起止不匹配：" + alias);
        pair.end = m;
        pair.content = list
          .slice(pair.index + 1, index)
          .map((x) => x.alias + " " + text(x.n))
          .join(" ");
        if (!pair.content) {
          const a = ancestor(pair.start.n, "p"),
            b = ancestor(n, "p");
          if (a === b) {
            for (
              let x = pair.start.n.nextSibling;
              x && x !== n;
              x = x.nextSibling
            )
              if (x.nodeType === 1) pair.content += text(x);
          } else if (a && b && a.parentNode === b.parentNode)
            for (let x = a.nextSibling; x && x !== b; x = x.nextSibling)
              if (x.nodeType === 1) pair.content += text(x);
        }
      }
    }
    const tbl = ancestor(n, "tbl");
    if (!tbl || raw.startsWith("sp2:")) continue;
    if (!tables.has(tbl)) tables.set(tbl, { cols: [] });
    const t = tables.get(tbl);
    if (/^表格数据/.test(alias)) t.head = m;
    else if (/^表格参数/.test(alias) || /^\[[^\]]+\]$/.test(raw))
      t.cols.push(m);
  }
  if (stack.length)
    throw Error("缺少判断结束控件：" + stack.at(-1).start.alias);
  for (const { name, pairs } of groups.values()) {
    const one = pairs.length === 1;
    const options = one
      ? []
      : pairs.map((pair, i) => describe(pair.content, i));
    if (new Set(options).size !== options.length)
      options.forEach((s, i) => (options[i] = i + 1 + " · " + s));
    const f = field(name, one ? "checkbox" : "select", {
      branches: pairs.map((p) => p.key),
      options,
      required: !one,
      source: { kind: one ? "manual" : "list", key: "" },
    });
    pairs.forEach((p, i) => {
      marked.set(p.start.n, { f, role: "b" + i });
      marked.set(p.end.n, { f, role: "e" + i });
    });
  }
  let seq = 0;
  const names = new Set();
  for (const { head, cols } of tables.values()) {
    if (!cols.length) continue;
    let group = head?.alias.replace(/^表格数据\s*/, "") || "明细" + ++seq;
    while (names.has(group)) group += " (2)";
    names.add(group);
    for (const [i, m] of cols.entries()) {
      const name =
        m.alias.replace(/^表格参数\s*/, "") || text(m.n) || "列" + (i + 1);
      const f = field(
        name,
        /单价|数量|金额|总价|重量/.test(name) ? "number" : "text",
        {
          kind: "t",
          group,
          width: 50,
          required: !/^备注/.test(name),
          originalTag: m.raw,
        },
      );
      marked.set(m.n, { f });
      if (i === 0 && head) marked.set(head.n, { f, role: "h" });
    }
  }
  return marked;
}
function parts(raw) {
  const [, id, role] = raw.split(":");
  return { id, role };
}
function range(start, end, radio) {
  if (start.parentNode === end.parentNode) return [start, end];
  const a = ancestor(start, "p"),
    b = ancestor(end, "p");
  if (
    !a ||
    !b ||
    a === b ||
    a.parentNode !== b.parentNode ||
    !a.parentNode ||
    (radio && (start.parentNode !== a || end.parentNode !== b)) ||
    (!radio && (text(a) !== text(start) || text(b) !== text(end)))
  )
    throw Error("跨段判断的起止标记需要独占一段");
  return radio ? [start, end] : [a, b];
}
function plan(doc, map) {
  const stack = [],
    pairs = [],
    paths = new Map(),
    heads = [];
  function record(f) {
    if (!paths.has(f)) paths.set(f, []);
    paths.get(f).push(stack.map((x) => [x.f.id, x.i]));
  }
  for (const n of all(doc, "sdt")) {
    const { raw } = meta(n);
    if (!raw.startsWith("sp2:")) continue;
    const { id, role } = parts(raw),
      f = map.get(id);
    if (!f) throw Error("缺少对应的组件配置");
    if (!role) {
      record(f);
      continue;
    }
    if (role === "h") {
      heads.push(n);
      continue;
    }
    const i = Number(role.slice(1));
    if (!f.radio?.[i] && !f.branches?.[i])
      throw Error("找不到判断分支：" + f.name);
    if (role.startsWith("b")) {
      record(f);
      if (f.radio && stack.some((x) => x.f === f))
        throw Error("同一个单选框不能嵌套自身");
      stack.push({
        n,
        f,
        marker: i,
        i: f.radio ? f.options.indexOf(f.radio[i].value) : i,
        parents: stack.slice(),
      });
    } else {
      const a = stack.pop();
      if (!a || a.f !== f || a.marker !== i)
        throw Error("判断标记顺序有误：" + f.name);
      pairs.push({ ...a, bounds: range(a.n, n, f.radio) });
    }
  }
  if (stack.length) throw Error("判断结束标记丢失");
  for (const [f, pathsForField] of paths)
    if (pathsForField.every((p) => p.length)) f.paths = pathsForField;
  return (data) => {
    function enabled({ f, i }) {
      const v = data[f.id];
      if (f.type === "checkbox") return v === true;
      if (!f.options.includes(v)) throw Error("请选择" + f.name);
      return v === f.options[i];
    }
    for (const head of heads) head.parentNode.removeChild(head);
    for (const pair of pairs) {
      const [a, b] = pair.bounds,
        p = a.parentNode;
      const skip = pair.parents.every(enabled) && !enabled(pair);
      if (a.parentNode !== b.parentNode) {
        const first = ancestor(a, "p"),
          last = ancestor(b, "p");
        if (skip) {
          while (a.nextSibling) first.removeChild(a.nextSibling);
          while (b.previousSibling && b.previousSibling.localName !== "pPr")
            last.removeChild(b.previousSibling);
          while (first.nextSibling && first.nextSibling !== last)
            first.parentNode.removeChild(first.nextSibling);
          while (b.nextSibling) first.appendChild(b.nextSibling);
          last.parentNode.removeChild(last);
        }
        a.parentNode.removeChild(a);
        b.parentNode.removeChild(b);
        if (
          !text(first) &&
          !all(first, "drawing").length &&
          !all(first, "sdt").length &&
          first.parentNode?.localName === "body"
        )
          first.parentNode.removeChild(first);
        if (
          !skip &&
          !text(last) &&
          !all(last, "drawing").length &&
          !all(last, "sdt").length &&
          last.parentNode?.localName === "body"
        )
          last.parentNode.removeChild(last);
        continue;
      }
      if (skip) {
        while (a.nextSibling && a.nextSibling !== b)
          p.removeChild(a.nextSibling);
      }
      p.removeChild(a);
      p.removeChild(b);
    }
  };
}
module.exports = { scan, parts, plan };
