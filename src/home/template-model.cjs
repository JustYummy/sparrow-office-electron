const rules = require("./rules.js");
const legacy = require("./legacy.cjs");
const Zip = require("jszip"),
  { DOMParser, XMLSerializer } = require("@xmldom/xmldom");
const { randomUUID, randomInt } = require("node:crypto");
const studio = require("./studio.cjs");
const ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const all = (n, k) => Array.from(n.getElementsByTagNameNS(ns, k));
const val = (n) => n?.getAttributeNS(ns, "val");
const set = (n, value) => n.setAttributeNS(ns, "w:val", String(value));
const children = (p, k) =>
  Array.from(p.childNodes).filter((n) => n.localName === k);
async function unpack(bytes) {
  const zip = await Zip.loadAsync(bytes);
  if (
    Object.values(zip.files).reduce(
      (s, f) => s + (f._data?.uncompressedSize || 0),
      0,
    ) >
    80 * 1024 * 1024
  )
    throw Error("合同解压后过大");
  const xml = await zip.file("word/document.xml")?.async("string");
  if (!xml || /<!DOCTYPE/i.test(xml)) throw Error("DOCX 正文格式异常");
  const doc = new DOMParser({
    errorHandler() {
      throw Error("无法读取 Word 正文");
    },
  }).parseFromString(xml, "application/xml");
  const make = (k, v) => {
    const n = doc.createElementNS(ns, "w:" + k);
    if (v !== undefined) set(n, v);
    return n;
  };
  const pack = async () => {
    zip.file("word/document.xml", new XMLSerializer().serializeToString(doc));
    return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
  };
  return { zip, doc, make, pack };
}
function field(name, type = "text", other = {}) {
  return {
    id: randomUUID(),
    name,
    type,
    kind: "f",
    group: "",
    required: true,
    width: 100,
    source: { kind: "manual", key: "" },
    options: [],
    ...other,
  };
}
function normalize(fields, strict = true) {
  const ids = new Set();
  if (!Array.isArray(fields) || fields.length > 120)
    throw Error("最多 120 个组件");
  return fields.map((f, order) => {
    if (
      !/^[a-f0-9-]{36}$/.test(f.id) ||
      ids.has(f.id) ||
      !["text", "number", "date", "select", "toggle", "checkbox"].includes(
        f.type,
      ) ||
      !["f", "q", "t", "r"].includes(f.kind) ||
      (f.kind === "q") !== (f.type === "toggle") ||
      ![50, 100, 33].includes(f.width) ||
      typeof f.name !== "string" ||
      (strict && !f.name.trim()) ||
      f.name.length > 64 ||
      !Array.isArray(f.options) ||
      f.options.some((v) => typeof v !== "string" || v.length > 200) ||
      !["manual", "list", "database"].includes(f.source?.kind) ||
      typeof f.source.key !== "string" ||
      typeof f.group !== "string" ||
      !!f.group !== ["r", "t"].includes(f.kind)
    )
      throw Error("组件配置无效，请检查名称和类型");
    if (
      strict &&
      (f.type === "select" || f.source.kind === "list") &&
      !f.options.length
    )
      throw Error("请填写选项：" + f.name);
    if (
      f.branches &&
      (!Array.isArray(f.branches) ||
        !f.branches.length ||
        (f.branches.length === 1
          ? f.type !== "checkbox"
          : f.type !== "select" ||
            (strict &&
              (new Set(f.options).size !== f.branches.length ||
                f.options.length !== f.branches.length))))
    )
      throw Error("请按原有顺序为每个判断分支填写不同的名称：" + f.name);
    if (
      f.radio &&
      (!Array.isArray(f.radio) ||
        !f.radio.length ||
        f.type !== "select" ||
        f.kind !== "f" ||
        f.branches ||
        new Set(f.options).size !== f.options.length ||
        f.radio.some(
          (m) =>
            !f.options.includes(m.value) ||
            !/^#[0-9a-f]{6}$/i.test(m.color) ||
            !Number.isSafeInteger(m.level) ||
            m.level < 1,
        ))
    )
      throw Error("单选框配置无效");
    ids.add(f.id);
    return {
      id: f.id,
      ...(f.link ? { link: f.link } : {}),
      ...(f.radio ? { radio: f.radio } : {}),
      ...(f.formula ? { formula: f.formula } : {}),
      ...(f.rules ? { rules: f.rules } : {}),
      ...(f.branches ? { branches: f.branches } : {}),
      ...(f.originalTag ? { originalTag: f.originalTag } : {}),
      name: f.name.trim(),
      type: f.type,
      kind: f.kind,
      group: f.group,
      required: !!f.required,
      width: f.width,
      source: { kind: f.source.kind, key: f.source.key.slice(0, 160) },
      options: f.options,
      order,
    };
  });
}
// Each span covers contiguous plain runs. Never cross a field, drawing or hyperlink.
function spans(doc) {
  const spans = [];
  for (const p of all(doc, "p")) {
    let parent = p.parentNode;
    while (parent && parent.localName !== "sdt") parent = parent.parentNode;
    if (parent) continue;
    let span;
    for (const r of Array.from(p.childNodes)) {
      if (r.nodeType !== 1) continue;
      if (
        r.localName !== "r" ||
        children(r, "t").length !== 1 ||
        Array.from(r.childNodes).some(
          (n) => n.nodeType === 1 && !["rPr", "t"].includes(n.localName),
        )
      ) {
        span = null;
        continue;
      }
      if (!span) {
        span = { text: "", runs: [], p };
        spans.push(span);
      }
      const text = children(r, "t")[0].textContent;
      span.runs.push({ r, start: span.text.length, text });
      span.text += text;
    }
  }
  return spans;
}
function wrap(ctx, span, start, end, f) {
  const nodes = span.runs.filter(
    (x) => x.start < end && x.start + x.text.length > start,
  );
  const sdt = ctx.make("sdt"),
    pr = ctx.make("sdtPr"),
    content = ctx.make("sdtContent");
  for (const n of [
    ctx.make("alias", f.name),
    ctx.make("tag", "sp2:" + f.id),
    ctx.make("id", randomInt(1, 2147483647)),
    ctx.make("text"),
  ])
    pr.appendChild(n);
  sdt.appendChild(pr);
  sdt.appendChild(content);
  const part = (r, t) => {
    const copy = r.cloneNode(true),
      n = children(copy, "t")[0];
    n.textContent = t;
    n.setAttribute("xml:space", "preserve");
    return copy;
  };
  const p = span.p;
  for (const item of nodes) {
    const { r, start: pos, text } = item;
    const a = Math.max(0, start - pos),
      b = Math.min(text.length, end - pos);
    if (a) {
      const left = part(r, text.slice(0, a));
      p.insertBefore(left, r);
      item.r = left;
      item.text = text.slice(0, a);
    }
    if (!sdt.parentNode) p.insertBefore(sdt, r);
    content.appendChild(part(r, text.slice(a, b)));
    if (b < text.length) p.insertBefore(part(r, text.slice(b)), r);
    p.removeChild(r);
  }
}
// Only leaf controls represent fields. Keep structural wrappers and drawings intact.
function importControls(ctx, config) {
  const fields = config?.version === 2 ? normalize(config.fields) : [];
  const saved = new Map(fields.map((f) => [f.id, f]));
  const links = new Map();
  const marked = legacy.scan(ctx.doc, field);
  let added = 0,
    unsupported = 0;
  for (const n of all(ctx.doc, "sdt")) {
    const content = children(n, "sdtContent")[0];
    if (!content || all(content, "sdt").length) continue;
    const pr =
      children(n, "sdtPr")[0] || n.insertBefore(ctx.make("sdtPr"), content);
    const prop = (k) => children(pr, k)[0];
    const raw = val(prop("tag"))?.trim() || "";
    const mark = marked.get(n);
    if (mark) {
      const { f, role } = mark;
      if (!fields.includes(f)) {
        fields.push(f);
        added++;
      }
      set(prop("tag"), "sp2:" + f.id + (role ? ":" + role : ""));
      continue;
    }
    const key = raw.startsWith("sp2:") ? legacy.parts(raw).id : "";
    if (key && legacy.parts(raw).role && !saved.has(key))
      throw Error(
        "此判断或明细模板需要同目录的 parameters.json，请选择完整模板中的 template.docx。",
      );
    if (saved.has(key)) continue;
    if (
      [
        "picture",
        "group",
        "docPartObj",
        "docPartList",
        "repeatingSection",
        "repeatingSectionItem",
        "bibliography",
        "citation",
        "equation",
      ].some(prop) ||
      ["drawing", "tbl", "tr", "tc", "object", "pict"].some(
        (k) => all(content, k).length,
      )
    ) {
      unsupported++;
      continue;
    }
    const list = prop("dropDownList") || prop("comboBox");
    const options = list
      ? [
          ...new Set(
            children(list, "listItem")
              .map(
                (o) =>
                  o.getAttributeNS(ns, "displayText") ||
                  o.getAttributeNS(ns, "value"),
              )
              .filter(Boolean),
          ),
        ]
      : [];
    const alias =
      val(prop("alias"))
        ?.trim()
        .replace(/^参数[：:\s]+/, "") || "";
    const fallback = all(content, "t")
      .map((n) => n.textContent)
      .join("")
      .trim();
    let name = (
      alias ||
      (!key && raw.replace(/^\{\{(.+)\}\}$/, "$1")) ||
      fallback ||
      "字段 " + (fields.length + 1)
    ).slice(0, 64);
    name = name.replace(/^(日期选择器|文本输入框|数字输入框)-/, "");
    if (/大写|capital/i.test(fallback) && !name.includes("大写"))
      name += "大写";
    const type = /大写/.test(name)
      ? "text"
      : prop("checkbox")
        ? "checkbox"
        : prop("date")
          ? "date"
          : options.length
            ? "select"
            : /日期|date$/i.test(name)
              ? "date"
              : /金额|单价|数量|总价|价格|天数|百分比|比例|amount|quantity|price/i.test(
                    name,
                  )
                ? "number"
                : "text";
    const source = (kind) => ({ kind, key: "" });
    const link = JSON.stringify([raw, type, options]);
    let f = raw && links.get(link);
    if (!f) {
      if (raw.startsWith("sp1|")) {
        const [, kind, group, label, legacy, req, ...items] = raw.split("|");
        f = field(label, legacy, {
          group,
          kind,
          width: group ? 50 : 100,
          source: source(legacy === "select" ? "list" : "manual"),
          required: req === "1",
          options: items,
        });
      } else {
        f = field(name, type, {
          options,
          required: type !== "checkbox",
          source: source(options.length ? "list" : "manual"),
          originalTag: key ? "" : raw,
        });
        if (/^[a-f0-9-]{36}$/.test(key)) f.id = key;
      }
      fields.push(f);
      added++;
      if (raw) links.set(link, f);
    }
    const tag = prop("tag") || pr.insertBefore(ctx.make("tag"), pr.firstChild);
    set(tag, "sp2:" + f.id);
    if (!prop("alias"))
      pr.insertBefore(ctx.make("alias", f.name), pr.firstChild);
    if (!prop("id"))
      pr.insertBefore(ctx.make("id", randomInt(1, 2147483647)), pr.firstChild);
  }
  return { fields, added, unsupported };
}
async function prepare(bytes, config, extract) {
  const ctx = await unpack(bytes);
  const { fields, added, unsupported } = importControls(ctx, config);
  const note = unsupported ? "，跳过 " + unsupported + " 个非文本控件" : "";
  if (config?.version === 2) {
    const packed = added ? await ctx.pack() : bytes;
    await resolve(packed, fields);
    return {
      bytes: packed,
      fields: normalize(fields),
      reopened: !added,
      report:
        "已加载模板参数" + (added ? "，新增 " + added + " 个组件" : "") + note,
    };
  }
  let hits = 0,
    skips = 0,
    extractionNotice = "";
  if (extract) {
    const items = spans(ctx.doc);
    const input = items
      .map((s, index) => ({ index, text: s.text }))
      .filter((s) => s.text.trim());
    let suggestions = [];
    try {
      if (JSON.stringify(input).length > 60000)
        throw Error("提取内容超过 6 万字符，请使用手动绑定");
      if (input.length) suggestions = await extract(input);
      else extractionNotice = "没有需要额外识别的普通文字。";
      if (!Array.isArray(suggestions) || suggestions.length > 500)
        throw Error("模型返回的参数格式不正确");
    } catch (error) {
      if (!added || error.message === "已取消提取") throw error;
      suggestions = [];
      extractionNotice = "AI 补充提取未完成，已保留文档中的控件。";
    }
    const grouped = new Map();
    for (const a of suggestions) {
      if (
        !Number.isInteger(a?.index) ||
        !items[a.index] ||
        typeof a.value !== "string" ||
        !a.value.trim() ||
        typeof a.name !== "string" ||
        !a.name.trim() ||
        a.name.length > 50
      ) {
        skips++;
        continue;
      }
      const s = items[a.index],
        start = s.text.indexOf(a.value);
      if (start < 0 || s.text.lastIndexOf(a.value) !== start) {
        skips++;
        continue;
      }
      if (!grouped.has(s)) grouped.set(s, []);
      grouped.get(s).push({ ...a, start, end: start + a.value.length });
    }
    const keys = new Map();
    for (const [s, ranges] of grouped) {
      let bound = s.text.length;
      for (const a of ranges.sort((a, b) => b.start - a.start)) {
        if (a.end > bound) {
          skips++;
          continue;
        }
        const key = JSON.stringify([a.name, a.value]);
        if (!keys.has(key)) {
          const f = field(
            a.name,
            ["date", "number"].includes(a.type) ? a.type : "text",
          );
          fields.push(f);
          keys.set(key, f);
        }
        wrap(ctx, s, a.start, a.end, keys.get(key));
        bound = a.start;
        hits++;
      }
    }
  }
  rules.defaults(fields);
  const order = all(ctx.doc, "sdt").map((n) =>
    val(all(n, "tag")[0])?.split(":").slice(0, 2).join(":"),
  );
  fields.sort(
    (a, b) => order.indexOf("sp2:" + a.id) - order.indexOf("sp2:" + b.id),
  );
  return {
    bytes: await ctx.pack(),
    fields: normalize(fields),
    report: fields.some((f) => f.branches)
      ? "已识别 " +
        fields.filter((f) => f.branches).length +
        " 个判断、" +
        new Set(fields.filter((f) => f.group).map((f) => f.group)).size +
        " 个明细表。分支名称按原文推断，请核对。"
      : (added ? "已识别 " + added + " 个组件" + note + "。 " : "") +
        (extractionNotice ||
          (extract
            ? "AI 匹配 " + hits + " 处，跳过 " + skips + " 处。请核对原文。"
            : "选中左侧文字，可绑定为组件。")),
  };
}
async function resolve(bytes, raw) {
  const ctx = await unpack(bytes),
    fields = normalize(raw);
  const map = new Map(fields.map((f) => [f.id, { ...f, wordIds: [] }]));
  const seen = new Set();
  for (const sdt of all(ctx.doc, "sdt")) {
    const pr = children(sdt, "sdtPr")[0];
    if (!pr) continue;
    const value = val(children(pr, "tag")[0]);
    if (!value?.startsWith("sp2:")) continue;
    const { id: key, role } = legacy.parts(value);
    const f = map.get(key);
    if (!f) throw Error("正文有未配置的控件，请撤销改动或同步控件");
    let id = children(pr, "id")[0];
    if (!id) {
      id = ctx.make("id");
      pr.appendChild(id);
    }
    if (!val(id) || seen.has(val(id))) set(id, randomInt(1, 2147483647));
    seen.add(val(id));
    f.wordIds.push(val(id));
    const alias =
      children(pr, "alias")[0] ||
      pr.insertBefore(ctx.make("alias"), pr.firstChild);
    if (!role) set(alias, f.name);
  }
  for (const f of map.values())
    if (!f.wordIds.length)
      throw Error("正文找不到「" + f.name + "」，请同步控件");
  const applyBranches = legacy.plan(ctx.doc, map);
  const compiled = studio.inspect(ctx.zip, ctx.doc, map);
  for (const f of compiled?.fields || [])
    if (f.conditions?.length && !f.conditions.includes(-1))
      map.get(f.id).when = f.conditions.map((i) => compiled.fields[i].id);
  const evaluate = rules.prepare([...map.values()]);
  return {
    bytes: await ctx.pack(),
    fields: [...map.values()],
    async render(data) {
      if (!map.size) throw Error("请先添加字段");
      data = evaluate(data).data;
      applyBranches(data);
      const active = studio.inspect(ctx.zip, ctx.doc, map);
      if (!active) return ctx.pack();
      return active.render(active.fields.map((f) => data[f.id]));
    },
  };
}
module.exports = { field, normalize, prepare, resolve };
