const { parse, checkName } = require("./blueprint.js");
const fs = require("node:fs/promises"),
  path = require("node:path"),
  Zip = require("jszip");
const { XMLSerializer } = require("@xmldom/xmldom");
const ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const escape = (s) =>
  String(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
function tag(f) {
  if (
    f.type === "select" &&
    (!f.options.length ||
      f.options.some((x) => !x.trim() || /[|\x00-\x1f]/.test(x)))
  )
    throw Error("请设置选项：" + f.name);
  const str = [
    "sp1",
    f.kind,
    f.group,
    f.name,
    f.type,
    f.required ? "1" : "0",
    ...(f.type === "select" ? f.options : []),
  ].join("|");
  if (str.length > 64) throw Error("请缩短名称或选项：" + f.name);
  return str;
}
async function compile(draft) {
  const model = parse(draft);
  const z = await Zip.loadAsync(
    await fs.readFile(
      path.join(__dirname, "../../native/Resources/templates/blank.docx"),
    ),
  );
  let id = 100;
  const run = (text, size = 22, bold = false, color = "233047") =>
    '<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="宋体"/>' +
    (bold ? "<w:b/>" : "") +
    '<w:color w:val="' +
    color +
    '"/><w:sz w:val="' +
    size +
    '"/></w:rPr><w:t xml:space="preserve">' +
    escape(text) +
    "</w:t></w:r>";
  function control(f) {
    const label =
      (f.group ? f.group + " · " : f.kind === "q" ? "可选 · " : "字段 · ") +
      f.name;
    return (
      '<w:sdt><w:sdtPr><w:alias w:val="' +
      escape(label) +
      '"/><w:tag w:val="' +
      escape(tag(f)) +
      '"/><w:id w:val="' +
      ++id +
      '"/><w:text/></w:sdtPr><w:sdtContent>' +
      run(f.kind === "q" ? "〔" + f.name + "〕" : f.name, 22, false, "225CA1") +
      "</w:sdtContent></w:sdt>"
    );
  }
  const p = (inner, align = "left", before = 0) =>
    '<w:p><w:pPr><w:spacing w:before="' +
    before +
    '" w:after="110" w:line="350" w:lineRule="auto"/><w:jc w:val="' +
    align +
    '"/></w:pPr>' +
    inner +
    "</w:p>";
  let body = p(run(model.title, 36, true), "center", 100);
  for (const b of model.blocks) {
    if (!b.cols) {
      body += p(
        (b.gate ? control(b.gate) : "") +
          b.parts
            .map((x) =>
              typeof x === "string"
                ? run(x, b.heading ? 25 : 22, b.heading)
                : control(x),
            )
            .join(""),
        "left",
        b.heading ? 160 : 0,
      );
    } else if (!b.table) {
      body += p(
        b.cols.map((f) => run(f.name + "：") + control(f)).join(run("　　")),
      );
    } else {
      const width = Math.floor(9200 / b.cols.length);
      const row = (head) =>
        "<w:tr>" +
        (head ? "<w:trPr><w:tblHeader/></w:trPr>" : "") +
        b.cols
          .map(
            (f) =>
              '<w:tc><w:tcPr><w:tcW w:w="' +
              width +
              '" w:type="dxa"/>' +
              (head ? '<w:shd w:fill="EAF0F9"/>' : "") +
              "</w:tcPr>" +
              p(head ? run(f.name, 21, true) : control(f), "center", 80) +
              "</w:tc>",
          )
          .join("") +
        "</w:tr>";
      body +=
        '<w:tbl><w:tblPr><w:tblW w:w="9200" w:type="dxa"/><w:tblBorders>' +
        ["top", "left", "bottom", "right", "insideH", "insideV"]
          .map((k) => "<w:" + k + ' w:val="single" w:sz="4" w:color="B8C6D8"/>')
          .join("") +
        "</w:tblBorders></w:tblPr><w:tblGrid>" +
        b.cols.map(() => '<w:gridCol w:w="' + width + '"/>').join("") +
        "</w:tblGrid>" +
        row(true) +
        row(false) +
        "</w:tbl>";
    }
  }
  z.file(
    "word/document.xml",
    '<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="' +
      ns +
      '"><w:body>' +
      body +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1260" w:bottom="1260" w:left="1350" w:right="1350" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>',
  );
  return z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}
const all = (n, k) => Array.from(n.getElementsByTagNameNS(ns, k));
function parent(n, k) {
  while (n && n.localName !== k) n = n.parentNode;
  if (!n) throw Error("控件位置异常，请检查模板");
  return n;
}
function inspect(z, doc, bindings) {
  const fields = [],
    groups = new Map(),
    gates = new Map();
  function decode(n) {
    const pr = Array.from(n.childNodes).find((x) => x.localName === "sdtPr");
    const value = pr && all(pr, "tag")[0]?.getAttributeNS(ns, "val");
    if (bindings && value?.startsWith("sp2:")) {
      if (value.split(":").length > 2) return;
      const f = bindings.get(value.slice(4));
      if (!f) throw Error("无效控件");
      return { ...f };
    }
    if (bindings || !value?.startsWith("sp1|")) return;
    const [, kind, group, name, type, flag, ...options] = value.split("|");
    checkName(name);
    if (
      !["f", "q", "r", "t"].includes(kind) ||
      !["text", "number", "date", "select", "toggle"].includes(type) ||
      ["t", "r"].includes(kind) !== !!group ||
      (kind === "q") !== (type === "toggle")
    )
      throw Error("模板控件格式无效");
    if (group) checkName(group);
    return { kind, group, name, type, required: flag === "1", options };
  }
  function index(f) {
    return fields.findIndex((a) =>
      bindings ? a.id === f.id : a.name === f.name && a.group === f.group,
    );
  }
  for (const n of all(doc, "sdt")) {
    const f = decode(n);
    if (!f) continue;
    let i = index(f);
    if (i === -1) {
      i = fields.length;
      fields.push(f);
    } else if (!bindings && tag(fields[i]) !== tag(f))
      throw Error("同名控件配置不一致：" + f.name);
    if (f.group) {
      const block = parent(n, f.kind === "t" ? "tr" : "p");
      if (groups.has(f.group) && groups.get(f.group) !== block)
        throw Error("每组明细只能有一个样板行");
      groups.set(f.group, block);
    }
    if (f.kind === "q") gates.set(parent(n, "p"), i);
  }
  if (!fields.length) return;
  if (fields.length > 120) throw Error("模板组件过多");
  function paragraph(n) {
    if (n.parentNode.localName === "p") return n.parentNode;
    return all(n, "p")[0] || n;
  }
  for (const f of fields.filter((a) => a.kind === "f")) {
    const matches = all(doc, "sdt").filter((n) => {
      const a = decode(n);
      return a && index(a) === index(f);
    });
    f.conditions = matches.map((n) => gates.get(paragraph(n)) ?? -1);
  }
  return {
    studio: true,
    fields,
    async configure(custom) {
      if (!Array.isArray(custom) || custom.length !== fields.length)
        throw Error("组件数量不匹配");
      for (const n of all(doc, "sdt")) {
        const f = decode(n);
        if (!f || f.kind === "q") continue;
        const option = custom[index(f)];
        if (!["text", "number", "date", "select"].includes(option.type))
          throw Error("组件类型无效");
        const val = tag({
          ...f,
          type: option.type,
          required: !!option.required,
          options: option.options,
        });
        all(n, "tag")[0].setAttributeNS(ns, "w:val", val);
      }
      z.file("word/document.xml", new XMLSerializer().serializeToString(doc));
      return z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
    },
    async render(values) {
      if (!Array.isArray(values) || values.length !== fields.length)
        throw Error("字段不匹配");
      for (const [p, i] of gates) {
        if (typeof values[i] !== "boolean") throw Error("请检查可选条款");
        if (!values[i]) p.parentNode.removeChild(p);
      }
      function fill(root, row) {
        for (const n of all(root, "sdt")) {
          const f = decode(n);
          if (!f) continue;
          const i = index(f);
          if (f.kind === "q") {
            n.parentNode.removeChild(n);
            continue;
          }
          let value = f.group ? values[i]?.[row] : values[i];
          if (f.type === "checkbox") {
            if (typeof value !== "boolean") throw Error("请检查" + f.name);
            value = value ? "☑" : "☐";
          }
          if (
            typeof value !== "string" ||
            value.length > 2000 ||
            /[\x00-\x1f]/.test(value) ||
            (!value.trim() && fields[i].required)
          )
            throw Error("请填写" + f.name);
          if (
            value &&
            ((fields[i].type === "number" && !/^-?\d+(\.\d+)?$/.test(value)) ||
              (fields[i].type === "date" && !/^\d{4}-\d\d-\d\d$/.test(value)) ||
              (fields[i].type === "select" &&
                !fields[i].options.includes(value)))
          )
            throw Error("请检查" + f.name);
          const r =
            all(n, "r")[0]?.cloneNode(true) || doc.createElementNS(ns, "w:r");
          for (const child of Array.from(r.childNodes))
            if (child.localName !== "rPr") r.removeChild(child);
          const color = all(r, "color")[0];
          if (color?.getAttributeNS(ns, "val") === "225CA1")
            color.parentNode.removeChild(color);
          const t = doc.createElementNS(ns, "w:t");
          t.setAttribute("xml:space", "preserve");
          t.textContent = value;
          r.appendChild(t);
          if (n.parentNode.localName === "p" || !all(n, "p").length) {
            n.parentNode.replaceChild(r, n);
          } else {
            const block = all(n, "p")[0].cloneNode(true);
            for (const child of Array.from(block.childNodes))
              if (child.localName !== "pPr") block.removeChild(child);
            block.appendChild(r);
            n.parentNode.replaceChild(block, n);
          }
        }
      }
      for (const [name, block] of groups) {
        const cols = fields
          .map((f, i) => (f.group === name ? values[i] : null))
          .filter((x) => x !== null);
        const count = cols[0]?.length;
        if (
          !count ||
          count > 100 ||
          cols.some((c) => !Array.isArray(c) || c.length !== count)
        )
          throw Error("明细需填写 1–100 行");
        for (let i = 0; i < count; i++) {
          const copy = block.cloneNode(true);
          fill(copy, i);
          block.parentNode.insertBefore(copy, block);
        }
        block.parentNode.removeChild(block);
      }
      fill(doc);
      z.file("word/document.xml", new XMLSerializer().serializeToString(doc));
      return z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
    },
  };
}
module.exports = { inspect, compile };
