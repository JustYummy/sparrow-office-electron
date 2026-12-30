const fs = require("node:fs/promises"),
  path = require("node:path");
const JSZip = require("jszip");
const { DOMParser, XMLSerializer } = require("@xmldom/xmldom");
const all = (node, name) => Array.from(node.getElementsByTagNameNS("*", name));
const direct = (node, name) =>
  Array.from(node.childNodes).filter((n) => n.localName === name);
const labels =
  "供应商名称|供应商地址|供应商|客户名称|客户地址|客户|甲方地址|乙方地址|甲方|乙方|买方|卖方|地址|收货地址|联系人|联系电话|电话|合同编号|合同金额|总金额|金额|单价|数量|签订日期|交货日期|日期|产品名称|商品名称|付款方式|币种";
const label = new RegExp("^(" + labels + ")$");
const labeled = new RegExp("^(\\s*(" + labels + ")\\s*[：:]\\s*)([^；;\\n]*)$");
function kind(name) {
  if (/日期|date$/i.test(name)) return "date";
  if (/金额|单价|数量|总价|价格|税率|amount|quantity|price/i.test(name))
    return "number";
  return "text";
}
function readXml(text) {
  if (/<!DOCTYPE/i.test(text)) throw Error("模板包含不支持的 XML 声明");
  return new DOMParser({
    errorHandler: () => {
      throw Error("模板 XML 无法解析");
    },
  }).parseFromString(text, "application/xml");
}
// Work backwards so earlier character offsets remain valid even across style runs.
function replaceRuns(nodes, start, end, value) {
  let pos = 0,
    done = false;
  for (const n of nodes) {
    const text = n.textContent,
      stop = pos + text.length;
    if (
      (stop > start && pos < end) ||
      (!done && start === end && stop >= start)
    ) {
      n.textContent =
        text.slice(0, Math.max(0, start - pos)) +
        (done ? "" : value) +
        text.slice(Math.max(0, end - pos));
      n.setAttributeNS(
        "http://www.w3.org/XML/1998/namespace",
        "xml:space",
        "preserve",
      );
      done = true;
    }
    pos = stop;
  }
}
async function useDesigner(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const entry = zip.file("word/document.xml");
  if (!entry || entry._data?.uncompressedSize > 80000000) return false;
  const xml = readXml(await entry.async("string"));
  return all(xml, "sdtPr").some(
    (pr) =>
      !direct(pr, "tag")[0]
        ?.getAttributeNS(pr.namespaceURI, "val")
        ?.startsWith("sp1|"),
  );
}
async function inspect(bytes, ext) {
  const zip = await JSZip.loadAsync(bytes);
  const files = Object.values(zip.files);
  if (
    files.length > 5000 ||
    files.reduce((sum, f) => sum + (f._data?.uncompressedSize || 0), 0) >
      80 * 1024 * 1024
  )
    throw Error("模板解压后过大");
  if (ext === "docx" && zip.file("word/document.xml")) {
    const xml = await zip.file("word/document.xml").async("string");
    if (xml.includes("sp1|")) {
      const next = require("./studio.cjs").inspect(zip, readXml(xml));
      if (next) return next;
    }
  }
  const replacedShared = new Set();
  const parts = new Map(),
    fields = [],
    ids = new Map(),
    edits = [];
  async function xml(key) {
    const entry = zip.file(key);
    if (!entry) throw Error("缺少模板内容，请检查文件格式");
    const doc = readXml(await entry.async("string"));
    parts.set(key, doc);
    return doc;
  }
  function field(name, old = null, options = []) {
    const key = JSON.stringify([name, old]);
    if (!ids.has(key)) {
      if (fields.length >= 200) throw Error("字段超过 200 个，请拆分模板");
      ids.set(key, fields.length);
      fields.push({
        name,
        old,
        options,
        type: options.length ? "select" : kind(name),
        count: 0,
      });
    }
    const id = ids.get(key),
      f = fields[id];
    if (options.length && !f.options.length) {
      f.options = options;
      f.type = "select";
    }
    if (options.length && JSON.stringify(options) !== JSON.stringify(f.options))
      throw Error(name + " 的选项不一致");
    f.count++;
    return id;
  }
  function scan(text, apply, adjacent) {
    const ranges = [];
    for (const m of text.matchAll(/\{\{([^{}\r\n]{1,250})\}\}/gu)) {
      const [name, ...options] = m[1].split("|").map((x) => x.trim());
      if (!name || options.includes("")) throw Error("请检查占位符名称和选项");
      ranges.push([m.index, m.index + m[0].length, field(name, null, options)]);
    }
    if (!ranges.length) {
      const m = labeled.exec(text);
      if (m && !/[：:]/.test(m[3]))
        ranges.push([m[1].length, text.length, field(m[2], m[3])]);
      else if (adjacent && !label.test(text.trim()) && text.length < 180)
        ranges.push([0, text.length, field(adjacent, text)]);
    }
    if (ranges.length)
      edits.push((values) => {
        for (const [start, end, id] of ranges.slice().reverse()) {
          const value = values[id];
          if (
            value !== null &&
            (fields[id].old === null || value !== fields[id].old)
          )
            apply(
              start,
              end,
              value,
              start === 0 &&
                end === text.length &&
                fields[id].type === "number",
            );
        }
      });
  }
  if (ext === "docx") {
    if (!zip.file("word/document.xml")) throw Error("无效的 Word 模板");
    for (const { name } of files.filter((f) =>
      /^word\/(document|header\d+|footer\d+)\.xml$/.test(f.name),
    )) {
      const doc = await xml(name);
      for (const p of all(doc, "p")) {
        const nodes = all(p, "t").filter((n) => {
          let a = n.parentNode;
          while (a && a.localName !== "p") a = a.parentNode;
          return a === p && n.namespaceURI === p.namespaceURI;
        });
        const text = nodes.map((n) => n.textContent).join("");
        let adjacent;
        if (
          p.parentNode.localName === "tc" &&
          direct(p.parentNode, "p").length === 1
        ) {
          const cell = p.parentNode,
            cells = direct(cell.parentNode, "tc"),
            prev = cells[cells.indexOf(cell) - 1];
          if (prev)
            adjacent = label.exec(
              all(prev, "t")
                .map((n) => n.textContent)
                .join("")
                .trim()
                .replace(/[：:]$/, ""),
            )?.[1];
        }
        if (!nodes.length && adjacent) {
          const r = doc.createElementNS(p.namespaceURI, "w:r"),
            t = doc.createElementNS(p.namespaceURI, "w:t");
          r.appendChild(t);
          p.appendChild(r);
          nodes.push(t);
        }
        scan(text, (s, e, v) => replaceRuns(nodes, s, e, v), adjacent);
      }
    }
  } else {
    const book = await xml("xl/workbook.xml");
    const shared = zip.file("xl/sharedStrings.xml")
      ? all(await xml("xl/sharedStrings.xml"), "si")
      : [];
    for (const { name } of files.filter((f) =>
      /^xl\/worksheets\/[^/]+\.xml$/.test(f.name),
    )) {
      const doc = await xml(name);
      for (const row of all(doc, "row")) {
        let previous;
        const cells = direct(row, "c");
        const last = cells.at(-1);
        if (last && cells.length === 1 && !direct(last, "f").length) {
          const ref = /^([A-Z]+)([0-9]+)$/.exec(last.getAttribute("r"));
          const value = direct(last, "v")[0]?.textContent;
          const src =
            last.getAttribute("t") === "s"
              ? shared[Number(value)]
              : direct(last, "is")[0];
          const title =
            src &&
            label.exec(
              all(src, "t")
                .map((t) => t.textContent)
                .join("")
                .trim()
                .replace(/[：:]$/, ""),
            )?.[1];
          if (title && ref && ref[1].length === 1 && ref[1] !== "Z") {
            const addr = String.fromCharCode(ref[1].charCodeAt(0) + 1) + ref[2];
            scan(
              "",
              (s, e, v, numeric) => {
                const make = (n) =>
                  doc.createElementNS(
                    last.namespaceURI,
                    last.prefix ? last.prefix + ":" + n : n,
                  );
                const cell = make("c");
                cell.setAttribute("r", addr);
                cell.setAttribute("t", numeric ? "n" : "inlineStr");
                const val = make(numeric ? "v" : "is");
                if (numeric) val.textContent = v;
                else {
                  const t = make("t");
                  t.textContent = v;
                  val.appendChild(t);
                }
                cell.appendChild(val);
                row.insertBefore(cell, last.nextSibling);
              },
              title,
            );
          }
        }
        for (const c of cells) {
          const left = previous;
          previous = null;
          if (direct(c, "f").length) {
            for (const v of direct(c, "v")) c.removeChild(v);
            continue;
          }
          const type = c.getAttribute("t"),
            raw = direct(c, "v")[0]?.textContent || "";
          if (type && !["s", "inlineStr", "str", "n"].includes(type)) continue;
          const source =
            type === "s" ? shared[Number(raw)] : direct(c, "is")[0];
          const text = source
            ? all(source, "t")
                .map((t) => t.textContent)
                .join("")
            : raw;
          const col = [...c.getAttribute("r").replace(/\d/g, "")].reduce(
            (a, b) => a * 26 + b.charCodeAt(0) - 64,
            0,
          );
          const title = label.exec(text.trim().replace(/[：:]$/, ""))?.[1];
          if (title) {
            previous = { title, col };
            continue;
          }

          let nodes;
          scan(
            text,
            (s, e, v, numeric) => {
              const make = (n) =>
                doc.createElementNS(
                  c.namespaceURI,
                  c.prefix ? c.prefix + ":" + n : n,
                );
              if (!nodes) {
                if (type === "s") replacedShared.add(Number(raw));
                for (const n of [...direct(c, "v"), ...direct(c, "is")])
                  c.removeChild(n);
                if (numeric) {
                  c.setAttribute("t", "n");
                  const val = make("v");
                  val.textContent = v;
                  c.insertBefore(val, c.firstChild);
                  return;
                }
                c.setAttribute("t", "inlineStr");
                const inline = make("is");
                if (source)
                  for (const n of Array.from(source.childNodes))
                    inline.appendChild(doc.importNode(n, true));
                else {
                  const t = make("t");
                  t.textContent = text;
                  inline.appendChild(t);
                }
                c.insertBefore(inline, c.firstChild);
                nodes = all(inline, "t");
                if (!nodes.length) {
                  const t = make("t");
                  inline.appendChild(t);
                  nodes.push(t);
                }
              }
              replaceRuns(nodes, s, e, v);
            },
            left?.col === col - 1 ? left.title : null,
          );
        }
      }
    }
    edits.push(() => {
      // Clear obsolete strings only when no other cell still uses that entry.
      for (const [key, doc] of parts)
        if (key.startsWith("xl/worksheets/")) {
          for (const c of all(doc, "c"))
            if (c.getAttribute("t") === "s")
              replacedShared.delete(Number(direct(c, "v")[0]?.textContent));
        }
      for (const id of replacedShared)
        if (shared[id])
          for (const t of all(shared[id], "t")) t.textContent = "";
    });
    const calc = all(book, "calcPr")[0];
    if (calc) calc.setAttribute("fullCalcOnLoad", "1");
  }
  if (!fields.length)
    throw Error(
      "未找到字段。请在模板中加入 {{客户}}、{{金额}} 或 {{付款方式|转账|现金}} 再导入。",
    );
  return {
    fields,
    async render(values) {
      if (!Array.isArray(values) || values.length !== fields.length)
        throw Error("字段不匹配");
      let active = 0;
      fields.forEach(({ name, old, type, options }, i) => {
        const v = values[i];
        if (old !== null && v === null) return;
        active++;
        if (
          typeof v !== "string" ||
          !v.trim() ||
          v.length > 2000 ||
          /[\x00-\x1f]/.test(v)
        )
          throw Error("请填写有效的" + name);
        if (old !== null && v === old) return;
        if (type === "select" && !options.includes(v))
          throw Error("请选择" + name);
        if (
          type === "number" &&
          (!/^-?\d+(\.\d+)?$/.test(v) || !Number.isFinite(Number(v)))
        )
          throw Error(name + " 需要填写数字");
        if (type === "date" && !/^\d{4}-\d{2}-\d{2}$/.test(v))
          throw Error("请检查日期");
      });
      if (!active) throw Error("请至少选择一项");
      edits.forEach((edit) => edit(values));
      for (const [key, doc] of parts)
        zip.file(key, new XMLSerializer().serializeToString(doc));
      return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
    },
  };
}
function controller(win, dialog, open) {
  let template,
    busy = false;
  return async (action, data) => {
    if (busy) throw Error("正在处理模板");
    busy = true;
    try {
      if (action === "tryStudio" || action === "saveStudio") {
        const bytes = await require("./studio.cjs").compile(data);
        const name =
          data.title.replace(/[\\/:*?"<>|\x00-\x1f]/g, "_") + ".docx";
        if (action === "tryStudio") {
          const model = await inspect(bytes, "docx");
          template = { bytes, file: name, ext: "docx", suffix: ".docx" };
          return { studio: true, fields: model.fields, name };
        }
        const result = await dialog.showSaveDialog(win, {
          title: "另存 Word 模板",
          defaultPath: name,
          filters: [{ name: "模板", extensions: ["docx"] }],
        });
        if (result.canceled) return;
        if (!/\.docx$/i.test(result.filePath)) throw Error("请选择 DOCX");
        try {
          await fs.writeFile(result.filePath, bytes, {
            flag: "wx",
            mode: 0o600,
          });
        } catch (e) {
          if (e.code === "EEXIST") throw Error("文件已存在，请换一个名称");
          throw e;
        }
        return { opened: await open(result.filePath) };
      }
      if (action === "template") {
        const result = await dialog.showOpenDialog(win, {
          title: "选择合同模板",
          properties: ["openFile"],
          filters: [{ name: "合同模板", extensions: ["docx", "xlsx"] }],
        });
        if (result.canceled) return;
        const file = result.filePaths[0],
          suffix = path.extname(file),
          ext = suffix.slice(1).toLowerCase();
        if (
          !["docx", "xlsx"].includes(ext) ||
          (await fs.stat(file)).size > 20 * 1024 * 1024
        )
          throw Error("请选择 20 MB 以内的 DOCX 或 XLSX");
        const bytes = await fs.readFile(file);
        if (
          ext === "docx" &&
          ((await useDesigner(bytes)) ||
            (path.basename(file) === "template.docx" &&
              (await fs
                .stat(path.join(path.dirname(file), "parameters.json"))
                .catch(() => null))))
        ) {
          await require("./designer.cjs").start(
            win,
            { mode: "import" },
            open,
            file,
          );
          return;
        }
        const { fields, studio } = await inspect(bytes, ext);
        template = { file, bytes, ext, suffix };
        return { name: path.basename(file), fields, studio };
      }
      if (!template) throw Error("请先选择模板");
      const { file, bytes, ext, suffix } = template;
      const model = await inspect(bytes, ext);
      if (action === "reconfigure" && !model.studio)
        throw Error("请选择内容控件模板");
      const output =
        action === "reconfigure"
          ? await model.configure(data.fields)
          : await model.render(data.values);
      const result = await dialog.showSaveDialog(win, {
        title: action === "reconfigure" ? "另存模板副本" : "生成合同副本",
        defaultPath:
          file.slice(0, -suffix.length) +
          (action === "reconfigure" ? "-新版." : "-已填写.") +
          ext,
        filters: [{ name: "合同副本", extensions: [ext] }],
      });
      if (result.canceled) return;
      const dest = result.filePath;
      if (path.extname(dest).toLowerCase() !== "." + ext)
        throw Error("请保留原文件格式");
      try {
        await fs.writeFile(dest, output, { flag: "wx", mode: 0o600 });
      } catch (e) {
        if (e.code === "EEXIST")
          throw Error("文件已存在，请使用新文件名以保留原件");
        throw e;
      }
      return { name: path.basename(dest), opened: await open(dest) };
    } finally {
      busy = false;
    }
  };
}
module.exports = { inspect, controller };
