const { app, dialog, WebContentsView } = require("electron");
const fs = require("node:fs/promises"),
  path = require("node:path"),
  { randomUUID, randomInt } = require("node:crypto");
const office = require("../../dist");
const { prepare, field, resolve, normalize } = require("./template-model.cjs");
const recommend = require("./recommend.cjs");
const { compile } = require("./studio.cjs");
const { sample } = require("./blueprint.js");
const designers = new WeakMap();
async function start(home, args, open, chosen) {
  let bytes, config, title, extract, destination;
  if (args.mode === "import") {
    const choice = chosen
      ? { filePaths: [chosen] }
      : await dialog.showOpenDialog(home, {
          title: "选择现有合同或已保存的 template.docx",
          properties: ["openFile"],
          filters: [{ name: "Word 合同", extensions: ["docx"] }],
        });
    if (choice.canceled) return;
    const file = choice.filePaths[0];
    if (!/\.docx$/i.test(file) || (await fs.stat(file)).size > 20 * 1024 * 1024)
      throw Error("请选择 20 MB 以内的 DOCX");
    title = path.basename(file, path.extname(file));
    bytes = await fs.readFile(file);
    if (title === "template") {
      const side = path.join(path.dirname(file), "parameters.json");
      try {
        const st = await fs.lstat(side);
        if (!st.isFile() || st.size > 2000000) throw Error("参数文件无效");
        config = JSON.parse(await fs.readFile(side, "utf8"));
        title = path.basename(path.dirname(file));
        if (config?.version === 2) destination = path.dirname(file);
      } catch (e) {
        if (e.code !== "ENOENT") throw e;
      }
    }
    if (args.ai)
      extract = async (items) => {
        const { response } = await dialog.showMessageBox(home, {
          message: "允许 AI 提取合同字段？",
          detail:
            "将把「" +
            path.basename(file) +
            "」中的正文和表格文字发送给 " +
            args.provider +
            "。请确认有权发送这些内容。",
          buttons: ["发送并提取", "仅本地编辑", "取消"],
          cancelId: 2,
          defaultId: 1,
        });
        if (response === 2) throw Error("已取消提取");
        if (response === 1) return [];
        return recommend({
          ...args,
          extract: true,
          prompt: JSON.stringify(items),
        });
      };
  } else {
    const draft =
      args.mode === "sample"
        ? sample
        : await recommend({ ...args, extract: false });
    title = draft.title;
    bytes = await compile(draft);
  }
  const model = await prepare(bytes, config, extract);
  title =
    title.replace(/[\\/:*?"<>|\x00-\x1f]/g, "_").slice(0, 75) || "合同模板";
  const temp = await fs.mkdtemp(
    path.join(app.getPath("temp"), "sparrow-design-"),
  );
  const file = path.join(temp, title + ".docx");
  await fs.writeFile(file, model.bytes, { mode: 0o600 });
  let doc;
  try {
    doc = await office.openOffice(file, { show: false });
    doc.window.once("closed", () =>
      fs.rm(temp, { recursive: true, force: true }).catch(() => {}),
    );
    await attach(doc, model, title, open, args, destination);
    return true;
  } catch (e) {
    doc?.window.destroy();
    await fs.rm(temp, { recursive: true, force: true });
    throw e;
  }
}
// This function executes inside the editor. Only values passed via JSON cross the boundary.
function editorAction(cmd, data) {
  const { editor: e, ew: w } = _getEditor(),
    word = w.AscBuilder.Word.Api.GetDocument();
  const controls = () =>
    word.GetAllContentControls().filter((n) => n.GetTag()?.startsWith("sp2:"));

  const d = e.WordControl.m_oLogicDocument;
  if (cmd === "watch") {
    let timer, last;
    function notify(repeat) {
      const tag =
        word.GetCurrentContentControl()?.GetTag() ||
        d.GetSelectedElementsInfo().GetInlineLevelSdt()?.GetTag();
      const id = tag?.startsWith("sp2:") ? tag.split(":")[1] : null;
      if (id && (repeat || last !== id)) window.templateFocus(id);
      last = id;
    }
    // Word consumes mouseup during canvas selection. Capture the pointer before
    // the SDK and read the final cursor position after it has updated.
    function schedule() {
      clearTimeout(timer);
      timer = setTimeout(() => notify(true), 55);
    }
    for (const event of ["pointerdown", "pointerup", "keyup"])
      w.addEventListener(event, schedule, true);
    e.asc_registerCallback("asc_onFocusObject", () => notify(false));
    return true;
  }
  function tint(c, color) {
    const rgb = color.match(/[a-f0-9]{2}/gi).map((x) => parseInt(x, 16));
    c.SetBorderColor(...rgb);
    for (let i = 0; i < c.GetElementsCount(); i++) {
      const run = c.GetElement(i);
      run.SetColor?.(...rgb);
      run.SetBold?.(true);
    }
  }
  // Pair in document order. A new outer range can change every level inside.
  function paintLevels() {
    const palette = [
      "#336bd6",
      "#a24cbb",
      "#00836d",
      "#bf580c",
      "#be3458",
      "#476512",
    ];
    const stack = [],
      result = [],
      changes = [];
    for (const c of controls()) {
      const [, id, role] = c.GetTag().split(":");
      if (!/^[be]\d+$/.test(role)) continue;
      const index = Number(role.slice(1));
      let entry;
      if (role[0] === "b") {
        if (id === data.id && stack.some((s) => s.id === id))
          throw Error("同一个单选框不能嵌套自身");
        entry = {
          id,
          index,
          level: stack.length + 1,
          color: palette[stack.length % palette.length],
        };
        stack.push(entry);
        result.push(entry);
      } else {
        entry = stack.pop();
        if (entry?.id !== id || entry.index !== index)
          throw Error("判断范围交叉，请完整包含或避开已有判断");
      }
      const rgb = c.GetBorderColor?.()?.GetRGB();
      if (
        !rgb ||
        [rgb.r, rgb.g, rgb.b].some(
          (x, i) => x !== parseInt(entry.color.slice(i * 2 + 1, i * 2 + 3), 16),
        )
      )
        changes.push([c, entry.color]);
    }
    if (stack.length) throw Error("缺少判断结束标记");
    for (const [c, color] of changes) tint(c, color);
    if (changes.length) d.Recalculate();
    return result;
  }
  if (cmd === "levels") {
    d.StartAction(
      w.AscDFH.historydescription_Document_AddInlineLevelContentControl,
    );
    try {
      return paintLevels();
    } catch (err) {
      d.CancelAction();
      throw err;
    } finally {
      d.FinalizeAction();
    }
  }
  if (cmd === "wrap" || cmd === "insert") {
    if (!e.canEdit() || e.collaborativeEditing?.getGlobalLock?.())
      throw Error("文档不可编辑");
    const wrap = cmd === "wrap";
    if (
      !wrap &&
      d.IsSelectionUse() &&
      e.asc_GetSelectedText(false, { NewLineSeparator: "\n" })
    )
      throw Error("请选择单行普通文字或将光标放到插入位置");
    if (
      wrap &&
      !e.asc_GetSelectedText(false, { NewLineSeparator: "\n" })?.trim()
    )
      throw Error("请先选中单选项对应的正文");
    const boundary = (start) => {
      const pos = d.GetContentPosition(wrap, start, []);
      const { Class: run, Position: offset } = pos.at(-1);
      const p = run.Paragraph;
      if (
        !p?.Content.includes(run) ||
        !run.Split2 ||
        offset < 0 ||
        offset > run.Content.length
      )
        throw Error("请将选区边界放在普通正文中");
      return { p, run, offset };
    };
    const start = boundary(d.GetSelectDirection() !== -1),
      end = wrap && boundary(d.GetSelectDirection() === -1);
    if (wrap && start.p.Parent !== end.p.Parent)
      throw Error("请在同一正文区域内选择");
    function put({ p, run, offset }, role, id, label) {
      const c = w.AscBuilder.Word.Api.CreateInlineLvlSdt();
      c.SetId(id);
      c.SetAlias(data.name + " " + label);
      c.SetTag("sp2:" + data.id + role);
      c.AddText(label);

      const index = p.Content.indexOf(run);
      if (index < 0) throw Error("选区已变化");
      if (run.IsParaEndRun?.()) p.AddToContent(index, c.Sdt);
      else {
        run.Split2(offset, p, index);
        p.AddToContent(index + 1, c.Sdt);
      }
    }
    d.StartAction(
      w.AscDFH.historydescription_Document_AddInlineLevelContentControl,
    );
    try {
      d.RemoveSelection();
      if (wrap) {
        put(end, ":e" + data.index, data.endId, "【/" + data.value + "】");
        put(
          start,
          ":b" + data.index,
          data.wordId,
          "【" + data.name + "=" + data.value + "】",
        );
        paintLevels();
      } else put(start, "", data.wordId, data.name);
      d.Recalculate();
      d.UpdateInterface();
      d.UpdateSelection();
    } catch (err) {
      d.CancelAction();
      throw err;
    } finally {
      d.FinalizeAction();
    }
    return true;
  }
  if (cmd === "mark") {
    window.__templateRevision = _eoRevision();
    return true;
  }
  if (cmd === "fresh")
    return (
      !!window.__templateRevision && _eoSameRevision(window.__templateRevision)
    );
  if (cmd === "protect") {
    const d = e.WordControl.m_oLogicDocument;
    if (
      d.GetSelectedElementsInfo({ CheckAllSelection: true }).GetAllSdts()
        .length ||
      word.GetCurrentContentControl?.()
    )
      throw Error("选区包含控件，请选择普通正文");
    return true;
  }
  if (cmd === "append") {
    const A = w.AscBuilder.Word.Api,
      d = e.WordControl.m_oLogicDocument;
    if (!e.canEdit() || e.collaborativeEditing?.getGlobalLock?.())
      throw Error("文档正在锁定");
    let count = controls().length;
    function insert(p, ref) {
      const ctrl = A.CreateInlineLvlSdt();
      ctrl.SetId(ref.wordId);
      ctrl.SetAlias(ref.name);
      ctrl.SetTag("sp2:" + ref.id);
      ctrl.AddText(ref.name);
      p.AddElement(ctrl);
      count++;
    }
    const push = (n) => {
      if (word.Push(n) === false) throw Error("无法追加内容");
    };
    d.StartAction(
      w.AscDFH.historydescription_Document_AddInlineLevelContentControl,
    );
    try {
      for (const b of data.blocks) {
        if (b.table) {
          const t = A.CreateTable(b.cols.length, b.total ? 3 : 2);
          if (b.total) {
            t.SetWidth("percent", 100);
            t.SetTableLayout("fixed");
          }
          b.cols.forEach((c, i) => {
            if (b.total) {
              const head = t.GetCell(0, i).GetContent().GetElement(0);
              head.SetJc("center");
              t.GetCell(1, i).GetContent().GetElement(0).SetJc("center");
            }
            t.GetCell(0, i)
              .GetContent()
              .GetElement(0)
              .AddText(c.header || c.name);
            insert(t.GetCell(1, i).GetContent().GetElement(0), c);
          });
          push(t);
          if (b.total) {
            t.MergeCells(b.cols.map((_, i) => t.GetCell(2, i)));
            const foot = t.GetCell(2, 0).GetContent().GetElement(0);
            foot.SetJc("right");
            foot.AddText("总价格：");
            insert(foot, { ...b.total, name: "总价" });
            foot.AddText(" 元");
          }
        } else {
          const p = A.CreateParagraph();
          if (b.cols)
            for (const c of b.cols) {
              p.AddText(c.name + "：");
              insert(p, c);
              p.AddText("  ");
            }
          else {
            if (b.gate) insert(p, b.gate);
            for (const part of b.parts) {
              if (typeof part !== "string") insert(p, part);
              else if (part) {
                const r = A.CreateRun();
                r.AddText(part);
                if (b.heading) {
                  r.SetBold(true);
                  r.SetFontSize(28);
                }
                p.AddElement(r);
              }
            }
          }
          push(p);
        }
      }
      if (data.blocks.at(-1).table) push(A.CreateParagraph());
      if (controls().length !== count) throw Error("未能完整写入组件");
      d.MoveCursorToEndPos(false);
      d.Recalculate();
      d.UpdateInterface();
      d.UpdateSelection();
    } catch (err) {
      d.CancelAction();
      throw err;
    } finally {
      d.FinalizeAction();
    }
    return true;
  }
  const matches = () =>
    controls().filter(
      (n) =>
        n.GetTag().split(":")[1] === data.id &&
        (!data.role || n.GetTag().split(":")[2] === data.role),
    );
  if (cmd === "locate") {
    const items = matches();
    if (!items.length) throw Error("未找到控件");
    items[(data.at || 0) % items.length].Select();
    return items.length;
  }
  if (cmd === "remove")
    for (const n of matches())
      e.asc_RemoveContentControlWrapper(n.GetInternalId());
  if (cmd === "bind") {
    const text = e.asc_GetSelectedText(false, { NewLineSeparator: "\n" });
    if (!text?.trim() || /[\n\r]/.test(text))
      throw Error("请在左侧选中一段未绑定的单行文字");
    const pr = new w.AscCommon.CContentControlPr();
    pr.put_Id(data.wordId);
    pr.put_Alias(data.name);
    pr.put_Tag("sp2:" + data.id);
    const before = matches().length;
    e.asc_AddContentControl(w.Asc.c_oAscSdtLevelType.Inline, pr);
    if (matches().length !== before + 1)
      throw Error("选区无法绑定，请检查是否已有控件");
  }
  return controls().map((n) => n.GetTag().split(":")[1]);
}
function setupTitlebar() {
  document.documentElement.style.setProperty("--panel", "392px");
  window.dispatchEvent(new Event("resize"));
  const saveButton = document.getElementById("sp-save");
  saveButton.textContent = "保存模板";
  saveButton.title = "保存模板  ⌘ / Ctrl + S";
  saveButton.setAttribute("aria-label", "保存模板");
  saveButton.style.cssText =
    "background:light-dark(#222,#eee);color:light-dark(white,#222);padding:0 15px;font-weight:600";
  document.getElementById("sp-actions").append(saveButton);
  saveButton.onclick = async () => {
    saveButton.disabled = true;
    try {
      await window.templateSave();
    } finally {
      saveButton.disabled = false;
    }
  };
}
async function attach(doc, model, title, open, initial, destination) {
  const win = doc.window,
    wc = win.webContents;
  const view = new WebContentsView({
    webPreferences: {
      preload: path.join(__dirname, "designer-preload.cjs"),
      sandbox: true,
      contextIsolation: true,
      nodeIntegration: false,
    },
  });
  const panel = view.webContents;
  panel.setWindowOpenHandler(() => ({ action: "deny" }));
  panel.on("will-navigate", (e) => e.preventDefault());
  win.setMinimumSize(970, 620);
  win.setSize(1390, 870);
  let wide = false;
  const layout = () => {
    const [w, h] = win.getContentSize();
    view.setBounds(
      wide
        ? { x: 0, y: 0, width: w, height: h }
        : { x: w - 392, y: 44, width: 392, height: h - 44 },
    );
  };
  win.contentView.addChildView(view);
  layout();
  win.on("resize", layout);
  win.once("closed", () => {
    if (!panel.isDestroyed()) panel.close();
  });
  await wc.executeJavaScript("(" + setupTitlebar.toString() + ")()");
  const action = (cmd, data = {}) =>
    wc.executeJavaScript(
      "(" +
        editorAction.toString() +
        ")(" +
        JSON.stringify(cmd) +
        "," +
        JSON.stringify(data) +
        ")",
    );
  let fields = model.fields,
    dirty = !model.reopened,
    busy = false,
    revision = 0;
  const registry = new Map(fields.map((f) => [f.id, f]));
  const update = (raw) => {
    const next = normalize(raw, false);
    if (
      next.length !== fields.length ||
      next.some((f) => !fields.some((a) => a.id === f.id))
    )
      throw Error("请同步组件");
    fields = next;
    for (const f of fields) registry.set(f.id, f);
    dirty = true;
    revision++;
  };
  async function refreshLevels() {
    if (!fields.some((f) => f.radio || f.branches)) return;
    const levels = await action("levels");
    for (const { id, index, level, color } of levels) {
      const f = fields.find((f) => f.id === id);
      if (f?.radio?.[index]) Object.assign(f.radio[index], { level, color });
    }
  }
  async function snapshot() {
    await refreshLevels();
    if (await wc.executeJavaScript("_eoHasUnsavedChanges()")) dirty = true;
    await doc.save();
    return resolve(await fs.readFile(doc.file), fields);
  }
  async function save() {
    if (busy) throw Error("正在保存，请稍候");
    busy = true;
    try {
      const ver = revision;
      const result = await snapshot();
      const choice = destination
        ? { filePath: destination }
        : await dialog.showSaveDialog(win, {
            title: "保存为新模板文件夹",
            defaultPath: title + "-模板",
            buttonLabel: "保存模板",
          });
      if (choice.canceled) return false;
      const dest = choice.filePath;
      let keepBackup = false;
      const stage = await fs.mkdtemp(
        path.join(path.dirname(dest), ".sparrow-"),
      );
      try {
        await fs.writeFile(path.join(stage, "template.docx"), result.bytes, {
          mode: 0o600,
        });
        await fs.writeFile(
          path.join(stage, "parameters.json"),
          JSON.stringify(
            {
              version: 2,
              title,
              document: "template.docx",
              fields: result.fields,
            },
            null,
            2,
          ),
          { mode: 0o600 },
        );
        if (!destination) {
          try {
            await fs.lstat(dest);
            throw Error("请使用新名称，以保留已有模板");
          } catch (e) {
            if (e.code !== "ENOENT") throw e;
          }
          await fs.rename(stage, dest);
          destination = dest;
        } else {
          // Only replace the two owned files, keeping sibling files intact.
          const names = ["template.docx", "parameters.json"];
          for (const n of names) {
            const file = path.join(dest, n);
            if (!(await fs.lstat(file)).isFile())
              throw Error("模板文件已变化，请重新打开");
            await fs.copyFile(file, path.join(stage, n + ".old"));
          }
          await fs.rename(
            path.join(stage, names[0]),
            path.join(dest, names[0]),
          );
          try {
            await fs.rename(
              path.join(stage, names[1]),
              path.join(dest, names[1]),
            );
          } catch (err) {
            try {
              await fs.rename(
                path.join(stage, names[0] + ".old"),
                path.join(dest, names[0]),
              );
            } catch {
              keepBackup = true;
              throw Error("恢复失败，原文件已备份至 " + stage);
            }
            throw err;
          }
        }
      } finally {
        if (!keepBackup) await fs.rm(stage, { recursive: true, force: true });
      }
      if (ver === revision) dirty = false;
      panel.send("designer-status", "已保存到 " + dest);
      return true;
    } finally {
      busy = false;
    }
  }
  const project = {
    save,
    window: win,
    dirty: () => dirty,
    busy: () => busy,
    view,
  };
  designers.set(win, project);
  win.templateProject = project;
  const assistant = require("./copilot.cjs").session(doc, action, initial);
  win.once("closed", () => assistant.cancel());
  for (const web of [wc, panel])
    web.on("before-input-event", (ev, key) => {
      if (
        key.type === "keyDown" &&
        (key.meta || key.control) &&
        !key.alt &&
        !key.shift &&
        key.key.toLowerCase() === "s"
      ) {
        ev.preventDefault();
        if (!key.isAutoRepeat && !busy)
          save().catch((e) => panel.send("designer-status", e.message));
      }
    });
  wc.ipc.handle("save-template", async (ev) => {
    if (ev.senderFrame !== wc.mainFrame) return;
    try {
      return await save();
    } catch (e) {
      panel.send("designer-status", e.message);
      return false;
    }
  });
  panel.ipc.handle("designer", async (ev, cmd, data = {}) => {
    if (ev.senderFrame !== panel.mainFrame) throw Error("未知来源");
    if (cmd === "wide") {
      wide = !!data.open;
      layout();
      return;
    }
    if (cmd === "get") return { fields, report: model.report };
    if (cmd === "update") {
      update(data.fields);
      return;
    }
    if (busy) throw Error("请等待当前操作完成");

    if (cmd === "product") {
      busy = true;
      try {
        const { columns, group, summary } = data;
        const valid = (s) =>
          typeof s === "string" &&
          s.trim() &&
          s.length <= 40 &&
          !/[\[\].\x00-\x1f]/.test(s);
        if (!valid(group) || fields.some((f) => f.group === group))
          throw Error("请填写未使用的表名");
        if (
          !valid(summary) ||
          fields.some((f) => !f.group && f.name === summary)
        )
          throw Error("请填写未使用的合计字段名");
        if (
          !Array.isArray(columns) ||
          columns.length < 4 ||
          columns.length > 10 ||
          new Set(columns.map((c) => c.name)).size !== columns.length ||
          columns.some(
            (c) =>
              !valid(c.name) ||
              !valid(c.header) ||
              !["name", "price", "qty", "amount", "text", "number"].includes(
                c.role,
              ),
          )
        )
          throw Error("请检查列名和表头，列名不能重复");
        const next = structuredClone(fields);
        const cols = columns.map((c) =>
          field(c.name, ["text", "name"].includes(c.role) ? "text" : "number", {
            kind: "t",
            group,
            required: !["text", "number"].includes(c.role),
            width: 50,
          }),
        );
        function column(role) {
          if (columns.filter((c) => c.role === role).length !== 1)
            throw Error("请保留产品、单价、数量和总价列");
          return cols[columns.findIndex((c) => c.role === role)];
        }
        column("name");
        const price = column("price"),
          qty = column("qty"),
          amount = column("amount"),
          total = field(summary, "number");
        next.push(...cols, total);
        const rules = require("./rules.js");
        amount.formula = rules.bind(
          amount,
          rules.reference(amount, price) + " * " + rules.reference(amount, qty),
          next,
        );
        total.formula = rules.bind(total, rules.reference(total, amount), next);
        const checked = normalize(next);
        rules.prepare(checked);
        const ref = (f) => ({
          id: f.id,
          name: f.name,
          wordId: randomInt(1, 2147483647),
        });
        await action("append", {
          blocks: [
            {
              table: true,
              cols: cols.map((f, i) => ({
                ...ref(f),
                header: columns[i].header,
              })),
              total: ref(total),
            },
          ],
        });
        fields = checked;
        for (const f of fields) registry.set(f.id, f);
        dirty = true;
        revision++;
        return { fields, id: cols[0].id };
      } finally {
        busy = false;
      }
    }
    if (cmd === "custom") {
      busy = true;
      try {
        const next = structuredClone(fields);
        let target = next.find((f) => f.id === data.key);
        const name = data.name?.trim();
        if (
          !target &&
          (!name ||
            name.length > 64 ||
            next.some((f) => f.name === name && !f.group))
        )
          throw Error("请填写唯一的组件名称，或选择已有组件");
        let mode,
          extra = {};
        if (data.mode === "radio") {
          const value = data.value?.trim();
          if (!value || value.length > 64)
            throw Error("请填写选项值（最多 64 字）");
          if (!target) {
            target = field(name, "select", {
              source: { kind: "list", key: "" },
            });
            next.push(target);
          }
          if (target.type !== "select" || target.group || target.branches)
            throw Error("请选择普通单选或下拉组件");
          if (!target.options.includes(value)) target.options.push(value);
          target.radio ??= [];
          extra = {
            value,

            index: target.radio.length,
            endId: randomInt(1, 2147483647),
          };
          target.radio.push({ value, color: "#336bd6", level: 1 });
          mode = "wrap";
        } else {
          if (target) throw Error("请新建内容控件");
          target = field(name, data.type || "text");
          if (data.link) {
            target.link = data.link;
            target.required = false;
          }
          next.push(target);
          const selected = await doc.api.getSelection().catch(() => null);
          mode = selected?.text ? "bind" : "insert";
          if (mode === "bind") await action("protect");
        }
        const checked = normalize(next);
        require("./rules.js").prepare(checked);
        await action(mode, {
          ...extra,
          id: target.id,
          name: target.name,
          wordId: randomInt(1, 2147483647),
        });
        fields = checked;
        if (mode === "wrap") await refreshLevels();
        for (const f of fields) registry.set(f.id, f);
        dirty = true;
        revision++;
        return { fields, id: target.id };
      } finally {
        busy = false;
      }
    }
    if (cmd === "ai-settings") return assistant.settings();
    if (cmd === "ai-cancel") {
      assistant.cancel();
      return;
    }
    if (cmd === "ai-propose")
      return assistant.propose(data, structuredClone(fields), revision);
    if (cmd === "ai-apply") {
      busy = true;
      try {
        const next = await assistant.apply(data.token, revision);
        if (next) {
          fields = next;
          for (const f of fields) registry.set(f.id, f);
        }
        dirty = true;
        revision++;
        return fields;
      } finally {
        busy = false;
      }
    }
    if (cmd === "locate") return action("locate", data);
    if (cmd === "save") return save();
    if (cmd === "validate") {
      busy = true;
      try {
        return (await snapshot()).fields;
      } finally {
        busy = false;
      }
    }
    if (cmd === "test") {
      busy = true;
      try {
        const result = await snapshot();
        const bytes = await result.render(data.values);
        const choice = await dialog.showSaveDialog(win, {
          title: "生成测试合同",
          defaultPath: title + "-测试.docx",
          filters: [{ name: "Word", extensions: ["docx"] }],
        });
        if (choice.canceled) return false;
        if (!/\.docx$/i.test(choice.filePath))
          throw Error("请保留 .docx 扩展名");
        await fs.writeFile(choice.filePath, bytes, { flag: "wx", mode: 0o600 });
        return open(choice.filePath);
      } finally {
        busy = false;
      }
    }
    if (["remove", "bind", "sync"].includes(cmd)) {
      let f = fields.find((x) => x.id === data.id);
      if (cmd === "bind" && !f) {
        if (!data.name?.trim() || data.name.length > 64)
          throw Error("请填写字段名称");
        f = field(data.name.trim());
        registry.set(f.id, f);
      }
      if (
        cmd === "bind" &&
        !fields.some((a) => a.id === f.id) &&
        fields.length >= 120
      )
        throw Error("最多 120 个组件");
      const ids = await action(cmd, {
        id: f?.id,
        name: f?.name,
        wordId: randomInt(1, 2147483647),
      });
      const live = new Set(ids);
      fields = fields.filter((a) => live.has(a.id));
      for (const id of live)
        if (!fields.some((a) => a.id === id) && registry.has(id))
          fields.push(registry.get(id));
      await refreshLevels();
      dirty = true;
      revision++;
      return fields;
    }
    throw Error("未知操作");
  });
  await refreshLevels();
  await panel.loadFile(path.join(__dirname, "designer.html"));
  wc.ipc.on("template-focus", (ev, id) => {
    if (
      ev.senderFrame === wc.mainFrame &&
      !panel.isDestroyed() &&
      fields.some((f) => f.id === id)
    )
      panel.send("designer-focus", id);
  });
  await action("watch");
  win.show();
  win.focus();
}
module.exports = { start, designers };
