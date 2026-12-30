(() => {
  const modal = $("studio"),
    error = $("stError"),
    body = $("stBody"),
    title = $("stTitle"),
    config = $("stConfig");
  let imported = null,
    fields = [],
    values = [],
    drafting = false,
    busy = false,
    dirty = false;
  const el = (name, text, cls) => {
    const e = document.createElement(name);
    if (text) e.textContent = text;
    if (cls) e.className = cls;
    return e;
  };
  const btn = (text, fn) => {
    const b = el("button", text);
    b.type = "button";
    b.onclick = fn;
    return b;
  };
  function stage(page, heading) {
    for (const id of ["stStart", "stDesign", "stFill"])
      $(id).hidden = id !== page;
    $("stHeading").textContent = heading;
    error.textContent = "";
    if (!modal.open) modal.showModal();
  }
  async function run(fn) {
    if (busy) return;
    busy = true;
    error.textContent = "";
    for (const id of ["stStart", "stDesign", "stFill"]) $(id).inert = true;
    try {
      await fn();
    } catch (e) {
      error.textContent = e.message.split("Error: ").pop();
    } finally {
      busy = false;
      for (const id of ["stStart", "stDesign", "stFill"]) $(id).inert = false;
    }
  }
  function draft() {
    return { title: title.value, body: body.value, fields };
  }
  function refresh() {
    try {
      if (!imported) fields = blueprint.parse(draft()).fields;
      config.replaceChildren();
      for (const f of fields) {
        const field = el("div", null, "st-field"),
          line = el("div");
        line.append(el("span", (f.group ? f.group + " / " : "") + f.name));
        field.append(line);
        if (f.kind === "q") line.append(el("small", "条款开关"));
        else {
          const select = el("select"),
            req = el("input"),
            label = el("label", "必填"),
            opts = el("input");
          for (const [k, v] of Object.entries({
            text: "文本",
            number: "数字",
            date: "日期",
            select: "下拉",
          }))
            select.add(new Option(v, k));
          select.value = f.type;
          select.setAttribute("aria-label", f.name + "类型");
          req.type = "checkbox";
          req.checked = f.required;
          label.prepend(req);
          opts.placeholder = "选项用 | 分隔";
          opts.value = f.options.join("|");
          opts.hidden = f.type !== "select";
          req.onchange = () => {
            dirty = true;
            f.required = req.checked;
          };
          opts.oninput = () => {
            dirty = true;
            f.options = opts.value
              .split("|")
              .map((x) => x.trim())
              .filter(Boolean);
          };
          select.onchange = () => {
            dirty = true;
            f.type = select.value;
            opts.hidden = f.type !== "select";
          };
          line.append(select, label);
          field.append(opts);
        }
        config.append(field);
      }
      error.textContent = "";
    } catch (e) {
      error.textContent = e.message;
    }
  }
  body.oninput = title.oninput = () => {
    dirty = true;
    refresh();
  };
  function mode(model) {
    imported = model;
    modal.classList.toggle("reconfig", !!model);
    $("stSave").textContent = model ? "另存模板副本" : "保存模板并打开 Word";
    $("stTry").hidden = !!model;
    $("stBack").textContent = model ? "取消调整" : "返回";
  }
  function design(data) {
    mode(null);
    drafting = true;
    dirty = true;
    fields = data.fields || [];
    title.value = data.title;
    body.value = data.body;
    stage("stDesign", "设计模板");
    refresh();
  }
  $("newStudio").onclick = () => stage("stStart", "新建合同模板");
  $("stSample").onclick = () => design(structuredClone(blueprint.sample));
  $("stAI").onclick = () =>
    run(async () => {
      const b = $("stAI");
      b.textContent = "正在起草…";
      const key = $("stKey").value;
      $("stKey").value = "";
      try {
        design(
          await api.run("recommend", {
            prompt: $("stPrompt").value,
            key,
            provider: $("stProvider").value,
            model: $("stModel").value.trim(),
          }),
        );
      } finally {
        b.textContent = "AI 推荐模板";
      }
    });
  function discard() {
    return !dirty || confirm("放弃尚未保存的模板或填写内容？");
  }
  $("stClose").onclick = () => {
    if (!busy && discard()) modal.close();
  };
  modal.oncancel = (e) => {
    if (busy || !discard()) e.preventDefault();
  };
  modal.onclose = () => {
    mode(null);
    dirty = false;
    $("stKey").value = "";
    $("stValues").replaceChildren();
    values = [];
  };
  $("stBack").onclick = () => {
    if (imported) {
      stage("stFill", imported.name);
      mode(null);
      return;
    }
    if (discard()) {
      dirty = false;
      stage("stStart", "新建合同模板");
    }
  };
  Array.from($("stTools").children).forEach(
    (b, i) =>
      (b.onclick = () => {
        const chosen = body.value.slice(body.selectionStart, body.selectionEnd);
        const s = [
          "{{" + (chosen || "新字段") + "}}",
          "\n{{#新明细|名称|数量|单价}}\n",
          "\n{{*新计划|日期|地点}}\n",
          "\n{{?附加条款}}" + (chosen || "在这里填写可选内容。") + "\n",
        ][i];
        body.setRangeText(s, body.selectionStart, body.selectionEnd, "end");
        body.focus();
        body.oninput();
      }),
  );
  $("stSave").onclick = () =>
    run(async () => {
      const result = imported
        ? await api.run("reconfigure", { fields })
        : await api.run("saveStudio", draft());
      if (result) {
        dirty = false;
        modal.close();
        notify(
          "已保存模板，编辑后请保存 Word 文件，再从「合同模板」导入填写。",
        );
      }
    });
  $("stTry").onclick = () =>
    run(async () => {
      const m = await api.run("tryStudio", draft());
      fill(m, true);
    });
  $("stEdit").onclick = () => {
    if (confirm("返回设计将重置试填数据，继续吗？")) {
      stage("stDesign", "设计模板");
      refresh();
    }
  };
  function fill(model, trial = false) {
    const list = model.fields,
      root = $("stValues");
    drafting = trial;
    dirty = true;
    let reconfig = $("stReconfig");
    if (!reconfig) {
      reconfig = btn("调整组件", () => {});
      reconfig.id = "stReconfig";
      $("stEdit").after(reconfig);
    }
    reconfig.hidden = trial;
    reconfig.onclick = () => {
      mode(model);
      fields = structuredClone(model.fields);
      stage("stDesign", "调整组件 · 保留 Word 正文与排版");
      refresh();
    };
    $("stEdit").hidden = !trial;
    stage("stFill", model.name);
    root.replaceChildren();
    values = list.map((f) => (f.group ? [] : null));
    const conditions = [];
    function input(f, i) {
      const label = el("label", f.name + (f.required ? " *" : "")),
        v = el(f.type === "select" ? "select" : "input");
      if (f.type === "select") {
        v.add(new Option("请选择", ""));
        for (const o of f.options) v.add(new Option(o, o));
      } else {
        v.type = f.type === "toggle" ? "checkbox" : f.type;
        v.maxLength = 2000;
        if (f.type === "number") v.step = "any";
      }
      v.required = f.required;
      if (f.kind === "q") {
        label.prepend(v);
        v.onchange = update;
      } else label.append(v);
      if (f.group) values[i].push(v);
      else values[i] = v;
      if (f.conditions) conditions.push({ f, label, v });
      return label;
    }
    function update() {
      for (const { f, label, v } of conditions)
        label.hidden = v.disabled = !f.conditions.some(
          (i) => i === -1 || values[i].checked,
        );
    }
    const simple = el("div", null, "st-line");
    root.append(simple);
    list.forEach((f, i) => {
      if (!f.group) simple.append(input(f, i));
    });
    for (const group of new Set(list.map((f) => f.group).filter(Boolean))) {
      const cols = list
        .map((f, i) => ({ f, i }))
        .filter((c) => c.f.group === group);
      const box = el("div", null, "st-group"),
        head = el("div", null, "st-line"),
        rows = el("div");
      const add = btn("＋ 添加一行", append);
      head.append(
        el(
          "strong",
          group + (cols[0].f.kind === "t" ? " · 明细表" : " · 循环段落"),
        ),
        add,
      );
      function append() {
        const row = el("div", null, "st-line");
        for (const { f, i } of cols) row.append(input(f, i));
        row.append(
          btn("移除", () => {
            if (rows.children.length === 1) return;
            const index = Array.from(rows.children).indexOf(row);
            for (const { i } of cols) values[i].splice(index, 1);
            row.remove();
            sync();
          }),
        );
        rows.append(row);
        sync();
      }
      function sync() {
        add.disabled = rows.children.length >= 100;
        for (const r of rows.children)
          r.lastChild.disabled = rows.children.length === 1;
      }
      box.append(head, rows);
      root.append(box);
      append();
    }
    update();
  }
  window.fillStudio = fill;
  $("stForm").onsubmit = (e) => {
    e.preventDefault();
    run(async () => {
      const result = await api.run("generate", {
        values: values.map((v) =>
          Array.isArray(v)
            ? v.map((c) => c.value.trim())
            : v.type === "checkbox"
              ? v.checked
              : v.value.trim(),
        ),
      });
      if (result) {
        if (drafting) {
          stage("stDesign", "设计模板");
          refresh();
        } else modal.close();
        notify("已生成 " + result.name);
      }
    });
  };
})();
