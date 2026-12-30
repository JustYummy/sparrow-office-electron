const $ = (id) => document.getElementById(id),
  msg = (t) => ($("status").textContent = t);
const run = window.project.run;
window.project.status(msg);
let fields = [],
  pending = Promise.resolve(),
  trial = false,
  readers = {},
  cache = {},
  expanded = new Set();
const labels = {
  text: "文本",
  date: "日期",
  number: "数字",
  select: "下拉",
  toggle: "开关",
  checkbox: "复选框",
};
const el = (tag, text, cls) => {
  const n = document.createElement(tag);
  if (text) n.textContent = text;
  if (cls) n.className = cls;
  return n;
};
const input = (v = "", type = "text") => {
  const n = el("input");
  n.type = type;
  n.value = v;
  return n;
};
const btn = (t, fn, cls) => {
  const b = el("button", t, cls);
  b.type = "button";
  b.onclick = (e) => {
    e.preventDefault();
    fn();
  };
  return b;
};
function select(options, value) {
  const n = el("select");
  for (const [v, t] of Object.entries(options)) n.add(new Option(t, v));
  n.value = value;
  return n;
}
function label(name, n, cls) {
  const l = el("label", name, cls);
  l.append(n);
  return l;
}
function error(e) {
  msg(e.message.split("Error: ").pop());
}
async function work(fn) {
  try {
    await pending;
    await fn();
  } catch (e) {
    error(e);
  }
}
function update() {
  pending = run("update", { fields });
  pending.catch(error);
}
function reorder(i, d) {
  fields.splice(i + d, 0, ...fields.splice(i, 1));
  update();
  render();
}
function action(cmd, data) {
  work(async () => {
    const result = await run(cmd, data);
    if (cmd === "locate") return;
    fields = result;
    if (cmd === "bind") $("name").value = "";
    render();
    msg("正文已同步 · " + fields.length + " 个组件");
  });
}
function render() {
  $("count").textContent = fields.length + " 个组件";
  const list = $("list");
  list.replaceChildren();
  fields.forEach((f, i) => {
    const card = el("details"),
      head = el("summary"),
      grid = el("div", null, "grid");
    card.open = expanded.has(f.id);
    card.ontoggle = () => {
      if (card.isConnected)
        card.open ? expanded.add(f.id) : expanded.delete(f.id);
    };
    let at = 0;
    const title = el("span", (f.group ? f.group + " / " : "") + f.name);
    head.append(
      title,
      el(
        "small",
        (f.radio
          ? "单选框"
          : f.link
            ? "关联"
            : f.formula
              ? "公式"
              : f.rules
                ? "自动判断"
                : f.branches
                  ? "判断"
                  : f.kind === "t"
                    ? "明细列"
                    : labels[f.type]) +
          " · " +
          f.width +
          "%",
      ),
      btn("定位", () => action("locate", { id: f.id, at: at++ }), "locate"),
    );
    function edit(text, n, fn, cls, redraw = false) {
      n.oninput = () => {
        fn(n);
        update();
        if (redraw) {
          expanded.add(f.id);
          render();
        }
      };
      grid.append(label(text, n, cls));
    }
    const name = input(f.name);
    name.maxLength = 64;
    edit("显示名称", name, (n) => {
      f.name = n.value;
      title.textContent = (f.group ? f.group + " / " : "") + n.value;
    });
    if (f.kind !== "q" && !f.branches && !f.radio && !f.link) {
      edit(
        "组件类型",
        select(
          {
            text: "文本",
            date: "日期",
            number: "数字",
            select: "下拉",
            checkbox: "复选框",
          },
          f.type,
        ),
        (n) => {
          f.type = n.value;
          delete f.formula;
          if (f.type === "checkbox") f.required = false;
          if (f.type === "select") f.source.kind = "list";
          else if (f.source.kind === "list") f.source.kind = "manual";
        },
        "",
        true,
      );
      if (!f.formula)
        edit(
          "数据源",
          select(
            { manual: "手动输入", list: "固定选项", database: "数据库 · 预留" },
            f.source.kind,
          ),
          (n) => {
            f.source.kind = n.value;
            delete f.formula;
            if (n.value === "list") f.type = "select";
            else if (f.type === "select") f.type = "text";
          },
          "",
          true,
        );
    }
    if (f.link) {
      const sources = fields.filter((a) => a.id !== f.id && !a.group);
      const src = sources.find((a) => a.id === f.link.field);
      edit(
        "关联数据",
        select(
          Object.fromEntries(sources.map((a) => [a.id, a.name])),
          f.link.field,
        ),
        (n) => {
          f.link.field = n.value;
          f.link.format = "raw";
        },
        "full",
        true,
      );
      edit(
        "显示格式",
        select(window.contractRules.formats(src?.type), f.link.format),
        (n) => (f.link.format = n.value),
        "full",
        true,
      );
      if (["money", "number", "percent"].includes(f.link.format))
        edit(
          "小数位数",
          select(
            Object.fromEntries(Array.from({ length: 9 }, (_, i) => [i, i])),
            String(f.link.precision),
          ),
          (n) => (f.link.precision = Number(n.value)),
          "full",
        );
    }
    if (f.radio) {
      grid.append(el("div", "单选项 · 通过「自定义添加」继续关联选区", "hint"));
      f.radio.forEach((m, index) => {
        const row = el("div", null, "full line"),
          swatch = input(m.color, "color");
        swatch.disabled = true;
        swatch.title = "按嵌套深度自动配色";
        row.append(
          swatch,
          el("span", "第 " + m.level + " 层" + " · " + m.value),
          btn(
            "定位",
            () => action("locate", { id: f.id, role: "b" + index }),
            "locate",
          ),
        );
        grid.append(row);
      });
    }
    const rules = window.contractRules;
    if (rules.gate(f)) {
      const fresh = () => ({ field: "", operator: "equal", compareValue: "" });
      edit(
        "判断方式",
        select(
          { manual: "手动选择", auto: "关联控件自动判断" },
          f.rules ? "auto" : "manual",
        ),
        (n) => {
          if (n.value === "auto")
            f.rules = Array.from(
              { length: Math.max(1, f.options.length - 1) },
              fresh,
            );
          else delete f.rules;
        },
        "full",
        true,
      );
      if (f.rules) {
        const sources = fields.filter((x) => x.id !== f.id && !x.group);
        f.rules.forEach((r, index) => {
          const src = sources.find((x) => x.id === r.field);
          grid.append(
            el(
              "b",
              "满足以下条件时" +
                (f.options.length
                  ? "选择「" + f.options[index] + "」"
                  : "显示条款"),
              "full",
            ),
          );
          edit(
            "关联控件",
            select(
              {
                "": "请选择",
                ...Object.fromEntries(
                  sources.map((x) => [
                    x.id,
                    (rules.gate(x) ? "判断 · " : "") + x.name,
                  ]),
                ),
              },
              r.field,
            ),
            (n) => Object.assign(r, fresh(), { field: n.value }),
            "full",
            true,
          );
          if (!src) return;
          edit(
            "运算符",
            select(rules.operators(src), r.operator),
            (n) => (r.operator = n.value),
            "",
            true,
          );
          if (!["empty", "filled"].includes(r.operator)) {
            const v = rules.binary(src)
              ? select(
                  { "": "请选择", true: "是", false: "否" },
                  r.compareValue,
                )
              : src.type === "select"
                ? select(
                    {
                      "": "请选择",
                      ...Object.fromEntries(src.options.map((v) => [v, v])),
                    },
                    r.compareValue,
                  )
                : input(r.compareValue, src.type);
            if (src.type === "number") v.step = "any";
            edit("比较值", v, (n) => (r.compareValue = n.value));
          }
        });
        grid.append(
          el(
            "div",
            f.options.length
              ? "按顺序判断，均不满足时选择「" + f.options.at(-1) + "」。"
              : "不满足时隐藏条款。",
            "hint",
          ),
        );
      }
    }
    if (f.type === "number") {
      edit(
        "数值来源",
        select(
          { manual: "填写数值", auto: "公式计算" },
          f.formula ? "auto" : "manual",
        ),
        (n) => {
          if (n.value === "auto") f.formula = rules.bind(f, "", fields);
          else delete f.formula;
        },
        "full",
        true,
      );
      if (f.formula) {
        const expr = input(rules.display(f, fields));
        expr.maxLength = 512;
        expr.placeholder = f.group ? "[单价] * [数量]" : "SUM([产品信息.总价])";
        const tip = el("div", null, "hint");
        function verify() {
          try {
            rules.prepare(fields);
            tip.textContent = "支持 + − × ÷、括号和 SUM，结果四舍五入。";
          } catch (e) {
            tip.textContent = e.message;
          }
        }
        edit(
          "计算公式",
          expr,
          (n) => {
            f.formula = rules.bind(f, n.value, fields);
            verify();
          },
          "full",
        );
        const choices = fields.filter(
          (c) => c.type === "number" && c.id !== f.id,
        );
        const pick = select(
          {
            "": "插入字段…",
            ...Object.fromEntries(
              choices.map((c) => [c.id, rules.reference(f, c)]),
            ),
          },
          "",
        );
        pick.onchange = () => {
          const c = choices.find((x) => x.id === pick.value);
          if (!c) return;
          expr.setRangeText(
            rules.reference(f, c),
            expr.selectionStart,
            expr.selectionEnd,
            "end",
          );
          expr.dispatchEvent(new Event("input"));
          pick.value = "";
          expr.focus();
        };
        grid.append(label("引用组件", pick));
        edit(
          "小数位数",
          select(
            Object.fromEntries(
              Array.from({ length: 9 }, (_, i) => [i, String(i)]),
            ),
            f.formula.precision,
          ),
          (n) => (f.formula.precision = Number(n.value)),
        );
        grid.append(tip);
        verify();
      }
    }
    edit(
      "占用宽度",
      select({ 33: "三分之一", 50: "半行", 100: "整行" }, String(f.width)),
      (n) => (f.width = Number(n.value)),
      "",
      true,
    );
    if (f.kind !== "q" && !f.branches && !f.radio && !f.link) {
      edit(
        "重复方式",
        select({ f: "单个字段", t: "表格行", r: "循环段落" }, f.kind),
        (n) => {
          f.kind = n.value;
          f.group =
            f.kind === "f" ? "" : f.kind === "t" ? "商品明细" : "交付计划";
        },
        "",
        true,
      );
      if (f.group) edit("同组名称", input(f.group), (n) => (f.group = n.value));
    }
    if (f.source.kind === "database")
      edit(
        "绑定路径 · 试填时手动输入",
        input(f.source.key),
        (n) => (f.source.key = n.value),
        "full",
      );
    if (f.branches) {
      grid.append(
        el("div", "判断分支按原文顺序排列。可修改显示名称。", "hint"),
      );
      if (f.type === "select")
        f.options.forEach((v, i) =>
          edit(
            "分支 " + (i + 1),
            input(v),
            (n) => (f.options[i] = n.value.trim()),
            "full",
          ),
        );
    } else if (f.type === "select" && !f.radio)
      edit(
        "选项 · 用 | 分隔",
        input(f.options.join("|")),
        (n) =>
          (f.options = n.value
            .split("|")
            .map((v) => v.trim())
            .filter(Boolean)),
        "full",
      );
    if (f.kind !== "q" && !f.branches && !f.radio && !f.link) {
      const check = input("", "checkbox");
      check.checked = f.required;
      edit("必填", check, (n) => (f.required = n.checked), "full");
    }
    const actions = el("div", null, "line full"),
      up = btn("↑", () => reorder(i, -1)),
      down = btn("↓", () => reorder(i, 1));
    up.disabled = !i;
    down.disabled = i === fields.length - 1;
    actions.append(up, down);
    if (f.kind === "f" && !f.branches)
      actions.append(btn("追加绑定", () => action("bind", { id: f.id })));
    if (!f.branches && !f.radio)
      actions.append(
        btn("解除绑定", () => {
          if (confirm("解除该字段的所有绑定并保留文字？"))
            action("remove", { id: f.id });
        }),
      );
    grid.append(actions, el("div", "ID · " + f.id, "hint"));
    card.append(head, grid);
    list.append(card);
  });
}
function values() {
  return Object.fromEntries(
    Object.entries(readers).map(([id, get]) => [id, get()]),
  );
}
function drawTrial() {
  readers = {};
  const root = $("values");
  root.replaceChildren();
  const totals = new Map();
  const groups = new Set(),
    evaluate = window.contractRules.prepare(fields);
  let recalc = () => {};
  function control(f, container, old) {
    if (f.radio) {
      const box = el("fieldset", null, "full radioGroup");
      box.dataset.field = f.id;
      box.append(el("legend", f.name));
      const radios = f.options.map((v) => {
        const n = input(v, "radio");
        n.name = f.id;
        n.checked = old === v;
        n.required = true;
        box.append(label(v, n));
        return n;
      });
      container.append(box);
      return () => radios.find((n) => n.checked)?.value || "";
    }
    const binary = ["toggle", "checkbox"].includes(f.type);
    const n =
      f.type === "select"
        ? select(
            {
              "": "请选择",
              ...Object.fromEntries(f.options.map((v) => [v, v])),
            },
            old || "",
          )
        : input("", binary ? "checkbox" : f.type);
    if (binary) {
      n.checked = old === true;
      n.required = f.type === "checkbox" && f.required;
    } else {
      n.value = old || "";
      n.required = f.required;
      if (f.type === "number") n.step = "any";
    }
    const l = label(
      (f.branches ? "判断 · " : "") + f.name + (f.required ? " *" : ""),
      n,
      f.width === 100 ? "full" : f.width === 33 ? "third" : "",
    );
    container.append(l);
    n.dataset.field = f.id;
    if (f.formula || f.rules || f.link) {
      n.readOnly = true;
      n.disabled = !!f.rules;
      n.title = f.link
        ? "关联数据"
        : f.formula
          ? window.contractRules.display(f, fields)
          : "按关联控件自动判断";
      l.classList.add("computed");
    }
    return () => (binary ? n.checked : n.value.trim());
  }
  for (const f of fields) {
    if (!f.group) {
      readers[f.id] = control(f, root, cache[f.id]);
      continue;
    }
    if (groups.has(f.group)) continue;
    groups.add(f.group);
    const cols = fields.filter((c) => c.group === f.group);
    const box = el("div", null, "group"),
      header = el("div", null, "line"),
      rows = [];
    const tabular = f.kind === "t";
    const table = el("table"),
      body = el("tbody"),
      scroll = el("div", null, "sheet");
    if (tabular) {
      const tr = el("tr");
      for (const col of cols) tr.append(el("th", col.name));
      tr.append(el("th", "操作"));
      table.createTHead().append(tr);
      table.append(body);
      scroll.append(table);
    }
    function append(i) {
      if (rows.length >= 100) return;
      const row = tabular ? el("tr") : el("div", null, "subgrid"),
        get = {};
      for (const c of cols) {
        const parent = tabular ? el("td") : row;
        if (tabular) row.append(parent);
        get[c.id] = control(c, parent, cache[c.id]?.[i]);
        if (tabular)
          parent
            .querySelector("input,select")
            ?.setAttribute("aria-label", c.name);
      }
      const item = { row, get };
      rows.push(item);
      const remove = btn(
        tabular ? "删除" : "移除本行",
        () => {
          if (rows.length > 1) {
            rows.splice(rows.indexOf(item), 1);
            row.remove();
            recalc();
          }
        },
        "full",
      );
      if (tabular) {
        row.insertCell().append(remove);
        body.append(row);
      } else {
        row.append(remove);
        box.append(row);
      }
      recalc();
      if (i < 0) row.querySelector("input,select")?.focus();
    }
    header.append(
      el("b", f.group),
      btn("＋ 添加一行", () => append(-1)),
    );
    box.append(header);
    if (tabular) {
      const expand = btn("展开表格", async () => {
        const open = !box.classList.contains("wideGrid");
        await run("wide", { open });
        box.classList.toggle("wideGrid", open);
        expand.textContent = open ? "收起表格" : "展开表格";
        if (open) expand.focus();
      });
      header.insertBefore(expand, header.lastChild);
      box.append(scroll);
      for (const target of fields.filter(
        (a) =>
          !a.group &&
          a.formula &&
          Object.values(a.formula.refs).some((ref) =>
            cols.some((c) => c.id === ref),
          ),
      )) {
        const out = el("output");
        const line = el("div", null, "line tableTotal");
        line.append(el("span", target.name), out);
        box.append(line);
        totals.set(out, target.id);
      }
      expand.addEventListener("keydown", (e) => {
        if (e.key === "Escape" && box.classList.contains("wideGrid"))
          expand.click();
      });
      box.addEventListener("keydown", (e) => {
        if (
          e.target !== expand &&
          e.key === "Escape" &&
          box.classList.contains("wideGrid")
        )
          expand.click();
      });
    }
    root.append(box);
    for (let i = 0; i < (cache[f.id]?.length || 1); i++) append(i);
    for (const c of cols) readers[c.id] = () => rows.map((a) => a.get[c.id]());
  }
  const lookup = new Map(fields.map((f) => [f.id, f]));
  recalc = () => {
    try {
      const { data, hidden, error } = evaluate(values(), true);
      for (const [out, id] of totals) out.textContent = data[id] || "—";
      const indices = new Map();
      for (const n of root.querySelectorAll("[data-field]")) {
        const id = n.dataset.field,
          f = lookup.get(id),
          idx = indices.get(id) || 0;
        indices.set(id, idx + 1);
        const l = n.closest("label,.radioGroup");
        l.hidden = hidden.has(id);
        n.disabled = l.hidden || !!f.rules;
        if (f.rules || f.formula || f.link) {
          const v = f.group ? data[id]?.[idx] : data[id];
          if (n.type === "checkbox") n.checked = v === true;
          else n.value = v ?? "";
        }
      }
      for (const group of root.querySelectorAll(".group"))
        group.hidden = !group.querySelector("label:not([hidden])");
      $("test").disabled = !!error;
      msg(error || "");
    } catch (e) {
      $("test").disabled = true;
      error(e);
    }
  };
  root.oninput = root.onchange = recalc;
  root.onchange();
}
function tab(t) {
  if (trial) cache = values();
  trial = t;
  $("ai").hidden = t;
  $("form").hidden = !t;
  $("setup").hidden = $("list").hidden = t;
  $("design").classList.toggle("active", !t);
  $("trial").classList.toggle("active", t);
  if (t) drawTrial();
  else msg("");
}
$("design").onclick = () => tab(false);
$("trial").onclick = () =>
  work(async () => {
    fields = await run("validate");
    render();
    tab(true);
  });
$("add").onclick = () => action("bind", { name: $("name").value });
$("sync").onclick = () => action("sync");
$("form").onsubmit = (e) => {
  e.preventDefault();
  work(async () => {
    if (await run("test", { values: values() })) msg("测试文件已生成");
  });
};
run("get")
  .then((data) => {
    fields = data.fields;
    msg(data.report);
    render();
  })
  .catch(error);

function setupAssistant() {
  let token,
    version = 0,
    settings = {};
  const showScope = () => {
    const provider = $("provider").selectedOptions[0].textContent;
    $("scope").textContent =
      "发送提示、组件结构" +
      ($("selection").checked ? "和选中文字" : "") +
      "至 " +
      provider;
  };
  const configure = () => {
    $("model").value =
      settings.provider === $("provider").value ? settings.model : "";
    $("key").value = "";
    $("key").placeholder =
      settings.provider === $("provider").value && settings.hasKey
        ? "已配置，输入可更换密钥"
        : "API Key（留空使用已有配置）";
    showScope();
  };
  run("ai-settings")
    .then((s) => {
      settings = s;
      $("provider").value = s.provider;
      configure();
    })
    .catch(error);
  $("selection").onchange = showScope;
  $("provider").onchange = configure;
  $("config").onclick = () => {
    $("settings").hidden = !$("settings").hidden;
    $("config").setAttribute("aria-expanded", String(!$("settings").hidden));
  };
  function review(on) {
    $("draft").hidden = $("config").hidden = on;
    $("settings").hidden = true;
    $("config").setAttribute("aria-expanded", "false");
    $("review").hidden = !on;
    $("changes").textContent = on ? "正在生成修改预览…" : "";
    $("apply").hidden = true;
    token = null;
  }
  $("discard").onclick = () => {
    version++;
    review(false);
    run("ai-cancel").catch(error);
  };
  $("ask").onclick = async () => {
    const id = ++version;
    const data = {
      prompt: $("prompt").value,
      model: $("model").value.trim(),
      provider: $("provider").value,
      key: $("key").value.trim(),
      selection: $("selection").checked,
    };
    if (!data.prompt.trim()) return $("prompt").focus();
    $("key").value = "";
    msg("");
    review(true);
    try {
      await pending;
      if (id !== version) return;
      const result = await run("ai-propose", data);
      if (id !== version) return;
      token = result.token;
      $("changes").textContent = result.lines.join("\n");
      $("changes").scrollTop = 0;
      $("apply").hidden = false;
    } catch (e) {
      if (id === version) {
        review(false);
        error(e);
      }
    } finally {
      if (id === version)
        run("ai-settings")
          .then((s) => {
            settings = s;
            configure();
          })
          .catch(error);
    }
  };
  $("apply").onclick = async () => {
    if (!token) return;
    $("discard").disabled = $("apply").disabled = true;
    $("setup").inert = $("list").inert = $("trial").disabled = true;
    try {
      await pending;
      const before = fields.length;
      fields = await run("ai-apply", { token });
      render();
      if (fields.length > before) $("list").scrollTop = $("list").scrollHeight;
      $("prompt").value = "";
      $("selection").checked = false;
      showScope();
      msg("修改已应用，可试填数据或保存模板");
    } catch (e) {
      error(e);
    } finally {
      $("setup").inert = $("list").inert = $("trial").disabled = false;
      $("discard").disabled = $("apply").disabled = false;
      review(false);
    }
  };
  $("prompt").onkeydown = (e) => {
    if (!e.isComposing && (e.metaKey || e.ctrlKey) && e.key === "Enter") {
      e.preventDefault();
      $("ask").click();
    }
  };
}
setupAssistant();
function reveal(id) {
  const i = fields.findIndex((f) => f.id === id);
  if (i < 0) return;
  const card = trial
    ? [...$("values").querySelectorAll("[data-field]")]
        .find((n) => n.dataset.field === id)
        ?.closest("label,.radioGroup")
    : $("list").children[i];
  if (!card) return;
  if (!trial) {
    expanded.add(id);
    card.open = true;
    // Keep typing and selection in Word while highlighting its matching card.
  }
  document
    .querySelectorAll(".target")
    .forEach((n) => n.classList.remove("target"));
  card.classList.add("target");
  requestAnimationFrame(() =>
    card.scrollIntoView({
      block: trial ? "center" : "start",
      behavior: matchMedia("(prefers-reduced-motion: reduce)").matches
        ? "instant"
        : "smooth",
    }),
  );
}
window.project.focus(reveal);
function customControls() {
  let radio = false;
  function options(id, items) {
    $(id).replaceChildren(
      ...items.map(([value, label]) => new Option(label, value)),
    );
  }
  function source() {
    return fields.find((f) => f.id === $("linkSource").value);
  }
  function precision() {
    $("placesLabel").hidden = !["percent", "money", "number"].includes(
      $("format").value,
    );
  }
  function link() {
    const f = source();
    $("kindLabel").hidden = !!f;
    $("formatLabel").hidden = !f;
    options("format", Object.entries(contractRules.formats(f?.type)));
    precision();
  }
  function key() {
    const f = fields.find((f) => f.id === $("choiceKey").value);
    $("customNameLabel").hidden = radio && !!f;
    $("existing").hidden = !f?.options.length;
    options("choices", [
      ["", "输入新选项"],
      ...(f?.options || []).map((v) => [v, v]),
    ]);
    $("choiceValue").value = "";
  }
  let tableMode = false;
  function addColumn(role, name, header) {
    const tr = $("columns").insertRow();
    tr.dataset.role = role;
    const title = input(header),
      field = input(name);
    field.maxLength = title.maxLength = 40;
    field.setAttribute("aria-label", "字段名称");
    title.setAttribute("aria-label", "表头文字");
    tr.insertCell().append(title);
    tr.insertCell().append(field);
    const labels = {
      name: "产品名称",
      price: "单价",
      qty: "数量或重量",
      amount: "总价 · 自动计算",
    };
    if (labels[role]) tr.insertCell().textContent = labels[role];
    else tr.insertCell().append(select({ text: "文本", number: "数字" }, role));
    const cell = tr.insertCell();
    cell.append(
      btn("↑", () => {
        if (tr.previousElementSibling)
          $("columns").insertBefore(tr, tr.previousElementSibling);
      }),
      btn("↓", () => {
        if (tr.nextElementSibling)
          $("columns").insertBefore(tr.nextElementSibling, tr);
      }),
    );
    if (!labels[role]) cell.append(btn("移除", () => tr.remove()));
  }
  $("addColumn").onclick = () => {
    if ($("columns").rows.length < 10) addColumn("text", "", "");
  };
  function product() {
    return {
      group: $("tableName").value.trim(),
      summary: $("totalName").value.trim(),
      columns: [...$("columns").rows].map((tr) => ({
        role: tr.querySelector("select")?.value || tr.dataset.role,
        header: tr.cells[0].firstChild.value.trim(),
        name: tr.cells[1].firstChild.value.trim(),
      })),
    };
  }
  $("custom").onclose = () => run("wide", { open: false }).catch(error);
  $("asProduct").onclick = () => mode(false, true);
  function mode(value, isTable = false) {
    tableMode = isTable;
    $("product").hidden = !tableMode;
    $("asProduct").classList.toggle("active", tableMode);
    radio = value;
    $("asContent").classList.toggle("active", !radio && !tableMode);
    $("asRadio").classList.toggle("active", radio);
    $("choice").hidden = !radio;
    $("contentSettings").hidden = radio || tableMode;
    $("help").textContent = radio
      ? "在选区两端插入同色标记。重复使用同一 Key 添加其他选项，试填时只保留选中的内容。"
      : "选中文字将绑定为控件。未选择文字时，在 Word 光标处插入。关联数据会随原字段自动更新。";
    $("customError").textContent = "";
    key();
    link();
    if (tableMode) {
      $("customNameLabel").hidden = true;
      $("help").textContent =
        "在文末插入产品表格。总价按单价 × 数量计算，底行汇总全部产品。可在组件配置中继续修改公式。";
    }
    $("create").textContent = tableMode ? "插入产品表格" : "添加";
  }
  $("addCustom").onclick = () => {
    $("newControl").reset();
    $("columns").replaceChildren();
    for (const col of [
      ["name", "产品名称", "产品名称"],
      ["price", "单价", "单价(元/吨)"],
      ["qty", "数量", "重量(吨)"],
      ["amount", "总价", "总价(元)"],
      ["text", "备注", "备注"],
    ])
      addColumn(...col);
    run("wide", { open: true }).catch(error);
    options("choiceKey", [
      ["", "＋ 新建单选框"],
      ...fields
        .filter((f) => !f.group && f.type === "select" && !f.branches)
        .map((f) => [f.id, f.name]),
    ]);
    options("linkSource", [
      ["", "独立输入"],
      ...fields.filter((f) => !f.group).map((f) => [f.id, f.name]),
    ]);
    mode(false);
    $("custom").showModal();
  };
  $("choices").onchange = () => {
    $("choiceValue").value = $("choices").value;
  };
  $("choiceValue").oninput = () => {
    $("choices").value = $("choiceValue").value;
  };
  $("choiceKey").onchange = key;

  $("linkSource").onchange = link;
  $("format").onchange = precision;
  $("asContent").onclick = () => mode(false);
  $("asRadio").onclick = () => mode(true);
  $("closeCustom").onclick = () => $("custom").close();
  $("newControl").onsubmit = async (e) => {
    e.preventDefault();
    $("create").disabled = true;
    try {
      await pending;
      const f = source();
      const data = radio
        ? {
            mode: "radio",
            key: $("choiceKey").value,
            value: $("choiceValue").value,
          }
        : {
            mode: "content",
            type: f ? "text" : $("kind").value,
            link: f && {
              field: f.id,
              format: $("format").value,
              precision: Number($("places").value),
            },
          };
      data.name =
        $("customName").value.trim() ||
        (!radio && f
          ? f.name + " · " + $("format").selectedOptions[0].textContent
          : "");
      const result = tableMode
        ? await run("product", product())
        : await run("custom", data);
      fields = result.fields;
      $("custom").close();
      render();
      reveal(result.id);
      msg(
        tableMode
          ? "产品表格已添加，可试填多行产品数据"
          : radio
            ? "已包围选区，可继续为同一组件添加其他选项"
            : "内容控件已添加",
      );
    } catch (e) {
      $("customError").textContent = e.message.split("Error: ").pop();
    } finally {
      $("create").disabled = false;
    }
  };
}
customControls();
