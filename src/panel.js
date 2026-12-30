const el = (id) => document.getElementById(id);
const call = async (method, args = {}) => {
  const r = await window.assistant.call(method, args);
  if (r.error) throw Error(r.error);
  return r.data;
};
const note = (text) => (el("notice").textContent = text);
let busy = false,
  waiting = false,
  proposal = null,
  kind;
function lock(on, abortable = false) {
  busy = on;
  waiting = abortable;
  for (const id of [
    "provider",
    "scope",
    "remember",
    "key",
    "modelId",
    "settings",
    "config",
    "forget",
    "check",
    "clear",
    "prompt",
  ])
    el(id).disabled = on;
  el("send").disabled = on && !abortable;
  el("send").textContent = abortable ? "停止" : "发送 ↑";
}
function report(e) {
  const messages = {
    SELECT_TEXT: "请先选中要处理的文字。",
    SELECT_SLIDE_TEXT: "请在单个文本框里选中文字。",
    SELECT_ONE_CELL_RANGE: "请结束单元格编辑，再选择一个矩形区域。",
    RANGE_LIMIT_1000: "请将选区缩小到 1000 格以内。",
    MERGED_CELLS_UNSUPPORTED: "暂不支持合并单元格。",
    STALE_SELECTION: "选区已变化，请重新生成建议。",
  };
  note(messages[e.message] || e.message);
}
const id = () => el("provider").value;
function add(parent, tag, text, cls = "") {
  const node = document.createElement(tag);
  node.className = cls;
  node.textContent = text;
  parent.append(node);
  return node;
}
async function refresh(selected = id()) {
  const result = await call("list");
  kind = result.kind;
  document.documentElement.dataset.kind = kind;
  el("provider").replaceChildren();
  for (const p of result.providers)
    el("provider").add(new Option(p.name, p.id));
  if (selected) el("provider").value = selected;
  const p = result.providers.find((x) => x.id === id());
  el("remember").checked = p.saved;
  if (p.locked) note("无法解密已存配置，请检查钥匙串或重新输入密钥。");
  el("modelId").value = p.model;
  el("modelId").placeholder =
    p.id === "doubao" ? "填写方舟模型 ID 或 ep-…" : "模型 ID";
  el("key").value = "";
  el("key").placeholder = p.configured ? "已配置，留空沿用" : "输入密钥";
  el("model").textContent = p.configured ? p.model : "待配置";
  document.querySelector("i").classList.toggle("on", p.configured);
  const full = el("scope").value === "document";
  el("privacy").textContent =
    (full ? "全文文字或表格数据" : "选区（含样式和公式）") +
    "、要求及近期对话将发给 " +
    p.name +
    "。";
  el("intro").querySelector("h2").textContent = full
    ? "想了解文档的哪些内容？"
    : "想怎么处理选区？";
  el("prompt").placeholder = full ? "询问整份文档…" : "输入选区处理要求…";
  el("hint").textContent = full
    ? "发送后可检索未保存的文档内容，支持追问。切换范围会清空对话。"
    : {
        word: "选中正文中的文字",
        excel: "选中一块连续的单元格区域",
        powerpoint: "在一个文本框内选中文字",
      }[kind] + "，再输入要求。修改会先展示给你确认。";
  el("examples").replaceChildren();
  for (const text of full
    ? ["概括全文要点", "提取重要数字和日期", "查找前后不一致的内容"]
    : kind === "excel"
      ? [
          "分析这组数据的趋势",
          "把选区中的数值保留两位小数",
          "加粗并设置为 16 磅",
        ]
      : ["总结选中内容", "精简文字，保持原意", "加粗并设置为 16 磅"]) {
    add(el("examples"), "button", text).onclick = () => {
      el("prompt").value = text;
      el("prompt").focus();
    };
  }
}
function drop() {
  proposal?.remove();
  proposal = null;
}
function scroll() {
  const main = document.querySelector("main");
  main.scrollTop = main.scrollHeight;
}
function preview(r) {
  const panel = (proposal = add(el("thread"), "div", "", "change"));
  const s = r.selection;
  add(
    panel,
    "b",
    s.kind === "excel"
      ? s.sheet + " · " + s.address
      : s.kind === "powerpoint"
        ? "第 " + s.slide + " 页"
        : "正文选区",
  );
  add(panel, "div", "原内容");
  const grid = (rows) => rows.map((row) => row.join("  |  ")).join("\n");
  add(panel, "pre", s.text ?? grid(s.values));
  if (r.edit.values && s.formulas.some((row) => row.some(Boolean)))
    add(panel, "p", "注意：写入将覆盖所选区域内的公式。");
  if (r.edit.text || r.edit.values) {
    add(panel, "div", "建议替换为");
    add(panel, "pre", r.edit.text ?? grid(r.edit.values));
  }
  if (r.edit.style)
    add(
      panel,
      "p",
      Object.entries(r.edit.style)
        .map(([k, v]) =>
          k === "fontSize"
            ? v + " 磅"
            : (v ? "开启" : "关闭") + (k === "bold" ? "粗体" : "斜体"),
        )
        .join(" · "),
    );
  const row = add(panel, "div", "", "actions");
  add(row, "button", "放弃").onclick = async () => {
    drop();
    await call("cancel");
    note("已放弃修改。");
  };
  add(row, "button", "应用修改", "primary").onclick = async () => {
    if (busy) return;
    lock(true);
    row.replaceChildren();
    try {
      await call("apply", { proposal: r.proposal });
      note("已应用。按 ⌘S 保存到文件。");
      add(panel, "small", "已应用");
    } catch (e) {
      report(e);
      add(panel, "small", "未全部完成，请检查文档。");
    } finally {
      proposal = null;
      lock(false);
      scroll();
    }
  };
}
el("settings").onclick = () => {
  el("options").hidden = !el("options").hidden;
  el("key").value = "";
};
el("hide").onclick = () => call("toggle");
function reset() {
  drop();
  el("thread").replaceChildren();
  el("intro").hidden = false;
  note("");
}
el("scope").onchange = async () => {
  reset();
  el("prompt").value = "";
  await call("clear");
  await refresh();
};
el("provider").onchange = async () => {
  reset();
  el("prompt").value = "";
  await call("clear");
  await refresh();
  note("");
  el("options").hidden = false;
};
el("clear").onclick = () => {
  drop();
  call("clear");
  el("thread").replaceChildren();
  el("intro").hidden = false;
  note("");
  el("prompt").value = "";
};
el("forget").onclick = async () => {
  await call("forget", { id: id() });
  await refresh();
  reset();
  note("已清除配置。环境变量如已设置仍会生效。");
};
async function config(test) {
  if (busy) return;
  lock(true);
  try {
    await call("configure", {
      id: id(),
      key: el("key").value,
      remember: el("remember").checked,
      model: el("modelId").value,
    });
    reset();
    await refresh();
    if (test) {
      note("正在测试连接…");
      await call("check", { id: id() });
      note("连接成功。");
    } else {
      el("options").hidden = true;
      note(el("remember").checked ? "已加密保存配置。" : "本次启动期间有效。");
    }
  } catch (e) {
    report(e);
  } finally {
    lock(false);
  }
}
el("config").onclick = () => config(false);
el("check").onclick = () => config(true);
el("prompt").onkeydown = (e) => {
  if (e.metaKey && e.key === "Enter" && !busy) el("send").click();
};
let streaming;
window.assistant.progress(({ delta, tool }) => {
  if (!waiting) return;
  if (delta) {
    if (!streaming) streaming = add(el("thread"), "div", "", "message");
    streaming.append(document.createTextNode(delta));
    scroll();
  }
  if (tool) {
    const label = {
      search_text: "检索全文",
      read_page: "读取分块",
      set_style: "准备样式",
      replace_text: "准备文字",
      set_values: "准备表格",
    }[tool];
    note(label + " · 正在继续处理…");
  }
});
el("send").onclick = async () => {
  if (waiting) {
    await call("cancel");
    return;
  }
  if (busy) return;
  if (!el("options").hidden) {
    note("请先完成设置。");
    return;
  }
  if (el("model").textContent === "待配置") {
    el("options").hidden = false;
    el("key").focus();
    return;
  }
  const prompt = el("prompt").value.trim();
  if (!prompt) return note("请输入要求。");
  drop();
  el("intro").hidden = true;
  lock(true, true);
  streaming = null;
  note("正在读取上下文…");
  add(el("thread"), "div", prompt, "user");
  scroll();
  try {
    const r = await call("ask", { id: id(), prompt, scope: el("scope").value });
    el("prompt").value = "";
    if (r.reply)
      (streaming ?? add(el("thread"), "div", "", "message")).textContent =
        r.reply;
    if (r.proposal) preview(r);
    note(r.proposal ? "确认前不会写入文档。" : "");
  } catch (e) {
    if (streaming) add(streaming, "small", " · 未完成");
    report(e);
  } finally {
    lock(false);
    scroll();
  }
};
refresh().catch(report);

// Workspace drafts stay local until the user explicitly presses Send.
window.receiveDraft = (text) => {
  if (busy || el("prompt").value.trim()) return false;
  el("prompt").value = text;
  return true;
};
