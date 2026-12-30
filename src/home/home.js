const $ = (id) => document.getElementById(id);
const api = window.workspace;
const pages = {
  home: "工作台",
  search: "搜索文件",
  favorites: "星标文件",
  recent: "最近打开",
};
const history = ["home"];
let index = 0,
  state,
  timer;
const page = () => history[index];
function notify(text) {
  clearTimeout(timer);
  $("notice").textContent = text;
  $("notice").hidden = !text;
  if (text && text !== "正在打开文件…")
    timer = setTimeout(() => {
      $("notice").hidden = true;
    }, 5000);
}
function renderEntries() {
  const rows = state.entries;
  const query = $("query").value.trim().toLowerCase();
  function show(target, list, compact) {
    target.replaceChildren();
    if (!list.length) {
      const empty = document.createElement("div");
      empty.className = "empty";
      empty.textContent = compact
        ? "还没有打开过文件"
        : query
          ? "没有匹配的文件"
          : page() === "favorites"
            ? "点击文件旁的星标，将它固定在这里。"
            : "打开过的文件会显示在这里。";
      target.append(empty);
    }
    for (const item of list) {
      const parts = item.path.split("/"),
        name = parts.pop(),
        type = name.split(".").pop().toLowerCase();
      const row = document.createElement("div");
      row.className = "entry";
      const open = document.createElement("button");
      open.title = item.path;
      const icon = document.createElement("i");
      icon.className = type;
      icon.textContent = {
        docx: "W",
        xlsx: "X",
        pptx: "P",
        md: "M",
        markdown: "M",
        pdf: "P",
      }[type];
      const span = document.createElement("span");
      span.textContent = name;
      if (!compact) {
        const path = document.createElement("small");
        path.textContent = parts.join("/") || "/";
        span.append(path);
      }
      open.append(icon, span);
      const supported = state.extensions.includes(type);
      open.disabled = state.opening || !supported;
      if (!supported) {
        open.title = "不支持此文件类型";
        icon.textContent = "–";
        open.classList.add("unsupported");
      }
      open.onclick = () => openDocument(undefined, undefined, item.path);
      row.append(open);
      if (!compact) {
        const time = document.createElement("time");
        time.textContent = item.active
          ? "已打开"
          : new Date(item.time).toLocaleDateString("zh-CN");
        row.append(time);
      }
      const button = (action, symbol, title) => {
        const b = document.createElement("button");
        b.innerHTML = '<svg><use href="#' + symbol + '"/></svg>';
        b.title = title;
        b.setAttribute("aria-label", title);
        b.onclick = () => api.run(action, { path: item.path });
        row.append(b);
        return b;
      };
      button(
        "star",
        "star",
        item.star ? "取消星标" : "添加星标",
      ).classList.toggle("starred", item.star);
      if (!compact) button("remove", "close", "从记录中移除");
      target.append(row);
    }
  }
  show($("recent"), rows, true);
  show(
    $("entries"),
    rows.filter(
      (row) =>
        (page() !== "favorites" || row.star) &&
        row.path.toLowerCase().includes(query),
    ),
    false,
  );
}
function render(next = state) {
  if (!next) return;
  const prior = state;
  state = next;
  if (state.opening && !prior?.opening) notify("正在打开文件…");
  if (
    !state.opening &&
    prior?.opening &&
    $("notice").textContent === "正在打开文件…"
  )
    notify("");
  const sidebar = $("workspace-sidebar");
  const toggle = $("collapse");
  if (state.collapsed && sidebar.contains(document.activeElement))
    toggle.focus({ preventScroll: true });
  sidebar.inert = !!state.collapsed;
  toggle.setAttribute("aria-expanded", String(!state.collapsed));
  toggle.setAttribute("aria-label", state.collapsed ? "展开侧栏" : "收起侧栏");
  document.body.classList.toggle("collapsed", state.collapsed);
  if (!prior) {
    // Apply the persisted layout before enabling motion on user input.
    requestAnimationFrame(() => requestAnimationFrame(() =>
      document.body.classList.add("drawer-ready")
    ));
  }
  $("title").textContent = $("heading").textContent = pages[page()];
  $("theme").value = state.theme;
  $("home").hidden = page() !== "home";
  $("library").hidden = page() === "home";
  $("back").disabled = index === 0;
  $("forward").disabled = index === history.length - 1;
  document
    .querySelectorAll("[data-page]")
    .forEach((b) => b.classList.toggle("active", b.dataset.page === page()));
  document
    .querySelectorAll("[data-open]")
    .forEach((b) => (b.disabled = state.opening));
  $("draft").disabled = state.opening;
  renderEntries();
}
function navigate(target) {
  if (target && target !== page()) {
    history.splice(++index, Infinity, target);
  }
  $("query").value = "";
  render();
  if (page() === "search") $("query").focus();
}
async function openDocument(type, file, recent) {
  const draft = page() === "home" ? $("draft").value : "";
  const ok = recent
    ? await api.run("recent", { path: recent, draft })
    : file
      ? await api.drop(file, draft)
      : await api.run("choose", { type, draft });
  if (ok && draft) {
    $("draft").value = "";
    $("draft").dispatchEvent(new Event("input"));
  }
}
$("draft").oninput = () => {
  $("hint").textContent = $("draft").value.trim()
    ? "会带入 AI 助手，等待你发送"
    : "也可将文件拖到这里";
};
$("draft").onkeydown = (e) => {
  if (e.metaKey && e.key === "Enter") openDocument();
};
$("back").onclick = () => {
  index--;
  navigate();
};
$("forward").onclick = () => {
  index++;
  navigate();
};
$("query").oninput = renderEntries;
$("theme").onchange = () => api.run("theme", { theme: $("theme").value });
$("collapse").onclick = () => api.run("collapse");
$("settings").onclick = () => document.querySelector("dialog").showModal();
$("closeSettings").onclick = () => document.querySelector("dialog").close();
$("clear").onclick = () => {
  api.run("clear");
  document.querySelector("dialog").close();
};
$("about").onclick = () => api.run("about");
document
  .querySelectorAll("[data-open]")
  .forEach((b) => (b.onclick = () => openDocument(b.dataset.open)));
document
  .querySelectorAll("[data-page]")
  .forEach((b) => (b.onclick = () => navigate(b.dataset.page)));
window.ondragover = (e) => {
  e.preventDefault();
  if (e.dataTransfer.types.includes("Files")) $("drop").hidden = false;
};
window.ondragleave = (e) => {
  if (!e.relatedTarget) $("drop").hidden = true;
};
window.ondrop = (e) => {
  e.preventDefault();
  $("drop").hidden = true;
  const files = e.dataTransfer.files;
  if (files.length !== 1) return notify("请一次拖入一个文件。");
  openDocument(null, files[0]);
};
api.events(render, notify, (cmd) => {
  if (cmd === "open") openDocument();
  else if (cmd === "search") navigate("search");
  else $(cmd)?.click();
});
api.run("get").then(render);
