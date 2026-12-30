(() => {
  const dark = matchMedia("(prefers-color-scheme: dark)");
  const theme = () => (dark.matches ? "theme-night" : "theme-white");
  localStorage.setItem("ui-theme-id", theme());
  // Mark only new-feature tours as dismissed before the editor starts.
  // Leave synchronization, connection, save and validation warnings enabled.
  const tours = {
    cellFormat: "sse-help-tip-cellFormat",
    solver: "sse-help-tip-solver",
    tableTab: "sse-help-tip-table-tab",
    commentFilter: "help-tip-comment-filter",
    chartElements: "help-tip-chart-elements",
    multipageViewStatusbar: "de-help-tip-multipage-view-statusbar",
    multipageViewToolbar: "de-help-tip-multipage-view-toolbar",
    headerFooterTab: "de-help-tip-header-footer-tab",
    signature: "de-help-tip-signature",
    masterTab: "pe-help-tip-master-tab",
    gifPlayback: "pe-help-tip-gif-payback",
    annotRect: "pdfe-help-tip-annot-rect",
    redactTab: "help-tip-redact-tab",
    createLink: "pdfe-help-tip-create-link"
  };
  for (const key of Object.values(tours)) localStorage.setItem(key, "1");
  const icons = {
    save: "M4 3h13l4 4v14H3V3h1 M8 3v6h8V3 M7 21v-8h10v8",
    print: "M6 9V3h12v6 M6 17H3V9h18v8h-3 M6 14h12v7H6z M17 11.5h1",
    undo: "M9 4 3 10l6 6 M3 10h11a7 7 0 0 1 7 7v2",
    redo: "M15 4l6 6-6 6 M21 10H10a7 7 0 0 0-7 7v2",
    search: "M17 10a7 7 0 1 1-14 0 7 7 0 1 1 14 0 M15 15l6 6",
    panel: "M4 3h16q1 0 1 1v16q0 1-1 1H4q-1 0-1-1V4q0-1 1-1 M14 3v18",
  };
  window.installTitlebar = (name) => {
    const w = frames.frameEditor,
      D = w.document;
    const tips = w.Common.UI.TooltipManager;
    for (const [step,key] of Object.entries(tours)) {
      w.Common.localStorage.setItem(key, 1);
      tips?.closeTip(step, false, true);
      tips?.removeTip(step);
    }
    const css = D.createElement("style");
    css.textContent = "#app-title,#slot-btn-search{display:none!important}";
    // The native title bar replaces #app-title. The engine still includes
    // its height in the inline offset it assigns to the File panel.
    const tabs = D.querySelector("#toolbar .box-tabs");
    const fileMenu = D.getElementById("file-menu-panel");
    if (tabs && fileMenu) {
      css.textContent += `
        #file-menu-panel { top: var(--sp-tabs-end) !important; }
        @media (prefers-reduced-motion: no-preference) {
          #file-menu-panel .panel-menu > .fm-btn { animation: sp-file-enter 165ms cubic-bezier(.2,.75,.25,1); }
          @keyframes sp-file-enter {
            from { opacity: .84; transform: translateX(-5px); }
          }
        }`;
      const alignMenu = () => {
        if (tabs.offsetHeight)
          fileMenu.style.setProperty("--sp-tabs-end", tabs.offsetTop + tabs.offsetHeight + "px");
      };
      alignMenu();
      new w.ResizeObserver(alignMenu).observe(tabs);
    }
    D.head.append(css);
    function sync() {
      w.Common.UI.Themes.setTheme(theme());
      w.dispatchEvent(new w.Event("resize"));
    }
    sync();
    dark.addEventListener("change", sync);
    const bar = document.createElement("div");
    bar.id = "sp-bar";
    if (windowControls.mac) bar.className = "mac";
    bar.innerHTML = '<nav></nav><strong></strong><div id="sp-actions"></div>';
    const nav = bar.firstChild,
      title = bar.querySelector("strong"),
      actions = bar.lastChild;
    title.textContent = name;
    title.title = name;
    const status = document.createElement("output");
    let timer;
    function message(text) {
      clearTimeout(timer);
      status.textContent = text;
      timer = setTimeout(() => (status.textContent = ""), 2800);
    }
    function add(id, label, key, run) {
      const b = document.createElement("button");
      b.id = "sp-" + id;
      b.title = label + "  " + (windowControls.mac ? "⌘" : "Ctrl+") + key;
      b.setAttribute("aria-label", label);
      b.innerHTML =
        '<svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.65" stroke-linejoin="round" stroke-linecap="round"><path d="' +
        icons[id] +
        '"/></svg>';
      b.onmousedown = (e) => e.preventDefault();
      b.onclick = async () => {
        try {
          await run();
        } catch (err) {
          message(label + "失败");
          console.error(err);
        }
      };
      (["panel", "search"].includes(id) ? actions : nav).append(b);
      return b;
    }
    const save = add("save", "保存", "S", async () => {
      save.disabled = true;
      try {
        await window.sparrowSave();
        message("已保存");
      } finally {
        save.disabled = false;
      }
    });
    const print = add("print", "打印", "P", async () => {
      print.disabled = true;
      try {
        await window.AscDesktopEditor.Print();
      } finally {
        print.disabled = false;
      }
    });
    for (const id of ["undo", "redo"]) {
      const original = () => D.querySelector("#slot-btn-dt-" + id + " button");
      const b = add(
        id,
        id === "undo" ? "撤销" : "重做",
        id === "undo" ? "Z" : "⇧Z",
        () => original()?.click(),
      );
      function refresh() {
        const o = original();
        b.disabled = !o || o.disabled || o.classList.contains("disabled");
      }
      refresh();
      new MutationObserver(refresh).observe(D.getElementById("app-title"), {
        attributes: true,
        attributeFilter: ["class", "disabled"],
        childList: true,
        subtree: true,
      });
    }
    nav.append(status);
    const find = () => D.querySelector("#slot-btn-search button");
    const search = add("search", "搜索文档", "F", () => find()?.click());
    function updateSearch() {
      const b = find();
      search.disabled = !b || b.disabled || b.classList.contains("disabled");
      search.setAttribute(
        "aria-pressed",
        String(!!b?.classList.contains("active")),
      );
    }
    updateSearch();
    new MutationObserver(updateSearch).observe(D.querySelector("#toolbar"), {
      subtree: true,
      childList: true,
      attributes: true,
      attributeFilter: ["class", "disabled"],
    });
    const panel = add("panel", "AI 助手", "⇧A", () => windowControls.toggle());
    panel.append("AI 助手");
    panel.hidden = true;
    let current = 0,
      sequence = 0;
    window.setPanelWidth = async (width, animate = false) => {
      const version = ++sequence;
      const start = current;
      const duration = width > start ? 230 : 180;

      panel.hidden = false;
      panel.setAttribute("aria-pressed", String(!!width));
      function apply(px) {
        current = px;
        document.documentElement.style.setProperty("--panel", px + "px");
        windowControls.placePanel(px);
      }
      if (
        !animate ||
        matchMedia("(prefers-reduced-motion: reduce)").matches ||
        document.hidden ||
        start === width
      ) {
        apply(width);
        return;
      }
      const began = performance.now();
      while (version === sequence) {
        await new Promise(requestAnimationFrame);
        if (version !== sequence) return;
        const t = Math.min(1, (performance.now() - began) / duration);
        // Keep Office and the fixed-width assistant aligned even on a direction change.
        const next = Math.round(start + (width - start) * (1 - (1 - t) ** 3));
        if (next !== current) apply(next);
        if (t === 1) break;
      }
    };
    document.body.append(bar);
  };
})();
