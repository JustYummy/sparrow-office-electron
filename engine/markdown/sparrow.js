(() => {
  const $ = (id) => document.getElementById(id),
    source = $("source"),
    preview = $("preview"),
    invoke = window.__TAURI__.core.invoke;
  const md = window
    .markdownit({ html: false })
    .use(window.markdownitFootnote)
    .use(window.markdownitTaskLists);
  let saved = "",
    revision = 0,
    checkpoint = 0,
    timer,
    pending;
  function render() {
    clearTimeout(timer);
    const clean = DOMPurify.sanitize(md.render(source.value), {
      USE_PROFILES: { html: true },
      FORBID_TAGS: ["form", "style", "iframe", "video", "audio"],
      FORBID_ATTR: ["style", "id", "name", "srcset", "href"],
      RETURN_DOM_FRAGMENT: true,
    });
    preview.replaceChildren(clean);
  }
  function report() {
    const modified = source.value !== saved;
    $("state").textContent = modified ? "未保存" : "已保存";
    $("count").textContent = source.value.length + " 字符";
    return invoke("set_document_modified", { modified });
  }
  function mode(value) {
    source.hidden = value === "read";
    preview.hidden = value === "write";
    for (const b of document.querySelectorAll("[data-mode]"))
      b.setAttribute("aria-pressed", String(b.dataset.mode === value));
    if (!preview.hidden) render();
    if (!source.hidden) source.focus();
  }
  for (const b of document.querySelectorAll("[data-mode]"))
    b.onclick = () => mode(b.dataset.mode);
  source.oninput = () => {
    revision++;
    void report();
    clearTimeout(timer);
    if (!preview.hidden) timer = setTimeout(render, 140);
  };
  source.onscroll = () => {
    if (!preview.hidden)
      preview.scrollTop =
        (source.scrollTop /
          Math.max(1, source.scrollHeight - source.clientHeight)) *
        (preview.scrollHeight - preview.clientHeight);
  };
  window.loadMarkdown = (name, text) => {
    document.title = $("name").textContent = name;
    source.value = text;
    saved = source.value;
    mode("both");
    return report();
  };
  window.markdownState = {
    async snapshot() {
      await pending;
      checkpoint = revision;
      return source.value !== saved;
    },
    valid: (discard) =>
      !pending &&
      checkpoint === revision &&
      (discard || source.value === saved),
  };
  window.sparrowSave = async () => {
    if (pending) await pending;
    if (source.value === saved) return;
    const text = source.value;
    pending = (async () => {
      await invoke("save_markdown", { text });
      saved = text;
      await report();
    })();
    try {
      await pending;
    } finally {
      pending = undefined;
    }
  };
  $("sp-save").onclick = async () => {
    try {
      await window.sparrowSave();
    } catch (e) {
      $("state").textContent = e.message;
    }
  };
  $("sp-print").onclick = () => {
    render();
    return invoke("print_markdown");
  };
})();
