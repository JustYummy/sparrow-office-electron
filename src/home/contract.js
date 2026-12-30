(() => {
  const modal = $("contract"),
    form = $("contractForm"),
    fields = $("contractFields"),
    error = $("contractError");
  let controls = [];
  function showFields({ name, fields: list }) {
    $("contractName").textContent = name + "  ·  " + list.length + " 个字段";
    fields.replaceChildren();
    controls = list.map(({ name, old, type, count, options }, i) => {
      const row = document.createElement("div"),
        label = document.createElement("label");
      const input = document.createElement(
        type === "select" ? "select" : "input",
      );
      input.id = "contractValue" + i;
      label.htmlFor = input.id;
      const check = document.createElement("input");
      check.type = "checkbox";
      check.checked = true;
      if (old !== null) {
        check.setAttribute("aria-label", "替换" + name);
        check.onchange = () => {
          input.disabled = !check.checked;
        };
        row.append(check);
      }
      label.textContent = name + (count > 1 ? " · " + count + " 处" : "");
      if (type === "select") {
        input.add(new Option("请选择", ""));
        options.forEach((v) => input.add(new Option(v, v)));
      } else {
        input.type = type;
        input.maxLength = 2000;
        if (type === "number") input.step = "any";
        input.placeholder = "填写" + name;
        if (old !== null) {
          input.value = old;
          if (old && !input.value) {
            check.checked = false;
            input.disabled = true;
          }
        }
      }
      input.required = true;
      row.append(label, input);
      if (old !== null) {
        const note = document.createElement("small");
        note.textContent = "原文 · " + (old || "空白");
        row.append(note);
      }
      fields.append(row);
      return { input, check };
    });
    fields.scrollTop = 0;
    form.inert = false;
    if (!modal.open) modal.showModal();
    controls[0].input.focus();
  }
  async function run(action) {
    if (form.inert) return;
    form.inert = true;
    error.textContent = "";
    try {
      const result = await api.run(
        action,
        action === "template"
          ? {}
          : {
              values: controls.map(({ input, check }) =>
                check.checked ? input.value.trim() : null,
              ),
            },
      );
      if (!result) return;
      if (result.studio) {
        modal.close();
        window.fillStudio(result);
      } else if (action === "template") showFields(result);
      else {
        modal.close();
        notify("已生成 " + result.name + (result.opened ? "" : "，请手动打开"));
      }
    } catch (e) {
      const msg = e.message.split("Error: ").pop();
      if (modal.open) error.textContent = msg;
      else notify(msg);
    } finally {
      form.inert = false;
    }
  }
  $("contracts").onclick = $("changeTemplate").onclick = () => run("template");
  $("dismissContract").onclick = () => modal.close();
  modal.oncancel = (e) => {
    if (form.inert) e.preventDefault();
  };
  form.onsubmit = (e) => {
    e.preventDefault();
    run("generate");
  };
})();
