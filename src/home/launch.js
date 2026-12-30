(() => {
  const modal = $("studio");
  let loading = false;
  const start = async (mode, ai) => {
    if (loading) return;
    loading = true;
    const opts = {
      mode,
      ai,
      prompt: $("stPrompt").value,
      key: $("stKey").value,
      model: $("stModel").value.trim(),
      provider: $("stProvider").value,
    };
    $("stKey").value = "";
    $("stStart").inert = true;
    $("stError").textContent = "正在准备合同…";
    try {
      if (await api.run("launchDesigner", opts)) modal.close();
      $("stError").textContent = "";
    } catch (e) {
      $("stError").textContent = e.message.split("Error: ").pop();
    } finally {
      loading = false;
      $("stStart").inert = false;
    }
  };
  $("stSample").onclick = () => start("sample", false);
  $("stAI").onclick = () => start("generate", true);
  $("localImport").onclick = () => start("import", false);
  $("aiImport").onclick = () => start("import", true);
  modal.addEventListener("cancel", (e) => {
    if (loading) e.preventDefault();
  });
  $("stClose").addEventListener(
    "click",
    (e) => {
      if (loading) e.stopImmediatePropagation();
    },
    true,
  );
})();
