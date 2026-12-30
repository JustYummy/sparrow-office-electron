const { app } = require("electron"),
  sdk = require("../dist"),
  assert = require("node:assert/strict"),
  path = require("node:path"),
  fs = require("node:fs");
sdk.registerOffice();
app.on("window-all-closed", () => {});
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
const urls = {
  openai: "https://api.openai.com/v1/chat/completions",
  deepseek: "https://api.deepseek.com/chat/completions",
  doubao: "https://ark.cn-beijing.volces.com/api/v3/chat/completions",
  qwen: "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions",
};
const tmp = fs.mkdtempSync(path.join(app.getPath("temp"), "ai-roundtrip-"));
app.setPath("userData", tmp);
async function run(ext, id) {
  const f = path.join(tmp, id + "." + ext);
  fs.copyFileSync(
    path.join(__dirname, "../native/Resources/templates/blank." + ext),
    f,
  );
  let doc = await sdk.openOffice(f, { show: false });
  const js = (code) =>
    doc.window.webContents.executeJavaScript(
      "(()=>{const {editor:e}=_getEditor(),d=e.WordControl?.m_oLogicDocument;" +
        code +
        "})()",
    );
  const select = () =>
    js(
      {
        xlsx: 'e.asc_findCell("B2")',
        docx: "e.asc_EditSelectAll()",
        pptx: "const c=d.GetCurrentController(),shape=d.GetCurrentSlide().cSld.spTree.at(-1);shape.select(c,0);c.selection.textSelection=shape;shape.getDocContent().SelectAll()",
      }[ext],
    );
  await wait(300);
  if (ext !== "xlsx") {
    await js('_eoPasteText(_getEditor(),"原文")');
    await wait(350);
  }
  await select();
  let count = 0;
  const panel = await sdk.attachAssistant(doc, async (url, req) => {
    assert.equal(url, urls[id]);
    assert.equal(req.headers.Authorization, "Bearer dummy-" + id);
    const body = JSON.parse(req.body);
    assert.equal(body.model, "mock-" + id);
    assert(!req.body.includes("dummy-"));
    assert(!req.body.includes("selectionId"));
    assert(!req.body.includes(tmp));
    count++;
    if (body.messages.at(-1).role === "tool") {
      assert(body.stream);
      return Response.json({
        choices: [{ message: { content: "建议已准备" } }],
      });
    }
    if (!body.tools) {
      assert.equal(body.messages[1].content, "Reply OK");
      return Response.json({ choices: [{ message: { content: "OK" } }] });
    }
    const { instruction, selection } = JSON.parse(body.messages.at(-1).content);
    assert(body.stream);
    if (instruction === "全文") {
      assert(!selection);
      assert(JSON.parse(body.messages.at(-1).content).document);
      assert.deepEqual(
        body.tools.map((t) => t.function.name),
        ["read_page", "search_text"],
      );
      return new Response(
        'data: {"choices":[{"delta":{"content":"全文回答"}}]}\n\ndata: [DONE]\n\n',
        { headers: { "Content-Type": "text/event-stream" } },
      );
    }
    assert.equal(selection.kind, doc.api.kind);
    const fn = (name, args) => ({
      type: "function",
      function: { name, arguments: JSON.stringify(args) },
    });
    if (instruction === "等待")
      return new Promise((_, reject) =>
        req.signal.addEventListener("abort", () => reject(Error())),
      );
    if (instruction === "恶意")
      return Response.json({
        choices: [{ message: { tool_calls: [fn("eval", {})] } }],
      });
    if (instruction === "问答")
      return Response.json({
        choices: [{ message: { content: "<b>文字回复</b>" } }],
      });
    assert.deepEqual(
      body.tools.map((t) => t.function.name),
      ["set_style", ext === "xlsx" ? "set_values" : "replace_text"],
    );
    const edit =
      ext === "xlsx"
        ? fn("set_values", { values: [["完成"]] })
        : fn("replace_text", { text: "完成" });
    return Response.json({
      choices: [
        {
          message: {
            tool_calls: [fn("set_style", { style: { bold: true } }), edit],
          },
        },
      ],
    });
  });
  const ui = (src) => panel.view.webContents.executeJavaScript(src);
  const until = async (condition) => {
    for (let n = 0; n < 100; n++) {
      if (await ui(condition)) return;
      await wait(50);
    }
    throw Error(condition + ": " + (await ui("document.body.innerText")));
  };
  await until('el("provider").options.length===4');
  await ui('refresh("' + id + '")');
  await ui(
    'el("settings").click();el("key").value="dummy-' +
      id +
      '";el("modelId").value="mock-' +
      id +
      '";el("check").click()',
  );
  await until('!busy&&el("notice").innerText.includes("成功")');
  await ui('el("config").click()');
  await until('!busy&&el("options").hidden');
  await wait(180);
  const w = await js(
    'return document.querySelector("iframe[name=frameEditor]").getBoundingClientRect().right',
  );
  assert(w <= panel.view.getBounds().x + 1 && w > 500, "editor width " + w);
  const ask = async (text) => {
    await ui('el("prompt").value="' + text + '";el("send").click()');
  };
  if (id === "openai") {
    await ask("等待");
    await wait(220);
    await ui('el("send").click()');
    await until('!busy&&el("notice").innerText.includes("取消")');
    await ask("恶意");
    await until('!busy&&el("notice").innerText.includes("拒绝")');
    await ask("问答");
    await until(
      '!busy&&document.querySelector(".message")?.textContent==="<b>文字回复</b>"',
    );
  }
  await ui('el("scope").value="document";el("scope").onchange()');
  await ask("全文");
  await until(
    '!busy&&document.querySelector(".message")?.textContent==="全文回答"',
  );
  await ui('el("scope").value="selection";el("scope").onchange()');
  await ask("修改");
  await until('!busy&&!!document.querySelector(".change .primary")');
  await ui('document.querySelector(".change button").click()');
  const first = await doc.api.getSelection();
  assert.equal(
    ext === "xlsx" ? first.values[0][0] : first.text,
    ext === "xlsx" ? "" : "原文",
  );
  await ask("修改");
  await until('!busy&&!!document.querySelector(".change .primary")');
  if (id === "deepseek") {
    await js('e.asc_findCell("C3")');
    await ui('document.querySelector(".change .primary").click()');
    await until('!busy&&el("notice").innerText.includes("选区已变化")');
    assert.deepEqual((await doc.api.getSelection()).values, [[""]]);
    await select();
    await ask("修改");
    await until('!busy&&!!document.querySelector(".change .primary")');
  }
  await ui('document.querySelector(".change .primary").click()');
  await until('!busy&&el("notice").innerText.includes("已应用")');
  await wait(150);
  await doc.save();
  doc.window.destroy();
  doc = await sdk.openOffice(f, { show: false });
  await wait(300);
  await select();
  const after = await doc.api.getSelection();
  assert.equal(ext === "xlsx" ? after.values[0][0] : after.text, "完成");
  assert.equal(after.style.bold, true);
  doc.window.destroy();
  console.log("PASS", id, ext, count, "mock requests; saved and reopened");
}
app.whenReady().then(async () => {
  try {
    for (const [ext, id] of [
      ["docx", "openai"],
      ["xlsx", "deepseek"],
      ["pptx", "doubao"],
      ["xlsx", "qwen"],
    ])
      await run(ext, id);
    fs.rmSync(tmp, { recursive: true, force: true });
    app.exit(0);
  } catch (e) {
    console.error(e);
    app.exit(1);
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});
