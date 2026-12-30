const { app } = require("electron");
const assert = require("node:assert/strict"),
  fs = require("node:fs"),
  path = require("node:path");
const tmp = fs.mkdtempSync(path.join(app.getPath("temp"), "sparrow-agent-"));
app.setPath("userData", tmp);
const { createAssistant } = require("../dist");
const { vault } = require("../dist/vault");
const { completion } = require("../dist/stream");
const key = "test-only-" + require("node:crypto").randomUUID();
function stream(...packets) {
  const bytes = Buffer.from(
    packets
      .map(
        (delta) =>
          "data: " + JSON.stringify({ choices: [{ delta }] }) + "\r\n\r\n",
      )
      .join("") + "data: [DONE]\n\n",
  );
  return new Response(
    new ReadableStream({
      start(c) {
        for (let i = 0; i < bytes.length; i += 2)
          c.enqueue(bytes.subarray(i, i + 2));
        c.close();
      },
    }),
    { headers: { "Content-Type": "text/event-stream; charset=utf-8" } },
  );
}
const tool = (name, args, id = "test") =>
  stream(
    {
      tool_calls: [
        {
          index: 0,
          id,
          type: "function",
          function: { name, arguments: JSON.stringify(args).slice(0, 5) },
        },
      ],
    },
    {
      tool_calls: [
        { index: 0, function: { arguments: JSON.stringify(args).slice(5) } },
      ],
    },
  );
const reply = () => stream({ content: "答复" }, { content: "中文😀" });
async function test() {
  if (process.env.TEST_VAULT === "1") {
    const data = { model: "test", key };
    vault.write("qwen", data);
    const file = path.join(tmp, "sparrow-office-ai/qwen.bin");
    assert(!fs.readFileSync(file).includes(key));
    assert.equal(fs.statSync(file).mode & 0o777, 0o600);
    assert.deepEqual(vault.read("qwen"), data);
    vault.remove("qwen");
    assert(!vault.has("qwen"));
    console.log("PASS Keychain-backed safeStorage round trip");
  }
  let writes = 0;
  const editor = {
    kind: "word",
    getSelection: async () => ({
      kind: "word",
      text: "选区",
      selectionId: "local-only",
    }),
    getDocumentText: async () => "全文机密" + "甲".repeat(49000) + "尾部结果",
    async setStyle(sid, style) {
      assert.equal(sid, "local-only");
      assert(style.bold);
      writes++;
      return { selectionId: "second" };
    },
    async replaceText(sid, text) {
      assert.equal(sid, "second");
      assert.equal(text, "更新成功");
      writes++;
    },
  };
  const seen = [],
    tokens = [],
    operations = [];
  const bot = createAssistant(editor, async (url, req) => {
    const body = JSON.parse(req.body);
    seen.push(body);
    assert(!req.body.includes("local-only"));
    assert(!req.body.includes(key));
    const turn = body.messages.at(-1);
    if (turn.role === "tool") {
      if (turn.tool_call_id === "a")
        return tool("replace_text", { text: "更新成功" }, "b");
      if (turn.tool_call_id === "s") {
        assert.match(turn.content, /尾部结果/);
        return tool("read_page", { page: 5 }, "p");
      }
      if (turn.tool_call_id === "p") assert.match(turn.content, /尾部结果/);
      if (turn.tool_call_id === "loop")
        return tool("read_page", { page: 1 }, "loop");
      return reply();
    }
    switch (JSON.parse(turn.content).instruction) {
      case "修改":
        return tool("set_style", { style: { bold: true } }, "a");
      case "搜索":
        return tool("search_text", { query: "尾部结果" }, "s");
      case "重复":
        return tool("read_page", { page: 1 }, "loop");
      case "越权":
        return tool("set_style", { style: { bold: true } });
      default:
        return reply();
    }
  });
  bot.configure("openai", "test", key);
  const opts = {
    onText: (x) => tokens.push(x),
    onTool: (x) => operations.push(x),
  };
  const r = await bot.ask("openai", "修改", opts);
  assert.equal(r.requests, 3);
  assert.deepEqual(tokens, ["答复", "中文😀"]);
  assert.deepEqual(operations, ["set_style", "replace_text"]);
  assert.equal(writes, 0);
  await bot.apply(r.proposal);
  assert.equal(writes, 2);
  await assert.rejects(bot.apply(r.proposal));
  await bot.ask("openai", "追问");
  assert.equal(seen.at(-1).messages[1].content, "修改");
  assert.match(seen.at(-1).messages[2].content, /用户已确认/);
  for (let i = 0; i < 8; i++) await bot.ask("openai", "追问" + i);
  assert.equal(seen.at(-1).messages.length, 14);
  bot.clear();
  await bot.ask("openai", "清空");
  assert.equal(seen.at(-1).messages.length, 2);
  const full = { scope: "document" };
  const read = await bot.ask("openai", "搜索", full);
  assert.equal(read.requests, 3);
  assert(!read.proposal);
  assert.equal(seen.at(-3).messages.length, 2);
  await assert.rejects(bot.ask("openai", "越权", full), /拒绝/);
  await assert.rejects(bot.ask("openai", "重复", full), /上限/);
  await bot.ask("openai", "新的选区");
  assert(!JSON.stringify(seen.at(-1)).includes("全文机密"));
  assert.equal(writes, 2);
  await assert.rejects(
    completion(
      new Response('data: {"choices":[{"delta":{"content":"未完成"}}]}\n', {
        headers: { "Content-Type": "text/event-stream" },
      }),
      () => {},
    ),
    /中断/,
  );
  console.log(
    "PASS SSE, split calls, deferred edits, history, scope isolation, full text lookup and loop limits",
  );
}
app
  .whenReady()
  .then(test)
  .then(() => app.exit(0))
  .catch((e) => {
    console.error(e);
    app.exit(1);
  })
  .finally(() => fs.rmSync(tmp, { recursive: true, force: true }));
