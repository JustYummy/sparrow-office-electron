const { app, dialog, BrowserWindow } = require("electron");
const fs = require("node:fs"),
  path = require("node:path"),
  assert = require("node:assert/strict");
const tmp = fs.mkdtempSync(
  path.join(app.getPath("temp"), "sparrow-home-test-"),
);
app.setPath("userData", tmp);
require("../dist").registerOffice();
const { createWorkspace } = require("../src/home/main.cjs");
const wait = (ms) => new Promise((r) => setTimeout(r, ms));
app
  .whenReady()
  .then(async () => {
    const ws = createWorkspace();
    const home = ws.show();
    const js = (code) => home.webContents.executeJavaScript(code);
    await new Promise((r) => home.webContents.once("did-finish-load", r));
    async function until(expr) {
      for (let n = 0; n < 450; n++) {
        if (await js(expr)) return;
        await wait(120);
      }
      throw Error(
        expr + " timed out: " + (await js("document.body.innerText")),
      );
    }
    await until("!!state");
    await js("workspace.run('theme',{theme:'light'})");
    await wait(360);
    if (process.env.HOME_CAPTURE)
      fs.writeFileSync(
        process.env.HOME_CAPTURE,
        (await home.webContents.capturePage()).toPNG(),
      );
    let n = 0,
      chosen;
    dialog.showOpenDialog = async (_, opts) => {
      n++;
      if (n === 1) return { canceled: true, filePaths: [] };
      assert.deepEqual(
        opts.filters[0].extensions,
        n === 1 || n === 6
          ? [
              "docx",
              "doc",
              "xlsx",
              "xls",
              "pptx",
              "ppt",
              "md",
              "markdown",
              "pdf",
            ]
          : n === 2
            ? ["docx", "doc"]
            : n === 4
              ? ["pptx", "ppt"]
              : ["xlsx", "xls"],
      );
      if (chosen) return { filePaths: [chosen], canceled: false };
      const ext = ["docx", "xlsx", "pptx"][n - 2];
      const file = path.join(tmp, "工作台测试." + ext);
      fs.copyFileSync(
        path.join(__dirname, "../native/Resources/templates/blank." + ext),
        file,
      );
      return { filePaths: [file], canceled: false };
    };
    await js('$("open").click()');
    await wait(250);
    assert.equal(n, 1);
    assert(!home.isDestroyed());
    await js('$("draft").value="整理文字"');
    for (const ext of ["docx", "xlsx", "pptx"]) {
      await js("document.querySelector('[data-open=\"" + ext + "\"]').click()");
      await until(
        '!state.opening&&state.entries[0]?.path.endsWith(".' + ext + '")',
      );
      const doc = BrowserWindow.getAllWindows().find((w) => w !== home);
      assert(doc?.isVisible());
      // File menu alignment must not include the hidden Office title bar.
      const gap = await doc.webContents.executeJavaScript(`(async()=>{
        const d=frames.frameEditor.document;
        await new Promise(resolve=>setTimeout(resolve,300));
        d.querySelector('#toolbar .box-tabs li').click();
        await new Promise(resolve=>requestAnimationFrame(resolve));
        const panel=d.querySelector('#file-menu-panel');
        for(let i=0;i<40 && !panel.offsetHeight;i++)await new Promise(resolve=>setTimeout(resolve,40));
        if (!panel.offsetHeight) throw Error('File panel did not open');
        const offset=panel.getBoundingClientRect().top -
          d.querySelector('#toolbar .box-tabs').getBoundingClientRect().bottom;
        d.querySelector('#fm-btn-return').click();
        return offset;
      })()`);
      assert(Math.abs(gap) < 1, ext + " File menu alignment: " + gap);
      if (ext === "docx") {
        const panel = doc.contentView.children.find((v) => v.webContents);
        assert.equal(
          await panel.webContents.executeJavaScript(
            'document.getElementById("prompt").value',
          ),
          "整理文字",
        );
        await js(
          'document.querySelector("#recent .entry button:last-child").click()',
        );
        await until("state.entries[0].star");
      }
      doc.destroy();
      console.log("PASS", ext);
    }
    await until("!state.entries[0].active");
    const recent = 'document.querySelector("#recent .entry button").onclick()';
    assert.equal(await js(recent), undefined);
    await until("state.entries[0].active && !state.opening");
    const reopened = BrowserWindow.getAllWindows().find((w) => w !== home);
    assert(reopened?.isVisible());
    await js(recent);
    assert.equal(BrowserWindow.getAllWindows().length, 2);
    assert(!reopened.isDestroyed());
    reopened.destroy();
    console.log("PASS recent reopen and window reuse");
    await js('navigate("favorites")');
    assert.equal(
      await js('document.querySelectorAll("#entries .entry").length'),
      1,
    );
    await js('navigate("search");$("query").value="xlsx";renderEntries()');
    assert.equal(
      await js('document.querySelectorAll("#entries .entry").length'),
      1,
    );
    await js('$("collapse").click()');
    await until("state.collapsed");
    assert(
      await js(
        '$("workspace-sidebar").inert && $("collapse").getAttribute("aria-expanded")==="false"',
      ),
    );
    await js('$("collapse").click()');
    await until("!state.collapsed");
    await until(
      '!$("workspace-sidebar").inert && $("workspace-sidebar").getBoundingClientRect().left===0',
    );
    assert(await js('$("collapse").getAttribute("aria-expanded")==="true"'));
    await js('navigate("home")');
    for (const [selector, ext] of [
      ["[data-open=xlsx]", "xls"],
      ["#open", "XLS"],
    ]) {
      chosen = path.join(tmp, "表格" + n + "." + ext);
      fs.copyFileSync(path.join(__dirname, "fixtures", "blank.xls"), chosen);
      const original = fs.readFileSync(chosen);
      await js(
        "document.querySelector(" + JSON.stringify(selector) + ").onclick()",
      );
      const expected = chosen.slice(0, -3) + "xlsx";
      assert.equal(
        await js("state.entries[0].path"),
        fs.realpathSync(expected),
      );
      assert.deepEqual(fs.readFileSync(chosen), original);
      const editor = BrowserWindow.getAllWindows().find((w) => w !== home);
      assert(editor?.isVisible());
      editor.destroy();
      await until("!state.entries[0].active");
      console.log("PASS picker", selector, ext);
    }
    chosen = path.join(tmp, "unsupported.txt");
    await js('document.querySelector("[data-open=xlsx]").onclick()');
    await until('$("notice").textContent.includes("请选择")');
    await ws.open(path.join(tmp, "unsupported.txt"));
    assert.match(await js('$("notice").textContent'), /无法打开/);
    console.log(
      "PASS home, cancel, draft, favorites, search, sidebar, invalid file",
    );
    home.destroy();
    fs.rmSync(tmp, { recursive: true, force: true });
    app.exit(0);
  })
  .catch((e) => {
    console.error(e);
    app.exit(1);
  });
