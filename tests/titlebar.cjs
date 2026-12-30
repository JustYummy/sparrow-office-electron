const { app, nativeTheme } = require("electron"),
  fs = require("node:fs"),
  path = require("node:path"),
  assert = require("node:assert/strict"),
  cp = require("node:child_process");
const tmp = fs.mkdtempSync(path.join(app.getPath("temp"), "sparrow-bar-"));
app.setPath("userData", tmp);
let checked = 0;
const original = cp.execFile;
cp.execFile = Object.assign(
  function (...args) {
    return original(...args);
  },
  {
    [require("node:util").promisify.custom]: async (file, args, opts) => {
      if (!file.endsWith("/office-print"))
        return require("node:util").promisify(original)(file, args, opts);
      const pages = cp.execFileSync(file, [...args, "--check"], {
        encoding: "utf8",
      });
      assert(+pages > 0);
      checked++;
      console.log("PDF pages", pages.trim());
      return { stdout: "cancelled" };
    },
  },
);
const sdk = require("../dist");
sdk.registerOffice();
app.on("window-all-closed", () => {});
const pause = (ms) => new Promise((r) => setTimeout(r, ms));
app
  .whenReady()
  .then(async () => {
    for (const ext of ["xlsx", "docx", "pptx"]) {
      nativeTheme.themeSource = "light";
      const f = path.join(tmp, "项目计划." + ext);
      fs.copyFileSync(
        path.join(__dirname, "../native/Resources/templates/blank." + ext),
        f,
      );
      const d = await sdk.openOffice(f, { show: false, debug: true });
      const panel = await sdk.attachAssistant(d);
      const js = (s) => d.window.webContents.executeJavaScript(s);
      const click = (id) =>
        js('document.getElementById("sp-' + id + '").onclick()');
      d.window.show();
      await pause(600);
      if (ext === "xlsx") {
        const sel = await d.api.getSelection();
        await d.api.setValues(sel.selectionId, [["本月"]]);
        await pause(400);
        console.log(
          "history",
          await js(
            'Array.from(document.querySelectorAll("#sp-bar button"),b=>[b.id,b.disabled])',
          ),
        );
        await click("undo");
        await pause(300);
        assert.equal((await d.api.getSelection()).values[0][0], "");
        await click("redo");
        await pause(300);
        assert.equal((await d.api.getSelection()).values[0][0], "本月");
      } else await js('_eoPasteText(_getEditor(),"项目计划")');
      await pause(350);
      if (ext !== "xlsx") {
        assert.equal(
          await js('document.getElementById("sp-undo").disabled'),
          false,
        );
        await click("undo");
        await pause(250);
        assert.equal(
          await js('document.getElementById("sp-redo").disabled'),
          false,
        );
        await click("redo");
        await pause(250);
      }
      for (const mode of ["dark", "light"]) {
        nativeTheme.themeSource = mode;
        await pause(750);
        const state = await js(
          '(()=>{const D=frames.frameEditor.document;return [D.body.className,D.querySelector("#toolbar").offsetTop,getComputedStyle(document.getElementById("sp-bar")).backgroundColor,frames.frameEditor.innerWidth]})()',
        );
        console.log(
          ext,
          mode,
          state,
          await panel.view.webContents.executeJavaScript(
            "getComputedStyle(document.body).backgroundColor",
          ),
        );
        assert(state[0].includes("theme-type-" + mode));
        assert.equal(state[1], 0);
        assert.equal(
          await panel.view.webContents.executeJavaScript(
            'matchMedia("(prefers-color-scheme: dark)").matches',
          ),
          mode === "dark",
        );
        if (process.env.CAPTURE && ext === "xlsx") {
          // Electron captures WebContentsView separately. Combine both surfaces at their actual bounds.
          const { nativeImage } = require("electron");
          const main = nativeImage.createFromBuffer(
            (await d.window.capturePage()).toPNG(),
          );
          const side = nativeImage.createFromBuffer(
            (await panel.view.webContents.capturePage()).toPNG(),
          );
          const { width, height } = main.getSize(),
            { width: w, height: h } = side.getSize();
          const buf = main.toBitmap(),
            right = side.toBitmap();
          for (let i = 0; i < h; i++)
            right.copy(
              buf,
              ((height - h + i) * width + width - w) * 4,
              i * w * 4,
              (i + 1) * w * 4,
            );
          fs.writeFileSync(
            process.env.CAPTURE + mode + ".png",
            nativeImage.createFromBitmap(buf, { width, height }).toPNG(),
          );
        }
      }
      const findVisible = () =>
        js(
          '!!frames.frameEditor.document.querySelector("#search-bar-text")?.getClientRects().length',
        );
      await click("search");
      await pause(320);
      console.log(
        "search",
        ext,
        await js(
          'frames.frameEditor.document.querySelector("#slot-btn-search")?.outerHTML.slice(0,350)',
        ),
        await findVisible(),
      );
      assert(await findVisible());
      await click("search");
      await pause(280);
      assert(!(await findVisible()));
      await click("panel");
      assert(!panel.view.getVisible());
      await click("panel");
      assert(panel.view.getVisible());
      assert.equal(
        panel.view.getBounds().x,
        await js("frames.frameEditor.innerWidth"),
      );
      await Promise.all([panel.toggle(), pause(70).then(() => panel.toggle())]);
      assert(panel.view.getVisible());
      assert.equal(
        panel.view.getBounds().x,
        await js("frames.frameEditor.innerWidth"),
      );
      await click("save");
      assert.equal(
        await js('document.querySelector("#sp-bar output").textContent'),
        "已保存",
      );
      await click("print");
      console.log("PASS", ext, checked);
      d.window.destroy();
    }
    assert.equal(checked, 3);
    app.exit();
  })
  .catch((e) => {
    console.error(e);
    app.exit(1);
  });
