const { app, BrowserWindow, dialog, Menu, nativeTheme } = require("electron");
const fs = require("node:fs"),
  path = require("node:path");
const office = require("../../dist");
const types = office.officeExtensions;
function createWorkspace() {
  const file = path.join(app.getPath("userData"), "sparrow-workspace.json");
  let state = { entries: [], theme: "system", collapsed: false };
  try {
    const saved = JSON.parse(fs.readFileSync(file, "utf8"));
    if (
      Array.isArray(saved.entries) &&
      ["system", "dark", "light"].includes(saved.theme)
    )
      state = saved;
  } catch {}
  nativeTheme.themeSource = state.theme;
  const docs = new Map();
  let home,
    opening = false;
  const snapshot = () => ({
    ...state,
    extensions: types,
    opening,
    entries: state.entries.map((entry) => ({
      ...entry,
      active: docs.has(entry.path),
    })),
  });
  function update(save = false) {
    if (save) {
      try {
        fs.mkdirSync(path.dirname(file), { recursive: true });
        fs.writeFileSync(file + ".tmp", JSON.stringify(state), { mode: 0o600 });
        fs.renameSync(file + ".tmp", file);
      } catch {
        notify("无法保存工作台偏好和最近记录。");
      }
    }
    if (home && !home.isDestroyed())
      home.webContents.send("workspace-state", snapshot());
  }
  function notify(text) {
    if (home && !home.isDestroyed())
      home.webContents.send("workspace-notice", text);
  }
  function show() {
    if (home && !home.isDestroyed()) {
      home.show();
      home.focus();
      return home;
    }
    home = new BrowserWindow({
      title: "Sparrow Office",
      width: 1190,
      height: 790,
      minWidth: 790,
      minHeight: 570,
      titleBarStyle: "hiddenInset",
      trafficLightPosition: { x: 18, y: 19 },
      show: false,
      backgroundColor: nativeTheme.shouldUseDarkColors ? "#212121" : "#ffffff",
      webPreferences: {
        preload: path.join(__dirname, "preload.cjs"),
        sandbox: true,
        contextIsolation: true,
        nodeIntegration: false,
      },
    });
    const current = home,
      wc = home.webContents;
    wc.on("will-navigate", (e) => e.preventDefault());
    wc.setWindowOpenHandler(() => ({ action: "deny" }));
    const contract = require("./contracts.cjs").controller(
      current,
      dialog,
      open,
    );
    wc.ipc.handle("workspace", async (event, action, a = {}) => {
      if (event.senderFrame !== wc.mainFrame) throw Error("Unexpected frame");
      const item = state.entries.find((entry) => entry.path === a.path);
      switch (action) {
        case "get":
          return snapshot();
        case "about":
          app.showAboutPanel();
          return;
        case "launchDesigner":
          return require("./designer.cjs").start(current,a,open);
        case "recommend":
          return require("./recommend.cjs")(a);
        case "reconfigure":
        case "saveStudio":
        case "tryStudio":
        case "template":
        case "generate":
          return contract(action, a);
        case "choose":
          return open(undefined, a.type, a.draft);
        case "drop":
          return open(a.path, undefined, a.draft);
        case "recent":
          if (item) return open(item.path, undefined, a.draft);
          break;
        case "star":
          if (item) item.star = !item.star;
          break;
        case "remove":
          state.entries = state.entries.filter((e) => e !== item);
          break;
        case "clear":
          state.entries = state.entries.filter((e) => e.star);
          break;
        case "collapse":
          state.collapsed = !state.collapsed;
          break;
        case "theme":
          if (["system", "light", "dark"].includes(a.theme)) {
            state.theme = a.theme;
            nativeTheme.themeSource = a.theme;
          }
          break;
        default:
          throw Error("Unknown command");
      }
      update(true);
    });
    home.once("ready-to-show", () => current.show());
    home.on("closed", () => {
      if (home === current) home = undefined;
    });
    home.loadFile(path.join(__dirname, "index.html"));
    return home;
  }
  async function open(input, type, draft) {
    if (opening) return false;
    opening = true;
    update();
    try {
      let target = input;
      if (!target) {
        target = await office.selectOfficeFile(show(), type);
        if (!target) return false;
      }
      if (
        typeof target !== "string" ||
        !types.includes(path.extname(target).slice(1).toLowerCase())
      )
        throw Error("请选择支持的文档。");
      let actual = await fs.promises.realpath(target);
      if (!(await fs.promises.stat(actual)).isFile())
        throw Error("请选择文件。");
      let doc = docs.get(actual);
      if (!doc) {
        doc = await office.openOffice(actual, { show: false });
        actual = doc.file;
        docs.set(actual, doc);

        doc.window.on("closed", () => {
          docs.delete(actual);
          update();
        });
        try {
          if (!["markdown", "pdf"].includes(doc.api.kind))
            doc.panel = await office.attachAssistant(doc);
        } catch (e) {
          doc.window.destroy();
          throw e;
        }
      }
      const previous = state.entries.find((e) => e.path === actual);
      let count = 0;
      state.entries = [
        { path: actual, star: !!previous?.star, time: Date.now() },
        ...state.entries.filter((e) => e !== previous),
      ].filter((e) => e.star || ++count <= 24);
      update(true);
      doc.window.show();
      doc.window.focus();
      if (typeof draft === "string" && draft.trim()) {
        if (!doc.panel) {
          notify("该文件已打开，草稿保留在工作台。");
          return false;
        }
        const ok = await doc.panel.view.webContents.executeJavaScript(
          "window.receiveDraft(" +
            JSON.stringify(draft.trim().slice(0, 4000)) +
            ")",
        );
        if (!ok) {
          notify("文件已打开。已有未发送的内容，工作台草稿已保留。");
          return false;
        }
        if (!doc.panel.view.getVisible()) await doc.panel.toggle();
      }
      return true;
    } catch (e) {
      const reason =
        e.code === "ENOENT"
          ? "找不到文件，可能已移动或删除。"
          : e.message?.startsWith("请选择")
            ? e.message
            : "文件可能受密码保护、已损坏或暂时无法读取。";
      if (!home) show();
      notify("无法打开 · " + reason);
      return false;
    } finally {
      opening = false;
      update();
    }
  }
  function installMenu() {
    function command(action) {
      const w = show();
      w.webContents.send("workspace-command", action);
    }
    const docFor = (win) => require("./designer.cjs").designers.get(win) || [...docs.values()].find((d) => d.window === win);
    Menu.setApplicationMenu(
      Menu.buildFromTemplate([
        {
          label: "Sparrow Office",
          submenu: [
            { role: "about" },
            {
              label: "设置…",
              accelerator: "Cmd+,",
              click: () => command("settings"),
            },
            { type: "separator" },
            { role: "hide" },
            {
              id: "quitOffice",
              label: "退出 Sparrow Office",
              accelerator: "CmdOrCtrl+Q",
              click: () => app.quit(),
            },
          ],
        },
        {
          label: "文件",
          submenu: [
            { label: "工作台", accelerator: "Cmd+1", click: () => show() },
            {
              label: "打开文件…",
              accelerator: "Cmd+O",
              click: (_, win) => (win === home ? command("open") : open()),
            },
            {
              label: "保存",
              accelerator: "Cmd+S",
              click: async (_, win) => {
                try {
                  await docFor(win)?.save();
                } catch (e) {
                  dialog.showErrorBox("保存失败", String(e));
                }
              },
            },
            {
              label: "打印…",
              accelerator: "CmdOrCtrl+P",
              click: (_, win) =>
                docFor(win)?.window.webContents.executeJavaScript(
                  'document.getElementById("sp-print").click()',
                ),
            },
            {
              id: "closeWindow",
              label: "关闭窗口",
              accelerator: "CmdOrCtrl+W",
              click: (_, win) =>
                (win ?? BrowserWindow.getFocusedWindow())?.close(),
            },
          ],
        },
        { role: "editMenu" },
        {
          label: "视图",
          submenu: [
            {
              label: "搜索最近文件",
              accelerator: "Cmd+K",
              click: () => command("search"),
            },
            {
              label: "显示或隐藏工作台侧栏",
              accelerator: "Cmd+Shift+L",
              click: (_, w) => {
                if (w === home) command("collapse");
              },
            },
            {
              label: "显示或隐藏 AI 助手",
              accelerator: "Cmd+Shift+A",
              click: (_, w) => docFor(w)?.panel?.toggle(),
            },
          ],
        },
        { role: "windowMenu" },
      ]),
    );
  }

  app.on("activate", () => show());
  installMenu();
  return { show, open };
}
module.exports = { createWorkspace };
