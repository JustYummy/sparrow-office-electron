import { WebContentsView, type BrowserWindow, session } from "electron";
import { join } from "node:path";
import { randomUUID } from "node:crypto";
import { createAssistant } from "./ai";

export async function attachAssistant(
  doc: { window: BrowserWindow; api: Parameters<typeof createAssistant>[0] },
  transport?: typeof fetch,
) {
  const win = doc.window;
  const assistant = createAssistant(doc.api, transport);
  const view = new WebContentsView({
    webPreferences: {
      session: session.fromPartition("ai-" + randomUUID()),
      sandbox: true,
      contextIsolation: true,
      nodeIntegration: false,
      preload: join(__dirname, "../src/ai-preload.cjs"),
    },
  });
  const panel = view.webContents;
  panel.setWindowOpenHandler(() => ({ action: "deny" }));
  panel.on("will-navigate", (e) => e.preventDefault());
  let visible = true;

  const width = 358;
  let exposed = width;
  win.webContents.ipc.on("place-panel", (event, px: number) => {
    if (
      event.senderFrame !== win.webContents.mainFrame ||
      !Number.isInteger(px) ||
      px < 0 ||
      px > width ||
      win.isDestroyed()
    )
      return;
    exposed = px;
    layout();
  });
  function layout() {
    const [w, h] = win.getContentSize();
    view.setBounds({ x: w - exposed, y: 44, width, height: h - 44 });
  }
  async function toggle() {
    visible = !visible;
    if (visible) view.setVisible(true);
    await resizeEditor(true);
    if (!visible && !win.isDestroyed() && exposed === 0) view.setVisible(false);
  }
  async function resizeEditor(animate = false) {
    const page = win.webContents;
    await page.executeJavaScript(
      "window.setPanelWidth(" + (visible ? width : 0) + "," + animate + ")",
    );
  }
  win.webContents.ipc.handle("toggle-assistant", async (event) => {
    if (event.senderFrame === win.webContents.mainFrame) await toggle();
  });
  panel.ipc.handle("assistant", async (event, method, args) => {
    if (event.senderFrame !== panel.mainFrame) throw Error("Invalid frame");
    try {
      let data;
      switch (method) {
        case "list":
          data = { kind: doc.api.kind, providers: assistant.list() };
          break;
        case "configure":
          assistant.configure(
            args.id,
            args.model,
            args.key,
            args.remember === true,
          );
          break;
        case "forget":
          assistant.forget(args.id);
          break;
        case "check":
          data = await assistant.check(args.id);
          break;
        case "ask":
          data = await assistant.ask(args.id, args.prompt, {
            scope: args.scope,
            onText: (delta) => {
              if (!panel.isDestroyed())
                panel.send("assistant-progress", { delta });
            },
            onTool: (tool) => {
              if (!panel.isDestroyed())
                panel.send("assistant-progress", { tool });
            },
          });
          break;
        case "clear":
          assistant.clear();
          break;
        case "apply":
          await assistant.apply(args.proposal);
          break;
        case "cancel":
          assistant.cancel();
          break;
        case "toggle":
          await toggle();
          break;
        default:
          throw Error("未知操作");
      }
      return { data };
    } catch (e) {
      return { error: e instanceof Error ? e.message : "操作失败" };
    }
  });
  win.on("closed", () => {
    assistant.cancel();
    if (!panel.isDestroyed()) panel.close();
  });
  win.setMinimumSize(980, 610);
  win.contentView.addChildView(view);
  win.on("resize", layout);
  layout();
  await resizeEditor();
  await panel.loadFile(join(__dirname, "../src/panel.html"));
  return { toggle, view };
}
