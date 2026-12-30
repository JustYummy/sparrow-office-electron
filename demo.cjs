const { app } = require("electron");
const { registerOffice } = require("./dist");
const { createWorkspace } = require("./src/home/main.cjs");
registerOffice();
app.setName("Sparrow Office");
app.whenReady().then(() => {
  app.setAboutPanelOptions({
    applicationName: "Sparrow Office",
    applicationVersion: require("./package.json").version,
    credits:
      "基于 Euro-Office Lite、Euro-Office 和 Ascensio System SIA 的 ONLYOFFICE 修改。2026-12-27 · AGPL v3 · 详见包内 LICENSE 和 NOTICE.md。",
  });
  createWorkspace().show();
});
app.on("window-all-closed", () => {
  if (process.platform !== "darwin") app.quit();
});
