# @sparrow/office-electron

本地开发版，macOS arm64，Electron 44.4.2。每份文档打开一个独立的 BrowserWindow。支持编辑现有 DOCX、XLSX、PPTX，并以 ⌘S 或工具栏保存到原路径。先用副本，尤其是含图表、批注、签名、外链或复杂排版的文件。

## 工作台

运行 `npm start` 后点击「打开 Office 文件」、按 ⌘O 或拖入 DOCX、XLSX、PPTX。再次打开同一路径会聚焦已有窗口。主页输入的文字会作为草稿带入 AI 助手，需手动发送。最近记录、星标、主题和侧栏偏好保存在 Electron userData 的 sparrow-workspace.json 中，移除记录不删除原文件。

运行 `npm run test:home` 可用临时样例和模拟选取对话框验证工作台及真实编辑器窗口。

## 项目内运行

使用 Node 22、npm、Rust 和 macOS Command Line Tools 中的 swiftc。已有完整的 engine 和 native 资源。

    npm ci
    npm run build
    npm test
    npm start

测试会复制空白模板，在隐藏的 Electron 窗口编辑、保存、检查 ZIP 结构并重开校验。设置 DEBUG_OFFICE=1 可显示诊断日志。不要对敏感文件启用诊断。首次打开会扫描字体。

## 在 Electron 主进程接入

在目标工程安装 npm pack 生成的 tgz 和 Electron。须在 app ready 之前调用一次 registerOffice。示例见 demo.cjs。

    const { app } = require('electron')
    const office = require('@sparrow/office-electron')
    office.registerOffice()
    app.whenReady().then(async () => {
      const doc = await office.pickOffice()
      if (!doc) return app.quit()
      // 也可通过 await office.openOffice(absolutePath) 指定文件
      // doc.window 是 BrowserWindow。由宿主保存按钮调用 await doc.save()
    })

每个窗口有隔离的内存 session。Rust 子进程每次转换单独运行，在私有临时目录调用本地 x2t。写回前检查输出压缩包和原文件内容，使用同目录临时文件替换。替换文件可能影响扩展属性及硬链接。关闭正常会话时清理临时目录。

## 边界

仅在 Apple Silicon 开发环境验证。没有完成 ASAR、签名、公证或分发适配。请将本包放在真实文件系统路径。仅处理可信文件。尚未实现另存为、恢复、帮助、外部资源、密码文件。部分上游菜单仍可见。没有完整 Office 保真承诺。中文界面部分标签取决于上游翻译。

修改来源见 NOTICE.md。遵循 AGPL-3.0，未发布到 npm。对外分发前请核对所有原生依赖和字体条款并提供对应源代码。

## 0.2.0-alpha.1 选区接口

主进程在 `openOffice` 或非空的 `pickOffice` 结果上访问 `doc.api`。根据 `api.kind` 进行 TypeScript 类型收窄。首次操作前在窗口选中内容。Word 选择正文文字，PowerPoint 在单个文本框内选中文字，Excel 选择一个未合并的矩形区域并结束单元格编辑。

```ts
const api = doc.api
const selected = await api.getSelection()
const styled = await api.setStyle(selected.selectionId, {
  bold: true, italic: false, fontSize: 16
})
if (api.kind === 'excel') {
  // 示例要求用户已选中两行两列
  await api.setValues(styled.selectionId, [['月份', '销量'], ['一月', 42]])
} else {
  await api.replaceText(styled.selectionId, '季度销售报告')
}
await doc.save()
```

- 所有选区都返回 kind、selectionId 和 style。字号单位为磅，支持 6 到 96 的整数。混合或无法确定的样式属性可以是 null。
- Word 和 PowerPoint 返回 text、start 和 end。位置数组是编辑器内部路径，不是字符索引。PPT 的 slide 从 1 起算，shapeId 仅适用于当前会话。replaceText 接受 1 到 10000 个 UTF-16 单元的单行纯文本，完成后选区可能收起。需要同时改变格式时先设置样式。读取上限为 50000 个 UTF-16 单元。
- Excel 返回 sheet、address、values 和 formulas。两个矩阵按行排列，读取值为字符串。setValues 接受与选区同尺寸的字符串和有限数字矩阵，最多 1000 格，JSON 长度最多 100000。禁止写入以等号开头的公式。写值会替换原公式，操作前检查 formulas。数值、日期由表格引擎解释。
- 只保留最后一次读取或写入返回的 selectionId。每次写入前在编辑器内重新检查选区快照。STALE_SELECTION 表示快照过期，应重新读取并让用户核对。不要自动重试写操作。尺寸不符时返回 RANGE_SIZE_MISMATCH。写入或粘贴报错时先检查现有文档，多个样式操作不保证原子性。修改只作用于打开的窗口，保存由宿主显式控制。

## Function Calling

```ts
import {createOfficeTools} from '@sparrow/office-electron'
const tools = createOfficeTools(doc.api)
// definitions 包含 name、description 和 parameters，按模型提供方要求包装
const selected = await tools.execute('get_selection', {})
if ('selectionId' in selected) {
  await tools.execute('set_style', {
    selectionId: selected.selectionId, style: {bold: true}
  })
}
```

每个窗口仅开放 get_selection、set_style 和一个内容修改工具（replace_text 或 set_values）。传入解析后的 JSON 对象，按顺序调用，勿并行修改同一会话。宿主负责决定是否把用户选区交给模型、审批写入及保存。createOfficeTools 本身不调用模型，不暴露执行任意脚本的工具。使用 Electron 打包器时将本包作为 external，避免压缩器改写注入编辑器的函数。完整集成测试见 tests/api.cjs。

## 0.3.0-alpha.1 · AI 侧栏

在项目目录运行 `npm start` 并打开文件。右侧选择服务商，进入「设置」填写模型和 API Key。点击「测试连接」后点「完成」。测试只发一条固定的简短对话，不发文档，服务商可能计费。示例菜单的 ⌘⇧A 可以收起或展开侧栏。

| 服务 | 模型默认值 | 可选密钥环境变量 | 可选模型环境变量 |
|---|---|---|---|
| OpenAI | gpt-4.1-mini | OPENAI_API_KEY | OPENAI_MODEL |
| DeepSeek | deepseek-flash | DEEPSEEK_API_KEY | DEEPSEEK_MODEL |
| 豆包 · 火山方舟北京 | 请填账户已开通的模型 ID 或 ep- 开头的接入点 | ARK_API_KEY | ARK_MODEL |
| 通义千问 · 百炼北京 | qwen-plus | DASHSCOPE_API_KEY | DASHSCOPE_MODEL |

界面配置优先于启动时的环境变量，同一进程内的窗口共享配置。默认只在内存中使用，勾选记住后跨启动保留。不要将密钥写进源代码或安装包。使用支持 Chat Completions 和工具调用的模型。可用模型以账号和区域为准。

选择 Word 正文、PPT 文本框内的文字或 Excel 连续区域后输入要求，按 ⌘ Enter 发送。选区模式发送当前选区快照、样式、位置信息（包括表格公式）、本次提示词及最近对话。全文模式会发送更多内容，详见下文。不要发送未经授权的内容。云端服务可能留存请求并计费。答复按纯文本展示，修改需点「应用修改」，保存仍需 ⌘S。超时或部分样式失败请检查文档，不要盲目重试。

宿主的主进程在文件打开后显式挂载侧栏。未挂载时原有 SDK 行为不变。

```ts
import {attachAssistant, pickOffice} from '@sparrow/office-electron'
// 已在 app ready 前调用 registerOffice()
const doc = await pickOffice()
if (doc) {
  const panel = await attachAssistant(doc)
  // 宿主菜单可绑定 panel.toggle()
}
```

如自行实现 UI，可在主进程调用 `createAssistant(doc.api)`。通过 configure(providerId, model, key) 配置后，ask(providerId, prompt) 返回答复和可选 proposal。用户确认后调用 apply(proposal)，放弃则调用 cancel()。服务商标识为 openai、deepseek、doubao、qwen。支持流式对话和有限轮次的自动工具调用。npm run test:ai 使用模拟传输和真实编辑器，不调用云端。

## 0.4.0-alpha.1 · 流式对话和全文查询

- 输入框上方选择范围。默认为「当前选区」，可预览并确认修改。「全文」为只读模式，读取当前文档中的未保存内容。切换范围、服务商或更新配置时会清空对话，关闭窗口后历史不落盘。
- 全文提取覆盖 Word 正文、PPT 文字形状和可读取的表格、Excel 可见工作表的已用区域。表内隐藏行列也可能包含在内。图片 OCR、批注、页眉和演讲者备注不保证提取。工作表已用范围总计最多 30000 格，全文不超过 24 万个 UTF-16 单元。首次发送前 48000 个单元，模型可请求其余分块或搜索片段。长文回答未必覆盖每个分块。
- 每窗保留最近 6 轮提示和回复摘要，序列化上限 24000 字符。即使切换选区，之前回答中的内容仍可能随对话发送；需要隔离时先清空。
- 单次任务最多 5 次模型请求、8 次工具调用，120 秒超时。每次请求都可能计费。工具只查询本次快照或暂存修改。用户应用之前不写入，不自动保存。
- 选择「使用 macOS 钥匙串保护并记住配置」后，测试连接或完成设置会用 Electron safeStorage 加密模型 ID 和密钥，密文存于 userData/sparrow-office-ai/。钥匙串保存加密密钥。取消勾选并保存或使用清除可删除密文，不会删除环境变量。未签名开发版或换签名后系统可能提示授权。

```ts
const agent = createAssistant(doc.api)
// 第四个参数为是否持久保存，默认 false
agent.configure('openai', 'gpt-4.1-mini', key, false)
const answer = await agent.ask('openai', '全文中出现过哪些日期？', {
  scope: 'document',
  onText: delta => process.stdout.write(delta),
  onTool: name => console.log(name),
})
await agent.ask('openai', '按时间排序', {scope:'document'})
agent.clear()
```

运行 npm test 进行文件和 API 回归。npm run test:ai 测试面板及代理。TEST_VAULT=1 npm run test:agent 额外使用随机测试值验证真实 macOS 加密存取，临时目录与正式配置隔离。

## 文档窗口

0.6 起由一行自定义标题栏承载保存、打印、撤销、重做、文件名和 AI 助手开关。macOS 保留原生窗口按钮。工作台设置中的外观默认为跟随系统，在已打开的编辑器和 AI 面板中同步生效。文档本身的颜色保持原样。

标题栏打印或 ⌘P 使用当前编辑内容，通过本地 x2t 生成临时 PDF，再由 PDFKit 打开 macOS 打印面板。打印范围以生成的 PDF 页为准，不支持指定 Excel 选区。打印前请检查分页和格式。运行 npm run test:titlebar 验证三类文档的标题栏、主题及 PDF 打印任务创建，测试不会提交打印作业。

## Markdown 与 PDF

通过工作台选择 .md、.markdown 或 .pdf。Markdown 支持 UTF-8 文本、分栏预览和保存，限制 10 MB，保留 BOM 与主要换行方式。预览不执行 HTML，不加载网络资源。PDF 使用内置编辑器，编辑后可保存；签名、表单及加密文件不保证兼容，建议先备份。全文读取针对已保存 PDF 的可提取文字，不含 OCR。测试命令为 npm run test:formats。

## 字体和发布检查

- 随包提供 Carlito、Liberation Mono/Sans/Serif 和简体中文 Noto Sans/Serif CJK SC 常规体。版权声明与 OFL 原文在 `native/Resources/licenses/`。优先使用已安装字体，缺失的常见中文字体由 Noto 替代，替代后的分页和字宽可能变化。
- 打开文档时并行准备字体和转换文件。索引保存在当前用户的 `userData/font-cache/catalog.json`，含本机字体路径，仅供本机使用。应用关闭后可以删除此文件，下次打开会重建。
- 每次打开检查系统及用户字体目录、内置字体和 x2t 的文件状态。无变化时复用内存或磁盘索引。字体增删或更新后，由 x2t 重建完整索引，已打开的窗口需重新打开才能使用新字体。
- 运行 `npm run test:fonts` 验证缓存及打包规则。使用 npm 打包时，prepack 依据 `scripts/fonts.json` 核对文件名和 SHA-256。更换字体时先核对许可和来源，再更新清单。第三方库的文档字体通过 `engine/.npmignore` 排除。直接复制源码目录制作安装包时也需要排除这些目录，另行检查最终产物。
