# QuickExcel Scripts

在 VS Code 的命令面板搜索 QuickExcel，选择“新建脚本”，然后选择 TypeScript 或 JavaScript。模板带有入口参数类型，保存后即可补全。不需要 tsconfig.json、npm 或手动复制声明文件。

已有脚本可以用 `*.quickxl.ts`、`*.quickxl.js` 命名，或在文件顶部加一行 `// @quickexcel`。导出 `main` 并使用 QuickExcel 类型、`host.fs`、`host.createWorkbook` 或 `new Workbook()` 的脚本也会自动识别。TypeScript 入口参数使用 `workbook: QuickExcel.Workbook | null, host: QuickExcel.Host`。JavaScript 模板用 JSDoc 标注参数。

在脚本编辑器右键选择“运行当前脚本”或“带参数运行当前脚本…”。后者可选择输入、新输出、报告、授权目录和网络主机。默认无目录和网络授权。扩展保存当前脚本，以脚本目录为工作目录，在 VS Code 任务终端运行 quickxl-cli.exe。输出可在终端查看。脚本运行在隔离 Worker 中，不支持 Node.js 断点调试。

需要 Windows 本地可信工作区和 VS Code 内置 JavaScript/TypeScript 语言服务。CLI 从 PATH 或默认安装目录查找，也可通过用户设置 `quickexcel.cliPath` 指定。安装后请重新加载窗口。补全使用随扩展发布的声明，实际支持范围和类型检查以同版本 CLI 为准。

Office Scripts 类型声明源自 Microsoft Corporation，按 CC BY 4.0 授权。随包保留 Office Scripts 和脚本库的来源、修改说明与许可。
