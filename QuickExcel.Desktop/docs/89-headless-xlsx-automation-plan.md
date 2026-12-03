# QuickExcel 命令行脚本与 Windows MSI

2026-12-03 · Windows x64，QuickExcel 12.1.0。

## 命令与参数

安装 MSI 时勾选“命令行工具”。`quickxl-cli.exe run` 每次执行一个 JavaScript（`.js`）或 TypeScript（`.ts`）文件。主输入、主输出和额外权限都可省略。用 `quickxl-cli.exe --help` 查看参数，`quickxl-cli.exe --version` 查询版本。

```powershell
# 从空白工作簿生成 XLSX
quickxl-cli.exe run 生成.js --out 清单.xlsx

# 读取主输入并将修改保存到新文件
quickxl-cli.exe run 清洗.js --input "D:\收件\销售.xlsx" --out "D:\结果\销售.xlsx"

# 允许脚本访问当前工作目录下的 data 目录及指定主机
quickxl-cli.exe run demo.js --safe-scope .\data --allow-host api.example.com --report 本次.jsonl
```

| 参数 | 行为 |
| --- | --- |
| `run <脚本.js>` 或 `run <脚本.ts>` | 执行导出的 `main(workbook, host)`，支持同步或异步入口。 |
| `--input <输入.xlsx>` | 指定主输入。省略时传入 `null`。CLI 不覆盖原件。 |
| `--out <输出.xlsx>` | 将选中的工作簿写入新文件。目标已存在则报冲突。 |
| `--safe-scope <本地目录>` | 授权读写指定目录及普通子目录。目录必须已存在。相对路径以 CLI 的当前工作目录为准。 |
| `--allow-host <主机>` | 授权访问指定域名或 IP，可重复提供。 |
| `--permissions <列表>` | 可选。显式指定时，`fs` 须与目录配对，`network` 须与主机名单配对。同时授权写 `network,fs`。 |
| `--report <文件.jsonl>` | 新建 UTF-8 报告，记录本次执行结果。 |

`--out` 和 `--report` 的父目录必须已存在。计划任务可配置工作目录，或使用绝对路径。

## 省略输入文件

`quickxl-cli.exe run 生成.js --out 清单.xlsx` 调用 `main(null, host)`。以下 `生成.js` 在传入 `--input` 时会直接编辑输入工作簿。

```javascript
export function main(workbook, host) {
  const book = workbook ?? host.createWorkbook();
  book.getActiveWorksheet().getRange("A1").setValue("项目名称");
  return book;
}
```

`host.createWorkbook()` 和 `new Workbook()` 都同步返回独立工作簿，初始包含一张空白工作表 `Sheet1`。有输入文件时也可创建多个工作簿。若新建后第一个工作表操作是 `book.createWorksheet(name)`，它复用初始工作表并按指定名称命名。之后的调用与 `addWorksheet(name)` 一样新增工作表。

## 运行 TypeScript

将以下脚本保存为 `生成.ts`，运行 `quickxl-cli.exe run 生成.ts --out 清单.xlsx`。用 `QuickExcel.Workbook | null` 表示输入可省略。

```typescript
export function main(workbook: QuickExcel.Workbook | null, host: QuickExcel.Host) {
  const book = workbook ?? host.createWorkbook();
  book.getActiveWorksheet().getCell("A1").setValue("项目名称");
  return book;
}
```

CLI 使用内置的 QuickExcel 类型声明和固定的编译选项。在独立的隔离进程中完成类型检查并生成 JavaScript 后，才会执行脚本。无需安装 Node.js 或预先运行 `tsc`。CLI 只读取指定的脚本文件，不加载 `tsconfig.json`、相邻源码或 `node_modules` 中的依赖。

类型检查失败时，入口不会执行，退出码为 `1`。stderr 显示源文件名、行列号、TypeScript 错误码和说明。指定 `--report` 时，记录的 `errorCode` 为 `CompilationFailed`。

## 主输出如何选择

每次执行最多发布一个主输出，无需授予 `fs`。宿主等 Action 成功结束后计算、验证并原子发布 XLSX。

| 脚本和参数 | 保存内容 | 保存位置 |
| --- | --- | --- |
| 调用 `await book.saveAs("清单.xlsx")` | 调用时的工作簿快照，优先于 `main` 返回的工作簿 | 有 `--out` 时使用指定路径。否则保存在输入文件所在目录，无输入时保存在当前工作目录。 |
| 仅指定 `--out` | 优先使用 `main` 返回的工作簿。没有返回工作簿时选主输入，无主输入时选唯一新建的工作簿。 | `--out` 指定的路径 |
| 两者均省略 | 无主输出。脚本可正常结束，即使传入、创建或返回了工作簿。 | 无 |

有 `--out` 而无法选定工作簿时，任务失败。例如，无输入且新建了多个工作簿时，需返回其中一个或调用文件名形式的 `saveAs`。文件名须是带 `.xlsx` 扩展名的单个名称，不能带目录。多次指定同一主输出时取最后一次快照，指定不同目标时会报冲突。

以下脚本按单元格内容命名输出，可用 `quickxl-cli.exe run 命名.js --input 模板.xlsx` 运行。

```javascript
export async function main(workbook) {
  const study = workbook.getWorksheet("Summary").getRange("B1").getValue();
  await workbook.saveAs(study + ".xlsx");
}
```

## 在授权目录保存多个文件

仓库提供功能相同的 [JavaScript 示例](../../examples/cli/demo.js)和 [TypeScript 示例](../../examples/cli/demo.ts)。先在仓库根目录准备 `test/dir`，再从根目录运行 `quickxl-cli.exe run examples/cli/demo.ts --safe-scope test/dir`，即可生成 `test/dir/output/out.xlsx`。也可将命令中的 `demo.ts` 改为 `demo.js`。示例不会覆盖已有文件，无需网络授权。

先准备 `data` 目录，再运行 `quickxl-cli.exe run demo.js --safe-scope .\data`。以下 `demo.js` 生成两份独立文件。

```javascript
export async function main(workbook, host) {
  const dir = await host.fs.getScopeDirectory();
  const results = await dir.mkdir("结果");
  for (const name of ["采购", "销售"]) {
    const wb = new Workbook();
    wb.createWorksheet("sheet1").getCell("A1").setValue(name);
    const file = await results.createFile(name + ".xlsx");
    await wb.saveAs(file);
  }
}
```

`mkdir("结果/汇总")` 会逐级创建缺失的目录，并复用已有目录。`getDirectory`、`getFile` 和 `createFile` 也接受以 `/` 分隔的相对路径。文件的父目录须已存在，`createFile` 遇到同名目标时报冲突。`saveAs(file)` 根据句柄名称的 `.xlsx` 或 `.xlsq` 扩展名推断格式。**句柄形式的保存成功返回时，文件已发布。** 后续操作失败或取消都不会撤销已保存的文件或目录。该示例无主输出，报告通过 `fileEffects` 记录外部文件写入。[文件 API 与保存时机](88-script-user-selected-files.md)

## 从旧版命令迁移

旧版 `run [输入.xlsx] --script <脚本>` 仍可使用，脚本文件可以是 `.js` 或 `.ts`。采用 `--script` 时，目录须为本地绝对路径，文件和网络授权仍须显式声明。例如以下两条命令的权限相同。

```powershell
quickxl-cli.exe run 模板.xlsx --script 合并.ts --permissions fs --safe-scope "D:\核查"
quickxl-cli.exe run 合并.ts --input 模板.xlsx --safe-scope "D:\核查"
```

12.0.0 已移除 `batch`、`--pattern` 和 `--out-dir`。已有任务可由调度器枚举输入，逐个调用 `run` 并检查退出码。以下 PowerShell 示例跳过 Excel 临时文件，遇到错误即停止。

```powershell
$files = Get-ChildItem -LiteralPath 'D:\收件' -Filter '*.xlsx' -File |
    Where-Object { -not $_.Name.StartsWith('~$') } |
    Sort-Object Name
if (-not $files) { throw '没有匹配的输入文件' }
foreach ($file in $files) {
    $output = Join-Path 'D:\结果' $file.Name
    quickxl-cli.exe run 'D:\规则\清洗.js' --input $file.FullName --out $output
    if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
}
```

如需汇总多份文件，也可在单个脚本中用 `host.fs.getScopeDirectory()` 枚举目录，通过 `file.openWorkbook(true)` 读取每份文件的快照。每次调用 CLI 只保护本次指定的输入、输出等文件。授予目录写权限时，应把其他受保护文件放在范围之外。

## 权限与执行策略

CLI 在启动任务时读取一次脚本，创建独立的工作簿会话与临时 API v4 Action 绑定。脚本在隔离 Worker 内执行，异步入口会等待返回的 Promise 完成。打开输入文件不会自动授权其中的代码。本机的脚本禁用、引擎和信任策略仍然生效。需要人工确认的请求返回错误。[Action 入口与脚本禁用策略](80-script-entrypoints-and-editor.md) · [Worker 发布边界](84-native-aot-and-trimming.md)

输入、脚本、主输出和报告路径仅供宿主使用。脚本不会因此获得目录权限。脚本路径紧随 `run` 且未显式指定 `--permissions` 时，宿主按 `--safe-scope` 和 `--allow-host` 授权。两者都省略时，无额外权限。

- **文件访问**。通过 `await host.fs.getScopeDirectory()` 取得授权目录。可枚举、读取、创建和更新普通文件，也可创建子目录，无删除权限。宿主拒绝驱动器根目录、网络目录、重解析点以及无法验证的路径。目录句柄和文件身份检查保护主输入、输出、脚本、报告和租约，防止经别名写入。句柄在 Action 结束时失效。CLI 不提供交互式选择器。[文件系统与权限契约](88-script-user-selected-files.md)
- **网络访问**。每个 `--allow-host` 只授权一个精确域名或 IP，拒绝通配符、URL、路径和带端口的主机名。授权不涵盖子域名。Action 可直接使用 `fetch`，宿主校验每次请求和重定向。本机网络总开关关闭时拒绝网络授权。原有正文大小、IPC、超时及取消限制保持生效。[网络授权及请求规则](85-script-fetch-and-network.md)

同时授予文件和网络权限时，脚本可以把目录中的数据发送到名单内的主机。

## 文件提交与重试

主输出只能写入新文件。宿主检查输入兼容性和目标冲突，并在发布时再次确认目标不存在。未建模内容、受阻计算和过期缓存沿用原有保存限制。输出 XLSX 不携带临时 Action 绑定。所选工作簿包含只能存入 XLSQ 的持久内容时，主输出保存失败。[保存契约](../../QuickExcel.Core/Ports/WorkbookPorts.cs) · [公式和缓存](35-xlsx-preserved-formulas.md) · [脚本存储](81-script-storage.md)

按 Ctrl+C 或 Ctrl+Break 取消任务。脚本失败或取消时，尚未提交的主输出不会发布。已保存的外部文件、已创建的目录和已发出的 HTTP 请求可能继续生效。CLI 不自动重跑 Action。重试前应核对已发布文件和远端结果。

## 报告与退出码

13.0.0 起，外部脚本入口执行期间，`console.log/info/debug` 逐条写入 stdout，`console.warn/error` 和 CLI 诊断写入 stderr。成功加载模块后输出顶层日志。每轮最多 100 条，每条最多 4000 个 UTF-8 字节。入口日志经过现有的隔离 Worker 通道，计入模型调用和字节预算。宿主过滤终端控制字符，保留换行和制表符。已经打印的内容在脚本失败时仍可见。

stdout 最后一行仍为执行汇总。需要机器可读结果时请使用 `--report`。`--report` 文件须尚不存在。每次执行写入一条 JSONL 记录。任务配置错误可能发生在生成记录之前。以下示例来自三次独立执行，省略了绝对路径前缀。

```jsonl
{"input":null,"output":"清单.xlsx","status":"ok","workbookPublished":true,"fileEffects":"none","httpEffects":"none"}
{"input":null,"output":null,"status":"ok","workbookPublished":false,"fileEffects":"published","httpEffects":"none"}
{"input":"销售.xlsx","output":"结果.xlsx","status":"failed","workbookPublished":false,"errorCode":"ActionTimeout","fileEffects":"published","httpEffects":"possiblySent"}
```

省略主输入时 `input` 为 `null`。未指定主输出时 `output` 为 `null`。`workbookPublished` 只表示主输出是否已发布。目录和外部文件操作另计入 `fileEffects`，取值为 `none`、`published` 或 `unknown`。HTTP 请求一旦发出，即使超时也可能产生远端影响。进程中断或报告写入失败时，缺少记录不能作为未发布的依据。

| 退出码 | 含义 |
| --- | --- |
| `0` | 脚本执行成功，如有主输出则已发布。 |
| `1` | 打开输入文件、编译 TypeScript、执行 Action、计算或发布主输出失败。 |
| `2` | 任务配置或运行条件错误，例如权限参数不完整、报告不可写或宿主策略拦截。 |
| `3` | 任务已取消。 |

## Windows 安装与升级

首版提供一份签名的 Windows x64 MSI，按当前用户安装，默认目录为 `%LOCALAPPDATA%\Programs\QuickExcel`，首次安装可改到该用户可写的位置。安装向导提供以下选择。

| 安装项 | 首次安装 | 行为 |
| --- | --- | --- |
| QuickExcel 桌面程序 | 必装 | 安装 `quickxl.exe`、开始菜单入口，以及经生产自检的运行时、隔离 Worker 和许可证。桌面与 CLI 复用同版 Worker。 |
| 将 QuickExcel 注册为 XLSQ 打开程序 | 默认勾选，可取消 | 注册当前用户的 `QuickExcel.xlsq`、文件图标和指向已安装桌面程序的打开命令。安装器只为 `.xlsq` 提供此选项；`.xlsx` 和 `.csv` 仍由用户在桌面设置中选择。 |
| 命令行工具 | 默认不勾选 | 安装 `bin\quickxl-cli.exe`，将安装目录下的 `bin` 追加到当前用户的 `Path`。用户可在 MSI 的“更改”中增装或移除 CLI。 |

文件关联沿用现有的 ProgID、`OpenWithProgids` 和 `RegisteredApplications` 注册方式。安装选项决定 QuickExcel 是否出现在 XLSQ 的打开程序中；默认应用由 Windows 按用户选择决定。用户需要切换时可从桌面设置进入系统的“默认应用”。升级及修复尊重用户后来在 QuickExcel 设置中作出的关联选择，安装器保留 Windows 的 `UserChoice`。[现有文件关联实现](../../QuickExcel.Desktop.Avalonia/Composition/WindowsFileAssociations.cs) · [Windows 默认应用规则](https://learn.microsoft.com/en-us/windows/apps/develop/windows-integration/default-apps-platform)

CLI 的绝对路径适合写入同一账户的计划任务或调用程序配置。新开的终端也可直接运行 `quickxl-cli.exe`。添加 CLI 时先检查用户 `Path` 是否已包含该目录，记录条目是否由 MSI 添加，并在修复和升级时保留该记录。移除 CLI 或卸载时只删除由 MSI 添加的条目，保留用户原有条目及顺序。[Windows Installer 环境变量表](https://learn.microsoft.com/en-us/windows/win32/msi/environment-table)

**升级方式。** 用户直接运行较新版本的 MSI，部署工具也可静默执行。各版沿用同一个 `UpgradeCode`，每个新产品版本使用新的 `ProductCode`；`ProductVersion` 取自桌面项目的三段产品版本。安装器在同一用户范围识别旧版，沿用安装位置及功能选择，成套更新桌面、已选 CLI 和 Worker。同版进入更改或修复，较旧包拒绝覆盖新版。需要固定版本的任务可在派发前核对 `--version`，由部署者决定何时升级。[产品版本来源](../../QuickExcel.Desktop.Avalonia/QuickExcel.Desktop.Avalonia.csproj) · [MSI 主升级](https://learn.microsoft.com/en-us/windows/win32/msi/major-upgrades) · [功能选择迁移](https://learn.microsoft.com/en-us/windows/win32/msi/migratefeaturestates-action)

首次安装和升级前检查桌面所需的 WebView2 Runtime，缺少运行时时给出微软安装入口。升级遇到桌面程序或 CLI 任务占用文件时，提示用户保存文档、关闭程序或等待任务结束，静默模式返回可诊断错误。旧版移除和新版安装纳入同一可回滚的 MSI 事务，失败后原版入口和功能仍可用。工作簿与用户设置独立于安装目录。[Windows 发布依赖](66-avalonia-windows-release.md) · [MSI 升级事务顺序](https://learn.microsoft.com/en-us/windows/win32/msi/removeexistingproducts-action)

## 构建和安装

从仓库根目录用 PowerShell 7 运行以下命令。脚本使用当前用户证书库中的代码签名证书，并校验活动发布清单和全部载荷的 SHA-256。MSI、配套 SHA-256 和构建中间文件放在 `artifacts/msi/<批次>/`。

```powershell
.\scripts\build-msi.ps1 -CertificateThumbprint <签名证书指纹>
```

静默部署可使用 `msiexec /i QuickExcel-12.1.0-win-x64.msi /qn ADDLOCAL=Desktop,Xlsq,Cli` 安装全部功能。只选桌面和 CLI 可用 `ADDLOCAL=Desktop,Cli`。默认安装位置的 CLI 为 `%LOCALAPPDATA%\Programs\QuickExcel\bin\quickxl-cli.exe`。替换或修复前，先关闭使用该安装目录的桌面和 CLI 进程。

## 11.0.0 定向验证

- Windows x64 的文件、网络、XLSX 保存及 TypeScript 声明共 102 项测试通过。外部文件测试在 `openWorkbook(true)` 返回后独占打开、改名并替换源文件，同时验证脚本仍读取原始单元格，写操作返回 `PermissionDenied`。
- `scripts/test-headless.py` 通过实际 CLI 和隔离 Worker 验证同步及异步 Action、逐文件状态隔离、损坏输入后续跑、目录联接与硬链接保护、精确主机和重定向检查、外部副作用、取消、超时、报告写入失败和并发创建输出冲突。
- `scripts/test-msi.ps1` 从签名安装包提取文件并核对生产清单。安装生命周期测试使用独立的产品标识、注册项、环境变量名和开始菜单项，以合成前版和完整新版载荷验证自定义位置、增删功能、文件占用、升级回滚及卸载。安装目录中的桌面通过生产自检。预先注册的计划任务在升级后沿用原 CLI 绝对路径完成 XLSX 输出。
- 本机签名证书为自签 QuickExcel 证书。计划任务使用已登录用户令牌；当前账户注册 S4U 任务时 Windows 返回“拒绝访问”，无人登录时的计划任务仍待部署环境验证。
