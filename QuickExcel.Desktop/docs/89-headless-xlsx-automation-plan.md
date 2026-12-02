# QuickExcel 无人值守 XLSX 批处理与 Windows MSI

2026-12-02 · Windows x64，QuickExcel 11.1.0。

## 目标与调用方式

在 Windows x64 上，计划任务或其他应用可以用一份外部 JavaScript 逐个处理 XLSX 工作簿，等待进程退出，并按文件判断结果。桌面程序和可选的控制台程序 `quickxl-cli.exe` 由同一份 MSI 安装。调用方可直接使用 CLI 的稳定路径运行任务，用 `--version` 查询实际版本。

```powershell
# 单文件。脚本只操作传入的工作簿，无需额外权限
quickxl-cli run "D:\收件\销售.xlsx" --script "D:\规则\清洗.js" --out "D:\结果\销售.xlsx"

# 单文件。脚本调用 workbook.saveAs(fileName)，将结果保存到模板所在目录
quickxl-cli run "D:\核查\模板.xlsx" --script "D:\规则\merge-records.js" --permissions fs --safe-scope "D:\核查"

# 批处理。对每个输入使用同一份脚本，生成同名 XLSX
quickxl-cli batch "D:\收件" --pattern "*.xlsx" --script "D:\规则\清洗.js" --out-dir "D:\结果" --report "D:\日志\本次.jsonl"

# 读取辅助文件、更新范围内的文件，并向指定主机发起请求
quickxl-cli run "D:\收件\销售.xlsx" --script "D:\规则\补全.js" --out "D:\结果\销售.xlsx" --permissions "network,fs" --allow-host "api.example.com" --safe-scope "D:\test"
```

| 参数 | 行为 |
| --- | --- |
| `run <输入.xlsx> --script <文件.js> [--out <输出.xlsx>]` | 省略 `--out` 时，在脚本中调用 `await workbook.saveAs(study + ".xlsx")`。CLI 在输入目录原子发布，目标已存在则报冲突。指定 `--out` 时使用指定路径。 |
| `batch <输入目录> --script <文件.js> --out-dir <输出目录>` | 首版仅处理输入目录的直接子文件。默认匹配 `*.xlsx`，跳过 Excel 的 `~$` 临时文件。输出目录与输入目录分开。 |
| `--pattern <文件名模式>` | 仅用于 `batch`，在 XLSX 输入中按文件名筛选，例如 `销售-*.xlsx`。 |
| `--permissions <列表>` | 逗号分隔，可取 `network`、`fs` 或两者。省略表示零项额外权限。未知权限和空项属于参数错误。 |
| `--safe-scope <本地目录>` | 与 `fs` 成对使用，首版接受一个已存在的本地绝对目录。 |
| `--allow-host <主机>` | 与 `network` 成对使用，可重复提供。每次接受一个精确域名或 IP。 |
| `--report <文件.jsonl>` | 两个命令均可用。以 UTF-8 逐行写入结果，指定的报告文件必须尚不存在。 |

## Windows 安装与升级

首版提供一份签名的 Windows x64 MSI，按当前用户安装，默认目录为 `%LOCALAPPDATA%\Programs\QuickExcel`，首次安装可改到该用户可写的位置。安装向导提供以下选择。

| 安装项 | 首次安装 | 行为 |
| --- | --- | --- |
| QuickExcel 桌面程序 | 必装 | 安装 `quickxl.exe`、开始菜单入口，以及经生产自检的运行时、隔离 Worker 和许可证。桌面与 CLI 复用同版 Worker。 |
| 将 QuickExcel 注册为 XLSQ 打开程序 | 默认勾选，可取消 | 注册当前用户的 `QuickExcel.xlsq`、文件图标和指向已安装桌面程序的打开命令。安装器只为 `.xlsq` 提供此选项；`.xlsx` 和 `.csv` 仍由用户在桌面设置中选择。 |
| 命令行工具 | 默认不勾选 | 安装 `bin\quickxl-cli.exe`，将安装目录下的 `bin` 追加到当前用户的 `Path`。用户可在 MSI 的“更改”中增装或移除 CLI。 |

文件关联沿用现有的 ProgID、`OpenWithProgids` 和 `RegisteredApplications` 注册方式。安装选项决定 QuickExcel 是否出现在 XLSQ 的打开程序中；默认应用由 Windows 按用户选择决定。用户需要切换时可从桌面设置进入系统的“默认应用”。升级及修复尊重用户后来在 QuickExcel 设置中作出的关联选择，安装器保留 Windows 的 `UserChoice`。[现有文件关联实现](../../QuickExcel.Desktop.Avalonia/Composition/WindowsFileAssociations.cs) · [Windows 默认应用规则](https://learn.microsoft.com/en-us/windows/apps/develop/windows-integration/default-apps-platform)

CLI 的绝对路径适合写入同一账户的计划任务或调用程序配置。新开的终端也可直接运行 `quickxl-cli`。添加 CLI 时先检查用户 `Path` 是否已包含该目录，记录条目是否由 MSI 添加，并在修复和升级时保留该记录。移除 CLI 或卸载时只删除由 MSI 添加的条目，保留用户原有条目及顺序。[Windows Installer 环境变量表](https://learn.microsoft.com/en-us/windows/win32/msi/environment-table)

**升级方式。** 用户直接运行较新版本的 MSI，部署工具也可静默执行。各版沿用同一个 `UpgradeCode`，每个新产品版本使用新的 `ProductCode`；`ProductVersion` 取自桌面项目的三段产品版本。安装器在同一用户范围识别旧版，沿用安装位置及功能选择，成套更新桌面、已选 CLI 和 Worker。同版进入更改或修复，较旧包拒绝覆盖新版。需要固定版本的任务可在派发前核对 `--version`，由部署者决定何时升级。[产品版本来源](../../QuickExcel.Desktop.Avalonia/QuickExcel.Desktop.Avalonia.csproj) · [MSI 主升级](https://learn.microsoft.com/en-us/windows/win32/msi/major-upgrades) · [功能选择迁移](https://learn.microsoft.com/en-us/windows/win32/msi/migratefeaturestates-action)

首次安装和升级前检查桌面所需的 WebView2 Runtime，缺少运行时时给出微软安装入口。升级遇到桌面程序或 CLI 任务占用文件时，提示用户保存文档、关闭程序或等待任务结束，静默模式返回可诊断错误。旧版移除和新版安装纳入同一可回滚的 MSI 事务，失败后原版入口和功能仍可用。工作簿与用户设置独立于安装目录。[Windows 发布依赖](66-avalonia-windows-release.md) · [MSI 升级事务顺序](https://learn.microsoft.com/en-us/windows/win32/msi/removeexistingproducts-action)

## 一份脚本处理一份工作簿

脚本沿用 API v4 Action 的入口，例如下列 `标记.js`。同一个入口可在样表上单独运行，也可用于整个目录。实际清洗规则由脚本作者编写，宿主负责枚举输入、打开、计算、保存和生成报告。

```javascript
export function main(workbook, host) {
  workbook.getActiveCell().setValue("已核对");
}
```

由脚本命名时，在异步入口内直接另存：

```javascript
export async function main(workbook) {
  const study = workbook.getWorksheet("Summary").getRange("B1").getValue();
  await workbook.saveAs(study + ".xlsx");
}
```

文件名必须是带 `.xlsx` 扩展名的单个文件名。CLI 保存调用时的工作簿状态，等 Action 成功结束后计算并发布。一次任务只有一个主输出，多次另存到同一目标时采用最后一次快照。显式 `--out` 或批处理的输出路径优先。Action 的返回值不参与保存。指定目标前失败时，JSONL 的 `output` 为 `null`。成功发布时可在报告中查看完整路径；脚本命名的输出也会显示在 stderr。

CLI 在任务开始时读取一次脚本，固定这一批实际执行的源码。每个文件建立独立的 `DocumentSession` 和临时 Action 绑定，复用现有 JSC 隔离 Worker、工作簿对象 API 和事务。支持 `async` 入口，宿主等待返回的 Promise 完成。显式指定的外部脚本是本次执行对象，打开输入文件不会自动授权其中的代码。执行仍受任务运行账户的脚本禁用、引擎和信任策略约束。任何需要额外人工确认的请求均返回错误，计划任务可以直接结束。[Action 入口与脚本禁用策略](80-script-entrypoints-and-editor.md) · [Worker 发布边界](84-native-aot-and-trimming.md)

临时绑定独立于工作簿的持久脚本模块，输出 XLSX 仅承载格式可表示的工作簿结果。如果脚本产生了只能存入 XLSQ 的持久内容，例如 `localStorage` 或新增包内虚拟文件，应报告保存失败，避免静默丢弃内容。[XLSX 保存实现](../../QuickExcel.Infrastructure/Storage/TypedWorkbookStorage.XlsxSave.cs) · [脚本存储契约](81-script-storage.md)

## 权限授予谁

命令行指定的输入、脚本、输出及报告路径由 **CLI 宿主** 使用。即使这些路径位于同一目录，脚本也不会因此获得枚举目录、读其他文件或自行写出结果的权限。下述授权由任务发起者配置，只在本次任务内对当前工作簿的外部 Action 生效。每个文件重新派发授权，Action 结束即释放句柄。Worker 继续通过宿主代理访问资源。

### `fs` 与 `--safe-scope`

- **范围。** `--safe-scope "D:\test"` 授权该目录及其普通子目录。接受等价的末尾目录分隔符。宿主规范化并验证实际目录，拒绝驱动器根目录及其等价写法、UNC 或映射网络盘、设备路径和无法验证的目录。一项参数缺失或范围无效时，在执行任何文件前报错。
- **操作。** 首版允许枚举、读取、创建、更新普通文件以及创建子目录，删除权限关闭。脚本可更新范围内已有的辅助文件。CLI 自己管理的输入工作簿、目标输出、脚本、报告和租约须防止脚本经别名写入，批处理中也应保护尚待处理的输入与输出。
- **脚本入口。** 使用 `await host.fs.getScopeDirectory()`，返回本次 Action 的 `DirectoryHandle`。脚本按子项名使用已有的 `entries()`、`getDirectory()`、`getFile()` 和文件流。无 `fs` 授权时返回 `PermissionDenied`。交互式选择器在 CLI 中报告不支持交互，`workbook.files` 的三个虚拟卷保持独立。
- **边界检查。** 复用 Windows 现有的宿主目录句柄与对象身份校验，覆盖目录联接、重解析点、同名对象替换及多硬链接文件的写入保护。创建新文件时也要验证父目录，直到文件发布。仅做路径字符串前缀比较无法提供这些保证。[现有文件系统与权限契约](88-script-user-selected-files.md)

### `network` 与 `--allow-host`

- **授权名单。** 调度者为每个允许访问的主机写一个 `--allow-host`。主机按现有规则规范化，拒绝通配符、URL、路径和带端口的主机写法。授权一个域名不会连带授权子域名。只有 `network` 或只有名单时均报参数错误。
- **单文件 Action。** CLI 将已校验的名单映射为本次任务临时初始化根的网络声明，以及宿主对该工作簿会话的非交互授权。脚本作者无需额外编写初始化模块。Action 内使用现有 `fetch`，无法在运行期间增加目标主机。
- **宿主策略。** 本机网络总开关关闭时拒绝任务的网络授权。请求和每次重定向均由现有 HTTP 代理重新校验，沿用正文大小、IPC 预算、超时及取消规则。授予 `network,fs` 意味着脚本可以把范围内读到的数据发送到名单中的主机。[现有网络授权及请求规则](85-script-fetch-and-network.md)

## 文件提交、失败与重试

1. **任务启动。** 先校验命令、权限配对、路径和脚本，再开始执行。批处理先固定输入清单与输出映射，按稳定的文件名次序逐份处理。空匹配作为任务错误，以便计划任务发现上游未交付文件。
2. **工作簿输出。** 对每个文件预检目标冲突、只读状态及已知兼容性问题。Action 成功后完成所需计算，沿用 XLSX 保存和重开验证，以“目标必须仍不存在”的条件原子发布。遇到未建模内容、受阻计算或不新鲜缓存时遵循现有保存限制，禁止静默丢弃数据或把旧缓存标为新结果。首版只写新输出。[带版本检查的保存](../../QuickExcel.Core/Ports/WorkbookPorts.cs) · [公式及缓存保留](35-xlsx-preserved-formulas.md)
3. **失败和取消。** 单份文件打开、脚本或保存失败，记录原因并继续下一份。取消时停止启动新文件，取消当前工作并保留已完成的输出。保存成功后才将该工作簿记为已发布。
4. **外部操作。** 已经成功 `close()` 的辅助文件、已创建的目录及已发送的 HTTP 请求都可能在工作簿保存失败后继续生效。宿主按文件报告这些操作，不自动重跑 Action。调用方重试前应核对已有输出和远端结果，尤其是带业务写入的 HTTP 请求。[磁盘发布时机](88-script-user-selected-files.md) · [网络与事务](85-script-fetch-and-network.md)

### 调度器如何判断结果

stdout 输出一行任务汇总，stderr 写诊断，脚本日志与结构化结果分开。指定 `--report` 时，每完成一份输入就刷新一行 JSON；已完成行在任务中断后仍可读取。任务级配置错误在开始处理前通过 stderr 返回。若运行中报告无法继续写入，终止任务并报告错误，以便调用方核对已经写出的文件。

下面两条 JSONL 记录省略了绝对路径前缀。状态分别描述工作簿发布和外部操作；HTTP 请求一旦发出就可能产生远端影响，即使调用方只收到超时。

```jsonl
{"input":"销售-01.xlsx","output":"结果/销售-01.xlsx","status":"ok","workbookPublished":true,"fileEffects":"none","httpEffects":"none"}
{"input":"销售-02.xlsx","output":"结果/销售-02.xlsx","status":"failed","workbookPublished":false,"errorCode":"ActionTimeout","fileEffects":"published","httpEffects":"possiblySent"}
```

文件操作使用 `none`、`published`、`unknown`，涵盖已发布和确认丢失的情形。报告无需记录工作表内容、HTTP 正文或认证头。出现进程中断或发布结果无法确认时，调用方把缺失的终态记录视为待核对。

| 退出码 | 含义 |
| --- | --- |
| `0` | 所有选中的工作簿均成功发布。 |
| `1` | 一份或多份工作簿处理失败。逐文件原因可从报告或 stderr 获取。 |
| `2` | 任务配置或运行条件错误，例如权限参数不完整、输入清单为空、报告不可写或宿主策略拦截。 |
| `3` | 任务已取消。已发布的工作簿和外部操作按报告核对。 |

## 交付与定向验收

| 阶段 | 交付与定向验收 |
| --- | --- |
| Windows 安装交付 | 用前后两个版本的 MSI 验证默认安装、勾选 CLI、取消 XLSQ 关联、维护模式增删 CLI、静默升级和卸载。升级后检查原有选择、自定义安装位置、已保存的工作簿和设置；从新终端及已有计划任务的绝对路径启动 CLI，并核对版本。覆盖用户已有默认应用及同名 Path 条目、缺少 WebView2、程序占用和升级中途故障回滚，验证实际安装的桌面程序和 Worker 可运行。 |
| 1 · 单文件离线运行 | 新增控制台宿主，接入现有存储、计算和隔离 Worker。用一份样表验证同步及异步 Action、含空格路径、重开输出、原件不变、目标冲突和失败退出码，并从无交互计划任务验证固定入口。 |
| 2 · 非交互授权 | 接入范围目录句柄和精确主机预授权。分别验证无权限、仅 `fs`、仅 `network`、两者同时授权，以及根目录拒绝、链接越界拒绝、禁网、重定向复核、超时后外部操作记录。 |
| 3 · 目录批处理 | 接入逐文件会话和 JSONL 报告。验证中间一份损坏时后续仍成功、临时文件被跳过、各工作簿之间不共享句柄或脚本状态，以及取消、报告写入失败和再次运行时的输出冲突。 |

首版围绕“一份输入对应一份新输出”。多输入汇总、并发执行、原地覆盖与跨平台本机文件授权留给后续设计。输出及报告的父目录需预先创建。按 Ctrl+C 或 Ctrl+Break 取消正在运行的任务。

## 构建和安装

从仓库根目录用 PowerShell 7 运行以下命令。脚本使用当前用户证书库中的代码签名证书，并校验活动发布清单和全部载荷的 SHA-256。MSI、配套 SHA-256 和构建中间文件放在 `artifacts/msi/<批次>/`。

```powershell
.\scripts\build-msi.ps1 -CertificateThumbprint <签名证书指纹>
```

静默部署可使用 `msiexec /i QuickExcel-11.0.0-win-x64.msi /qn ADDLOCAL=Desktop,Xlsq,Cli` 安装全部功能。只选桌面和 CLI 可用 `ADDLOCAL=Desktop,Cli`。默认安装位置的 CLI 为 `%LOCALAPPDATA%\Programs\QuickExcel\bin\quickxl-cli.exe`。替换或修复前，先关闭使用该安装目录的桌面和 CLI 进程。

## 11.0.0 定向验证

- Windows x64 的文件、网络、XLSX 保存及 TypeScript 声明共 102 项测试通过。外部文件测试在 `openWorkbook(true)` 返回后独占打开、改名并替换源文件，同时验证脚本仍读取原始单元格，写操作返回 `PermissionDenied`。
- `scripts/test-headless.py` 通过实际 CLI 和隔离 Worker 验证同步及异步 Action、逐文件状态隔离、损坏输入后续跑、目录联接与硬链接保护、精确主机和重定向检查、外部副作用、取消、超时、报告写入失败和并发创建输出冲突。
- `scripts/test-msi.ps1` 从签名安装包提取文件并核对生产清单。安装生命周期测试使用独立的产品标识、注册项、环境变量名和开始菜单项，以合成前版和完整新版载荷验证自定义位置、增删功能、文件占用、升级回滚及卸载。安装目录中的桌面通过生产自检。预先注册的计划任务在升级后沿用原 CLI 绝对路径完成 XLSX 输出。
- 本机签名证书为自签 QuickExcel 证书。计划任务使用已登录用户令牌；当前账户注册 S4U 任务时 Windows 返回“拒绝访问”，无人登录时的计划任务仍待部署环境验证。
