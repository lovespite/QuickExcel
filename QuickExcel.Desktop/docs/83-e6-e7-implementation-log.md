# E6/E7 日常功能实施记录

## 3.1.0 — 审阅功能区入口与英文刷新按钮

2026-11-05，Review（审阅）Ribbon 新增“公式审核”分组和同名按钮，复用现有 Fluent 放大镜矢量图标、工具提示和无障碍名称，调用现有审核窗口。该入口允许只读工作簿查看；视图菜单入口保留。补齐英文词库 `刷新 → Refresh`。

5 项本地化定向检查通过；中英文 FormulaAudit 桌面检查各 12 项通过，覆盖 Ribbon 图标和实际点击、刷新按钮语言、引用/从属、箭头、错误定位和过期结果守卫。截图已检查，证据分别为 `artifacts/avalonia/workspace/20261105-121322-807b6853` 和 `artifacts/avalonia/workspace/20261105-121358-audit-en-e17ec432`。

已自动执行 `scripts/build-quickexcel.ps1 -SkipTests -RunSmoke`，28 项生产自检通过。活动包为 `artifacts/avalonia/releases/20261105-121424-0e2053bf/application`；已按启动脚本规则核对版本 3.1.0、活动清单 SHA-256 `542E22C9C275C10777EE2634740FA96EF576BDC55B2EDB645FC29305950623DE` 和启动 EXE 哈希。未运行全量回归。

## 本轮交付 — 3.0.0

2026-11-05，E6/E7 声明子集已完成本轮交付。四个独立功能提交为 `8696105`（审核）、`151e543`（链接/评论）、`91d590e`（富文本）、`70625ee`（自动恢复及交付复核）。发布源码身份为 `70625eef85de66d06feb69aac1f31d7584ddfae9`，构建时工作区干净。

自动执行 `scripts/build-quickexcel.ps1 -SkipTests -RunSmoke` 成功，28 项生产自检通过，包含真实发布版本的恢复租约排他、内容重开、脚本停用及草稿清理。新活动包 `artifacts/avalonia/releases/20261105-120051-f12acebe/application`，证据为同级 `evidence/self-check/result.json`。`active-windows.json` 清单 SHA-256 为 `54614C278E2FC3E486834D9D779BB7BD741FF391211CAEA0931D9E0917B88D7A`；已按 `Start-QuickExcel.cmd` → `scripts/start-quickexcel.ps1` 的解析规则核对活动路径、清单哈希与启动 EXE 哈希。RecoveryFixture/WorkerFixture/HostFixture 均未进入发布包。

下文旧版本“等待统一发布”均为当时历史状态，这些源码现已包含于 3.0.0。此前活动包保留。真实 OS IME、全容量/断电设备、完整 M4/M5/M6 门禁仍按既有延期范围验收；本轮未运行全量回归。

## XC-0701 — 自动恢复草稿

2026-11-05，3.0.0。启动启用 30 秒计时器，对有未保存编辑的工作簿抓取不可变快照并后台串行写入；重叠请求合并，完成时核对会话身份并展示捕获时间与未记录编辑。文件菜单和启动流程提供恢复列表，按源路径、捕获时间、修订显示，损坏末代回退有提示。恢复使用新会话、脱离原路径、标记未保存并保持脚本停用；源指纹变化只提示，绝不覆盖源文件。

每会话以排他 lease.json 排除运行中实例，保留两个独立 qer 包，每包含元数据和完整 XLSQ。元数据记录源路径/SHA-256、会话/文档身份、修订、捕获和完成 UTC 时间以及 payload 哈希。临时文件写完、flush、校验后原子替换一个槽；失败保留上个完整槽。解压长度及哈希有界校验，单副本最多 256 MiB，不跟随恢复根、会话或直接子项的 reparse point，不扫描未知命名目录、不删除未登记文件。

13.6.0 对有兼容性诊断的可编辑文件使用 v2 草稿。每代独立保存含原始 XLSX 的基线包、记录当前元数据和变更单元格的 XLSQ 及删除位置，各自校验 SHA-256，合计限额仍为 256 MiB。恢复按工作表 ID 合并，保留原始文件状态及正式保存时的兼容性检查。恢复不依赖源文件，图表从合并后的单元格重新计算。旧版 v1 草稿仍可读取。

正常保存及主动放弃等待在途写入后删除本会话草稿；恢复来源在新文档保存或主动放弃后清除。关闭/切换调用相同流程，未完成的异常切换副本保留。列表可明确删除所选会话。清理保留小型 retired 租约记录，不做按年龄自动删除；损坏或无法读取项保留供检查。恢复只包含已提交到 DocumentSession 的工作簿内容和持久脚本存储，不包含单元格/公式栏/富文本窗口/脚本编辑器未提交输入，也不恢复 sessionStorage、temp/mem 或脚本执行授权。

37 项恢复、文件独占/只读、链接及本地化检查通过；补充原子替换失败、源文件变化和内容历史预算检查。7 项 Recovery 桌面检查通过，证据 `artifacts/avalonia/workspace/20261105-115201-dedb039a`，含真实计时器、启动列表、恢复另存、保存和主动放弃清理。独立 RecoveryFixture 验证强制杀进程及写入中断，夹具禁止发布；Windows 进程退出后租约释放短暂延迟使用有界重试，不放宽排他条件。磁盘满用写入异常注入；不是实盘耗尽或断电设备验收。

性能单独执行 `scripts/test-recovery-benchmark.ps1`：2 万格捕获/保存约 986 ms，UI dispatcher 67 个样本最大约 165 ms，原始记录在 `artifacts/avalonia/recovery-benchmarks/20261105-115321-4f351eda`。仅此样本满足 30 秒触发 + 60 秒目标窗口，未承诺最大容量工作簿或物理输入时延。更大数据、真实 IME、断电/干净设备及 M4/M5/M6 门禁保持独立。

交付复核补齐链接元数据和富文本 run 的撤销预算计量；超预算整次拒绝。富文本窗口本地历史上限为 100 步且最多 16 MiB，工作簿历史仍遵循 DocumentSession 总预算。

最终复核：30 项恢复/附件/富文本历史检查、12 项求值/本地化检查及完整 solution Release 构建通过（0 警告/0 错误），没有执行全量回归。19 项 CellContent 桌面检查通过，含只读链接/评论查看且不变脏；证据 `artifacts/avalonia/workspace/20261105-115853-5b6b59f5`。富文本窗口截图已检查并修正字号输入宽度；图像为同目录 `rich-text-editor.png`。

## XC-0702 — 单元格富文本编辑

2026-11-05，2.4.0。插入页及单元格右键进入独立富文本窗口，支持文字选区、字体/字号/颜色/粗斜体、替换与换行。原生文字框负责选区和输入，预览复用 SkiaRenderer，与网格、自动尺寸和打印共享 RichCellText。插入继承左侧字体，替换继承首个被替换字符；相邻等格式 run 合并，不能拆分 UTF-16 代理对。字体变化保留未选择 run 和无关属性，覆盖 RGB 时清除旧主题/索引/tint。

窗口内有最多 100 步撤销/重做，确定后通过 SetCellsCommand 一次提交；保留链接/批注，复用验证、保护和数组守卫。会话/工作表/修订过期拒绝提交，取消保留原文本。原生组合输入期间不提交/关闭/格式化，草稿固定原始格；真实中文 IME 和多 DPI 仍待物理验证。普通网格/公式栏的富文本降级保护及显式“转为普通文本”入口不变；没有放宽尚未映射的剪贴板操作。

16 项富文本/存储/既有评论事务定向检查通过，16 项 CellContent 桌面检查通过，证据 `artifacts/avalonia/workspace/20261105-113917-5413a7d6`。覆盖中文、换行、emoji、局部格式、继承、颜色覆盖、XLSX/XLSQ、撤销、取消和过期提交。

## XC-0703 — 超链接与线程评论桌面编辑

2026-11-05，2.3.0。插入页与单元格右键菜单提供超链接、线程评论窗口。链接支持 http/https/mailto 及现有工作表/名称位置，新建、修改、删除不改写单元格值、富文本或批注，不启动浏览器/邮件程序。工作表 InsertHyperlinks 限制与对象保护分别校验。

线程评论按当前格显示作者、时间、内容及解决状态，支持新建、回复、修改内容、解决/重新打开、删除回复或整条讨论。复用 Core 评论事务和稳定 UUID/作者身份；每次确定一条撤销，删除主评论与回复原子提交。带旧版显示副本、未建模附件和只读文件只供查看，结构与剪贴板限制保持。内容对话框校验会话、表和修订，取消/过期不覆盖新编辑。评论仅存储，不通知外部账户。

13 项链接/原包评论定向测试、11 项 CellContent 桌面检查通过。桌面证据 `artifacts/avalonia/workspace/20261105-113518-3c35dc6f`，覆盖回复 UUID、解决、回复/整讨论删除、撤销、XLSQ 保存重开和 XLSX 导出重开。首次检查因新工作簿含默认脚本而正确拒绝直接保存 XLSX，测试已改走显式导出路径；失败证据保留。

## XC-0607b — 网格箭头、错误定位与逐步求值

2026-11-05，2.2.0。公式审核窗口增加引用/从属箭头切换、清除箭头、全簿当前错误列表和逐步求值。箭头复用网格冻结/滚动分区几何，仅连接同表可见端点，上限 50；范围使用左上端点，跨表与视图外目标继续由列表定位。错误列表上限 500，排除旧缓存，导航不增加历史。关闭、切换及过期结果清除箭头。

逐步求值观察生产 TypedEvaluator 的实际执行顺序，支持内置函数、名称、LET、惰性分支和数组。仅使用当前修订的依赖结果，不执行脚本、不发布计算结果、不展开依赖公式内部步骤；时钟函数、循环和未建模来源仅显示状态。数组展示形状与首值，溢出布局独立检查；预算 1,000,000 步 / 500 条子表达式，取消、过期输入和超预算不展示部分成功结果。

55 项计算/审核/本地化定向检查通过；补充过期溢出引用测试。9 项 FormulaAudit 桌面检查通过，证据 `artifacts/avalonia/workspace/20261105-113040-e3a26143`。首次桌面检查发现导航快照和网格快照不同步导致箭头不可见，已修正并重跑；不将自动化检查视为物理输入验证。本项作为独立功能提交，活动包在本轮后续功能验证完成后更新。

## XC-0601a — CSV/TSV 导出 / CSV and TSV export

2026-11-05，产品版本 1.17.0。完成 UTF-8 CSV/TSV 导出的独立子项，导入预览属于后续 XC-0601b。

文件菜单提供当前工作表（从 A1 到已用范围右下角）或单一矩形选区导出；逗号/制表符、可选 BOM、原始值/显示文本均可选。包含隐藏行列，格式、多表和对象不导出。原始数字使用不依赖区域设置的 round-trip 表示，日期为序列数；显示文本复用单元格格式器。文本与公式结果不猜测类型，Excel 的自动打开类型推断可能改变长编号，应使用文本导入并明确列类型。

Export is available from the File menu for the current sheet or rectangular selection. UTF-8, optional BOM, comma/tab delimiters and raw/display values are explicit options. Hidden rows and columns are included. Formatting, other sheets and objects are omitted. Formula caches must be current; export preserves document history and save identity.

字段引用遵循成对双引号转义，保留中文、嵌入 CR/LF 和尾部空字段。最多 1,000,000 字段及 32 MiB 字符；逐行取消，目标指纹检查及同目录原子替换。取消、失败或过期公式不覆盖目标文件。多区域导出需先选择单一矩形。

验证：`TextExchangeTests|LocalizationCatalogTests` 共 9 项通过；Avalonia TextExchange 模式 6 项通过（菜单、中文引号换行、BOM、保存身份、取消选项和取消文件选择）。证据：`artifacts/avalonia/workspace/20261105-065800-90f2f999`。未声称本子项已完成真实 Excel 双向文件验收，随后导入子项补充独立样例。

发布：`scripts/build-quickexcel.ps1 -SkipTests -RunSmoke` 通过；活动包 `artifacts/avalonia/releases/20261105-065818-aca1fe6b/application`，生产自检见同级 `evidence`。已核对 `active-windows.json` 指向此包。源码基线 `ca7d1e1` 加本提交；发布包含原工作区未提交的既有改动，未将这些改动混入本功能提交。

## XC-0601b — 文本导入预览 / Text import preview

2026-11-05，版本 1.18.0。文件菜单新增“导入 CSV / TSV…”。支持 UTF-8、UTF-16 LE/BE、GB18030 显式编码，以及逗号、制表符、分号、竖线。先预览原文，再逐列选择文本/数字/年月日/月日年/日月年/跳过；支持首行文本标题、区域数字分隔符和 1900/1904 日期系统。转换复用分列规则，拒绝超过 15 位有效数字及无法解释的日期。转换后再次预览，确认后创建新工作簿并要求另存；取消和过期预览保留当前文档。常规“打开 CSV”入口仍保留原来的 UTF-8 文本快速打开行为。

The File menu now offers an explicit import wizard. Choose encoding and delimiter, review the source, assign column types, then review converted values. Text is the default. Cancellation, conversion failures and stale previews preserve the current workbook. Import creates a separate workbook with scripts disabled; saving uses Save As.

容量：输入 64 MiB、解码 32 MiB 字符、最多 1,000,000 字段，最终矩形也受 1,000,000 格限制。保留实际尾部空字段；跳过列保留原列位置。预览展示前 10 行，转换后预览最多前 20 列，所有记录仍经过类型验证。取消在读取后及逐行转换检查；未承诺慢磁盘读取中的实时中断。

验证：19 项 TextImport/TextExchange/Localization 定向测试通过；Avalonia TextExchange 11 项通过，证据 `artifacts/avalonia/workspace/20261105-070306-e411b9b8`。真实 Excel 16.0 build 20527 直接打开 QuickExcel CSV 保留中文、引号和嵌入换行；Excel 导出的 UTF-8 CSV 由 QuickExcel 独立导入并保持编号、等号原文及换行，夹具与 SHA-256 位于 `Fixtures/text-exchange-excel.json`，证据 `artifacts/e6/text-exchange-excel-04`。Excel COM 的旧 OpenText 路径在本机将嵌入 LF 截断，常规 Workbooks.Open 验证通过；两者不能混为同一入口。

发布与自检通过：`artifacts/avalonia/releases/20261105-070355-e1bb7007/application`，已验证活动指针。无新增第三方依赖，GB18030 使用 .NET 已分发的 CodePages provider。

## XC-0602a — 引用位置函数 / Reference position functions

2026-11-05，1.19.0。新增 ROW/COLUMN 的无参当前坐标、单格及矩形引用，矩形返回行向/列向数组；ROWS/COLUMNS 接受引用、标量及受支持数组表达式。名称、跨表、结构编辑、数组所有权和标准文件公式路径复用现有实现。静态引用的坐标/尺寸不读取被引用格值，防止自引用被误判为循环。无参函数在绑定时补充当前地址，源公式仍保留；可移植导出保留函数语义。提示文案为中英文，参数数量登记接入现有补全。

ROW and COLUMN return current coordinates or reference coordinates, with bounded array results for ranges. ROWS and COLUMNS return reference or supported array dimensions. Static coordinate queries do not depend on cell values. Formula source, structural reference updates, spill conflict checks and undo remain in the existing calculation and document paths.

范围：全列引用按 QuickExcel 的 200,000 行容量解释；数组仍限 100,000 元素。ROW/COLUMN 目前需要静态矩形引用，不接受计算产生的引用数组或溢出运算符作为引用参数；ROWS/COLUMNS 可读取溢出数组尺寸。

验证：36 项引用函数/动态数组/本地化测试通过，补充结构编辑和撤销后 19 项引用专项通过；13 个独立 Excel 对照通过，样例与来源 SHA-256 为 `Fixtures/common-functions-spec.json` / `excel-common-functions.json`。规范参考 [Microsoft ROWS](https://support.microsoft.com/en-us/excel/functions/rows-function) 与 [动态数组说明](https://support.microsoft.com/en-us/excel/dynamic-array-formulas-vs-legacy-cse-array-formulas)。桌面 CommonFunctions 6 项通过，证据 `artifacts/avalonia/workspace/20261105-071129-5d250dad`。

发布与生产自检通过，活动包 `artifacts/avalonia/releases/20261105-071219-533eef9e/application`；已核对启动器活动指针与清单哈希。

## XC-0602b — 逻辑与乘积统计 / Logical and product formulas

2026-11-05，1.20.1（与并行的脚本编辑器 patch 版本合并）。IFS 支持 1–127 个条件/结果对，首个匹配返回结果，未匹配为 #N/A；SWITCH 支持相同类型的精确匹配（文本不区分大小写）、默认值和 #N/A。结果按所选分支求值，不以未选数组扩展结果；数组条件及选中结果按既有单行/单列广播契约组合，尺寸缺失为 #N/A。静态依赖仍保守包含全部源码分支，未承诺脚本副作用与 Excel UDF 调度等价。

SUMPRODUCT 对同形状数组逐项相乘再求和，文本、布尔和空白按零处理，显式算术转换后按数字处理；维度不匹配为 #VALUE!，错误传播，即使另一个乘数为零也不吞掉错误。数组仍有 100,000 元素预算；全列超预算须缩小引用。IFS/SWITCH 的 XLSX `_xlfn` 编码与解码、增量重算、保存重开、撤销和双语参数提示已接入。

IFS and SWITCH select the first matching result and support bounded array conditions and broadcasting. Unselected result arrays do not expand the output. SUMPRODUCT requires equal array shapes, treats nonnumeric entries as zero, and propagates errors. Modern function names round-trip through XLSX.

39 项相关测试、31 个累计独立 Excel 公式样例、8 项 Avalonia CommonFunctions 检查通过。Excel 证据 `artifacts/e6/common-functions-excel-04`；桌面证据 `artifacts/avalonia/workspace/20261105-071655-51cafed2`。规范参考 [IFS](https://support.microsoft.com/en-gb/excel/functions/ifs-function)、[SUMPRODUCT](https://support.microsoft.com/en-us/excel/functions/sumproduct-function)。

发布与生产自检通过，活动包 `artifacts/avalonia/releases/20261105-071727-601471eb/application`。

## XC-0602c — 文本及数组函数 / Text and array formulas

2026-11-05，1.21.0。TEXTBEFORE/TEXTAFTER 支持正负序号、匹配大小写、将文本边界视为分隔符和未找到值；按搜索方向处理重叠分隔符。TEXTSPLIT 支持列/行分隔符、忽略空字段、匹配模式及补值；多个分隔符可通过矩形引用提供。SORTBY 支持多个单行或单列排序键、稳定顺序及正反向；TAKE/DROP 支持正负行列数、仅按列处理、截断到输入大小和空数组错误。

The six functions use the existing bounded array model, dependency tracking, spill ownership and XLSX function encoding. Text boundary functions accept scalar arguments. TEXTSPLIT accepts a scalar source and scalar options, with scalar or range delimiters. Array sorting and slicing preserve typed values and support composition with other array functions.

边界：TEXTBEFORE/TEXTAFTER 的数组参数、TEXTSPLIT 的数组源文本/控制参数、TAKE/DROP 的数组尺寸参数和 SORTBY 的数组方向参数尚未支持，导入时保持原有公式只读保留路径；数组字面量仍属于既有语法边界。数组结果最多 100,000 元素和 4 Mi 字符。排序沿用现有类型及不区分大小写文本规则，不声称新增地区排序能力。UTF-16 不拆分中文及非 BMP 文本的分隔字符。

39 项相关测试通过；追加存储/重开/增量缩小与撤销后 CommonFunctionTests 10 项通过。59 个累计真实 Excel 公式样例通过，来源 `artifacts/e6/common-functions-excel-05`；CommonFunctions 桌面检查 12 项通过，证据 `artifacts/avalonia/workspace/20261105-072315-25917d23`。规范参考 [TEXTBEFORE](https://support.microsoft.com/en-us/excel/functions/textbefore-function)、[TEXTSPLIT](https://support.microsoft.com/en-us/excel/functions/textsplit-function)、[TAKE](https://support.microsoft.com/en-us/excel/functions/take-function)。空源文本边界采用本机 Excel 16.0 build 20527 的独立样例（TEXTBEFORE 空源为 #N/A，TEXTSPLIT 空源为 #VALUE!），未以文档示意代替实测。

发布与生产自检通过，活动包 `artifacts/avalonia/releases/20261105-072720-269583df/application`。

## XC-0603 — 定位条件 / Go To Special

2026-11-05，1.22.0。编辑菜单新增定位条件，支持当前选区或当前表已用范围内的空白、常量、公式、错误值和可见单元格。空文本属于常量，返回空文本的公式属于公式，溢出子格不属于常量或空白；错误定位拒绝旧公式缓存。可见模式排除手动隐藏行列及筛除行。合并格以锚点分类，只选择完全在范围内、整体允许选择的合并区域；不扩展到范围外。

Go To Special creates a navigation-only selection. It deduplicates overlapping scopes, coalesces contiguous matches, respects selection protection and supports cancellation. Confirmation rechecks session, sheet, revision, calculated sheet identity and selection. Statistics, formatting and clear use the existing multi-area command paths; clear is one undoable operation.

范围：最多 64 个连续结果区域，空白/可见扫描范围最多 1,000,000 格，比较及访问预算 2,000,000；远端稀疏常量/公式无需枚举完整已用矩形。超限、取消和过期预览均不应用部分结果。后续写入继续受现有 20,000 格编辑预算、隐藏/筛选及保护规则约束。

验证：15 项定位、统计和本地化定向测试通过；8 项 Avalonia SpecialSelection 检查通过，包括取消、统计、多区格式、清除/一次撤销和过期预览。证据 `artifacts/avalonia/workspace/20261105-073642-55d889a4`。生产发布和自检通过，活动包 `artifacts/avalonia/releases/20261105-073652-32784661/application`，清单哈希已核对。

## XC-0604 — 可见行交换 / Visible-row transfer

2026-11-05，1.23.0。编辑菜单新增复制可见单元格和粘贴到可见单元格。跳过手动隐藏及筛除行，按源行顺序映射到目标可见行，目标必须显式选择同样的可见行列数。复制类型值及基本样式，支持单独只贴值；公式模式按每个源格原坐标转换到对应目标位置。目标隐藏/筛除行不写入。预览说明覆盖范围、记录数和跳过行数，整批通过 DocumentSession 提交并可一次撤销。

Visible-row transfers preserve typed identifiers, booleans, errors, dates and basic styles. A portable XML Spreadsheet payload supports another instance; local capture identity expires after any document or filter edit. Preview rechecks session, sheet, revision, calculated sheet identity and selection. Protection, validation and array ownership checks reject the whole transaction on failure.

映射范围：列位置保持不变，隐藏列须先取消隐藏；单次最多 20,000 可见格。富文本、链接、传统批注、源验证/Table 及未映射规则拒绝；目标验证保留并执行，值/公式粘贴保留目标条件格式，格式粘贴拒绝涉及条件格式。合并、浮动对象和线程讨论按整个包围矩形保守检查（包括隐藏行）。数组只可复制有效结果值，公式模式拒绝数组所有权。外部/内部公式统一采用现有外部协议的普通相对引用子集，拒绝名称、跨表、绝对/混合引用；XML 保存每格原始引用偏移。公式模式仅发布 XML，避免 HTML 压缩坐标下负偏移不能表达时悄悄更改语义，界面已提示。

验证：52 项可见行/外部导出/筛选剪贴板/本地化测试通过，涵盖类型、跨表和 XML 往返、日期系统、保存重开、保护与验证回滚、撤销/重做、取消和边界。9 项 Avalonia VisibleTransfer 检查通过，含公式路径、失效本地捕获及过期外部预览；证据 `artifacts/avalonia/workspace/20261105-074503-c289e027`。沿用 78 号 XML 编码协议，本批跨实例证据为序列化后去掉本地身份的接收路径，未将其称为新的实机 Excel 操作样例。

生产发布和自检通过，活动包 `artifacts/avalonia/releases/20261105-074519-26852aec/application`，活动清单哈希已核对。

## XC-0605a — 基础颜色筛选 / Base color filtering

2026-11-05，1.24.0。现有列筛选浮层增加基础颜色筛选，支持填充、字体和无填充；读取/写回标准 colorFilter 与 dxf。颜色比较使用单元格继承后的基础样式，不包含 Table 或条件格式显示投影；含这类规则的列明确拒绝。既有值列表、自定义条件、按钮可见性、多列 AND、手动隐藏和撤销路径继续保留。基础颜色修改会使 SUBTOTAL 重新计算。

The normal column filter menu exposes fill, font and no-fill criteria. Color is stored as an independent filter type and survives XLSX/XLSQ. Cancellation and stale dialogs preserve the previous criteria. Unsupported pattern filters stay on the original-package path. Script filter-state and clear operations recognize the new criteria; script criteria objects do not expose colors yet and report the limitation explicitly.

真实 Excel 对照发现字体颜色筛选同样使用 fill dxf（通过 cellColor=0 指定比较字体），已按独立样本修正。`scripts/test-excel-color-filters.ps1` 验证 QuickExcel 输出在 Excel 重新应用，并生成独立 Excel 原生文件；填充红色、字体红色、无填充三项均通过，来源哈希和 XML 固定在 `Fixtures/excel-color-filters.json`。证据 `artifacts/e6/color-filter-excel-02`；初次字体比较失败保留在 01 目录。参考 [Microsoft AutoFilter operator](https://learn.microsoft.com/office/vba/api/excel.xlautofilteroperator)。

37 项颜色/既有筛选/分类汇总/本地化相关测试通过；5 项 AdvancedFilters 桌面检查通过，证据 `artifacts/avalonia/workspace/20261105-075615-56453940`。生产发布及自检通过，活动包 `artifacts/avalonia/releases/20261105-075637-93e8466e/application`，清单哈希已核对。

## XC-0605b — 前后项及百分比 / Top and bottom filters

2026-11-05，1.25.0。列筛选菜单支持前/后 N 项和百分比，保留所有并列值。排名仅统计完整筛选列的数值，其他列条件及手动隐藏不改变阈值；百分比向下取整，至少一项。数值文本、布尔、空白不参与；错误值或无数字列整批拒绝，与本机 Excel 实测一致。项目数 1–500，百分比 1–100。Table 与普通筛选共用模型及 XLSX/XLSQ top10 读写，非法或小数数量保留原包边界。

The preview commits one undoable criterion and rejects stale document identity or revision. Ranking thresholds are recomputed from current typed values. SUBTOTAL tracks the whole filter column, including ranking inputs outside its own value range; failures become controlled formula errors. Script filter state/clear/reapply recognizes the criteria, while criteria-object access remains explicitly unsupported.

独立 Excel 8 案例覆盖前 2/3 项、后 2 项、前后 50%、前 1%、与其他列条件组合及 Table；另验证错误列和无数字列拒绝。QuickExcel 文件在 Excel 重新应用结果一致，样本及 SHA-256 为 `Fixtures/excel-top-filters.json`，证据 `artifacts/e6/top-filter-excel-06`。01–04 失败保留了错误列不能应用的发现，05 为首次有效数据对照；没有把失败状态当作排名结果。

32 项前后项/既有筛选/分类汇总/本地化检查通过，8 项 AdvancedFilters 桌面检查通过，证据 `artifacts/avalonia/workspace/20261105-080907-1aa857b5`。生产发布及自检通过，活动包 `artifacts/avalonia/releases/20261105-080951-03b772d4/application`，清单哈希已核对。

## XC-0605c — 日期分组 / Calendar date groups

2026-11-05，1.26.0 源码。支持公历年/月/日、OR 组合、值列表与空白共存、两种日期系统及 1900 虚构闰日。仅日期格式数字匹配，常规数字和文本日期不误判，小时小数仍保留在原值。普通范围与 Table 共用模型，标准 dateGroupItem 输出，以及本机 Excel richdata2 日期包装的严格读取；未知扩展、非公历与小时以下分组保留原包。

The normal filter menu accepts invariant YYYY / YYYY-MM / YYYY-MM-DD lines, applies one undoable edit, and rejects canceled or stale dialogs. History and save budgets include date groups. The 10,000-group limit and script-criteria limitation are explicit. Icons, horizontal sorting and locale collation were evaluated in document 50; their required display/attachment/collation models are not yet complete.

验证：51 项日期/颜色/排名/筛选/分类汇总/本地化测试通过；12 项 AdvancedFilters 桌面检查通过，证据 `artifacts/avalonia/workspace/20261105-082502-09227465`。独立 Excel 8 案例及 QuickExcel 输出重应用通过，证据 `artifacts/e6/date-filter-excel-02`，固定原生 XML、版本和 SHA-256 为 `Fixtures/excel-date-filters.json`。Table 往返为自动化存储验证。桌面初次检查发现测试夹具未设置规范化数字格式 ID，修正为 ID 0 + 自定义代码后通过，失败证据保留。

按用户新的交付要求，本项验证后独立提交，E6/E7 全部完成后统一生产发布；当前活动包仍为 1.25.0。 / This source change is committed independently; production publication is deferred until all requested E6/E7 work is complete.

## XC-0606a — 运算粘贴 / Arithmetic paste

2026-11-05，1.27.0 源码。编辑菜单新增加、减、乘、除及跳过真正的源空白。单格来源可填充矩形，矩形来源须同尺寸或选左上角，最多 20,000 格。源公式采用有效结果；目标公式保留原表达式并追加常量运算，后续引用变化继续重算。目标样式、超链接和传统批注保持原位置；值输入保留验证、保护及事务检查。

The preview explicitly describes raw date serial arithmetic, zero for blanks, and preserving destination formulas. Numeric text uses a decimal point without thousands separators. Text/boolean/error operands, zero divisors and overflow reject the whole batch. This intentionally stricter division-by-zero policy differs from Excel producing an error cell. Hidden/filtered destinations, merged geometry, drawings and array ownership remain guarded. Stale local copies and stale previews reject; old spill caches stay marked stale even when capture exposes only their value.

真实 Excel 24 案例覆盖四种运算、源/目标公式、源/目标空白及跳过空白，固定预期和来源哈希见 `Fixtures/excel-arithmetic-paste.json`，证据 `artifacts/e6/arithmetic-excel-02`。参考 [Microsoft PasteSpecial](https://learn.microsoft.com/en-us/office/vba/api/excel.range.pastespecial)。首轮在文件关闭前取哈希失败，01 证据保留，02 已修正关闭顺序。

144 项相关运算/剪贴板/本地化检查通过；新增附件与溢出缓存边界后 16 项运算测试通过。7 项 ArithmeticPaste 桌面检查通过，最终证据 `artifacts/avalonia/workspace/20261105-083143-90664916`。XLSX/XLSQ、单次撤销/重做、引用重算、保护/验证/除零回滚及过期预览均覆盖。按用户要求独立提交，统一发布仍留到 E6/E7 完成。

## XC-0606b — 发生日期条件格式 / Date-occurring conditional formatting

2026-11-05，1.28.0 源码。十种日/周/月范围接入正常开始页条件格式菜单、规则编辑器及管理器。公历星期日起算，近七天含今天；两种工作簿日期系统均支持。保留原始数值和时间小数。数字文本与明确年优先日期文本沿用稳定转换规则，模糊地区日期文本不转换；错误、布尔和空白不匹配。

The immutable date-period model retains priority, stop-if-true, differential style and stable identity across history and structure edits. Standard timePeriod/formula pairs roundtrip through XLSX/XLSQ; modified formulas remain preserved. The shared rendering cache includes the local day, and a one-minute desktop check redraws after a day change without dirtying the document. General volatile conditional formulas remain restricted.

33 项日期/既有条件格式/视觉规则/本地化测试通过，包含同快照模拟跨日、周日起点、跨年上下月、结构移动、撤销/重做、非标准公式原包保护。37 项 ConditionalFormat 桌面检查通过，证据 `artifacts/avalonia/workspace/20261105-084521-a75d0c37`，覆盖正常菜单、取消、一次撤销和过期对话框。独立 Excel 20 组（10 种范围 × 两种日期系统）按实际 DisplayFormat 对照，含 91 个连续日期及数字/日期文本、空白、布尔、错误；QuickExcel 输出在 Excel 重开结果一致。证据 `artifacts/e6/date-conditional-excel-06`，固定 XML、版本及 SHA-256 为 `Fixtures/excel-date-conditional.json`。

01–04 保留了 COM 文本赋值和 DateOperator 参数调用的失败；05 首次采集完整对照，06 完成双向验证。实现时另由原生公式对照修正单格引用输出，未放宽未知公式保护。参考 [Microsoft XlTimePeriods](https://learn.microsoft.com/en-us/office/vba/api/excel.xltimeperiods)。按用户要求本项独立 commit，最后统一发布。

补核对：午夜刷新同时清理网格场景和绘制缓存，保留选区和编辑归属；桌面专项已重跑通过。 / Calendar refresh invalidates both scene and drawing caches without changing selection or edit ownership.

## XC-0607a — 引用及从属列表 / Formula dependency lists

2026-11-05，1.29.0 源码。视图菜单新增非模态公式审核窗口，列出直接静态值引用和直接从属公式，可双击或点击定位，跨表沿用既有导航、隐藏/筛选及保护检查，不增加编辑历史。审核固定地址，通过“使用当前格”切换；编辑、结构变化、计算结果变化或文档切换后刷新。后台可取消分析，关闭窗口释放计时器与取消源，失败或主动取消不会每半秒自动重试。

The view reuses WorkbookDependencyIndex, including named references, sparse ranges and current array spill ownership. Static position/dimension functions do not create false value dependencies. Current results, errors, missing calculation and stale caches are distinguished. Scripts, unsupported source semantics and missing bindings mark the lists incomplete; no scripts execute. Protected formula source/dependencies are hidden. Display is capped at 500 entries per list with an explicit incomplete notice, under a 10,000,000-step analysis budget. Whole-column navigation is clipped to the supported grid.

29 项引用审核/位置函数/本地化测试通过，涵盖名称、跨表、数组、循环、缺失目标、旧缓存、取消、保护、显示上限及结构编辑后重新绑定。6 项 FormulaAudit 桌面检查通过，证据 `artifacts/avalonia/workspace/20261105-085412-e05fd017`，含正常菜单入口、跨表导航不变脏、输入变化刷新、过期导航拒绝和关闭释放。按用户要求独立提交，网格箭头、错误导航及逐步求值在后续独立功能中继续推进。
