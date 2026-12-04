# XC-0301 筛选与排序持久化

2026-10-31 完成声明范围，接续 XC-0302。筛选区域、各列条件及最后一次排序设置进入不可变文档模型，XLSX/XLSQ 读、显、改、写；每次设置变更是一次可撤销的文档修改。未关闭 M4/M6 或发布门禁。

## 支持范围与行为

工作表 `autoFilter` 支持显示值列表、空白、一至两个自定义比较条件及 AND/OR，保留筛选按钮可见性。列之间取 AND。列表依据显示值匹配，文本 `10` 和常规数值 10 可同组，而显示 `10.00` 是另一项；空白及空文本合并。数值关系比较保留类型，不将文本编号自动转数值。文本支持 `*`、`?` 和转义；错误、布尔和不等条件有独立 Excel 固定对照。日期区间转换为序列边界。Excel 将单个等值条件及两个 OR 等值条件归一为显示值列表，模型采用同样转换。

拒绝无法稳定重新应用的空列表、含糊空格等值条件；需要显示值匹配但格式未支持或依赖版面空格时拒绝，不能退回原始数字悄悄改变条件。动态/日期分组、图标等未支持筛选保留原包并报告（2026-11-05 新增基础颜色及前后项筛选，见下节），不替换为已支持条件。来源保存的隐藏行与条件不一致时同样保留原状态并提示在 Excel 重应用。

`sortState` 保留区域、最多 32 个排序键、方向、大小写规则、自定义顺序、填充/字体颜色及对应 dxf；支持工作表级及筛选内排序状态。读入不会再次排序。已有稳定矩形排序同时写入设置；即使记录已排好，第一次设置也产生元数据历史。“清除标记”只清除排序设置，保留记录顺序，可撤销。当前排序比较仍采用 ordinal，并不声称支持 Excel 所有地区拼音/笔画排序；导入的 sortMethod 保留供 Excel 使用。从左到右和图标排序先保留/报告。

插删行列、改名、工作表复制和撤销同步维护范围/列索引。删除或改变筛选表头归属、移动后产生不连续范围、含筛选/排序对象的矩形搬移会原子拒绝。拆散排序区域前可先清除排序标记。排序包含被隐藏的记录，筛选随后重新计算；粘贴跨筛选隐藏行仍拒绝。

## 可见性、缓存与容量

2026-12-04 增加一种可以继续编辑的例外。Excel 的活动筛选有时只含一个“非空”条件，筛选列已全部清空，仅部分数据行仍隐藏。若工作表没有表对象或分组，且没有 QuickExcel 行扩展，导入时保留条件及最后的筛选结果。Excel 未注明隐藏来源，区域内这些隐藏行按筛选隐藏处理，区域外的手动隐藏保持独立。修改单元格、排序和保存时沿用原可见状态，统计与 SUBTOTAL 使用同一组行。重新设置筛选或调用脚本的 `reapply()` 将按当前值计算，清除条件可显示这些行。其他条件与保存状态不符的情形仍保留原包。

这类工作表使用 `urn:quickexcel:filter-rows:v2` 保存上次筛选的行号、筛选区域和列。重开时核对标准筛选条件、扩展及实际隐藏行。普通筛选继续使用 v1。若排序区域恰好覆盖筛选数据区，且单列排序键比数据区多包含一行表头，导入时将该键规范化为完整数据列。

手动隐藏存于行元数据；筛选隐藏由条件投影，写文件时取二者并集。QuickExcel 写入经过校验的扩展，记录筛选/手动/仅为筛选产生的行；重新打开及清除条件保留已知手动隐藏、尺寸和格式。外部 Excel 文件仅有一个 hidden 位，无法恢复某行“同时被手动和条件隐藏”的全部来源：不满足条件的隐藏行归为筛选，满足条件但隐藏的行保留为手动。界面和兼容诊断说明此限制。真实 Excel 的 ShowAllData 会解除区域内手动隐藏；QuickExcel 明确保留可辨认的手动隐藏，避免额外改变用户设置。

未编辑的导入或整簿公式只读状态允许以来源缓存投影，并标注“来源缓存”；修改后筛选公式须有当前修订的结果，否则停止应用/保存并说明重算需求。统计自动排除持久化筛选行；旧缓存统计仍明确标记。显式允许旧缓存的值导出可生成一致的字面值筛选快照，普通保存不借此放宽规则。

条件扫描最多 2,000,000 格；列表最多 100,000 项、8 Mi 字符，自定义条件最多 1024 字符；支持取消。历史预算计入条件文本和自定义顺序，保存预算计入隐藏行及元数据，超限无部分修改。XLSQ 以 `worksheet-data` requiredFeature 标识。未知包内容保护仍生效：未修改可保留原包；修改后的普通保存不能默默丢失未建模内容。

## 验证与复现

真实 Excel 16.0 build 20527 x64，语言 2052。只使用任务自建文件和自有隐藏 COM 实例，记录版本/PID/哈希，禁用宏和外链更新，使用普通打开、重应用、保存重开。证据位于 `artifacts/compatibility`，不入 Git；固定期望及原生 XML 进入 `Core.Test/Fixtures`。

| 证据 | 结果 |
| --- | --- |
| `xc0301-excel-04` | 37 个独立案例，文本/数字/布尔/错误/空白/通配符/日期、多列组合、手动隐藏及多键/自定义/颜色排序；保存重开及编辑后重应用稳定 |
| `xc0301-probe-02` | 333 项导入、编辑、撤销/重做、XLSX/XLSQ 往返检查，0 差异，Open XML schema 0 问题 |
| `xc0301-output-initial-01`、`xc0301-output-edited-01`、`xc0301-verdict.json` | QuickExcel 输出经 Excel 普通打开、重应用、保存重开与独立期望一致；37 案例，源文件哈希不变；行来源扩展经 Excel 保存仍保留 |
| `xc0301-raw-excel-02` | 九种直接构造条件的 Excel 重应用实验；只使用 Reapplied 结果，初始隐藏来自旧条件，不能作为保存稳定证据。固定原始 XML 见 `excel-filter-raw-normalization.json` |
| `xc0301-tests-03`、`xc0301-tests-10`、`xc0301-tests-11` | 92 项相关回归、最终 64 项过滤/统计/工作区/预算检查及 12 项持久化专项通过；含来源缓存、恶意生成行提示、过期导出和原子历史预算 |
| `xc0301-wpf-04` | 85 项实际筛选、排序、保存重开、插行与撤销处理器检查；截图确认数据页按钮和标题标记可见 |
| `xc0301-workspace-02`、`xc0301-format-efficiency-01` | 153 项工作区与 18 项格式效率相关 WPF 回归通过 |

Excel 原生文件仍可能含本项之外的元数据。比较工具对这类修改使用显式诊断副本并记录原因；37 例原生筛选/排序 XML 另嵌入受控包，测试确认普通 XLSX/XLSQ 保存通过。不会把诊断副本声称为任意来源文件的无损普通保存。排序对照验证原生顺序/设置读写，既有命令和 WPF 检查验证实际排序，未宣称完整地区排序一致。

失败证据保留：Excel 01 的 COM Operator=0 调用已修正；raw 01 的 XML 重写丢失 mc 前缀，修正夹具保留命名空间后 raw 02 普通打开通过。tests 02 的旧“无操作排序无历史”断言按新增持久化契约修正；04/05 修正测试构造/错误缓存状态；workspace 01 暴露移动拆散排序范围，补充拒绝和清除标记路径后 02 通过。

复现：`scripts/test-excel-filter-persistence.ps1 -SpecPath QuickExcel.Core.Test/Fixtures/filter-persistence-spec.json -OutputDirectory <新目录>`；比较工具模式 `filter-persistence <oracle-json> <新目录>`；桌面 `--data-operations-smoke`、`--workspace-smoke`。managed 命令均加 `--artifacts-path artifacts/build`。Release 构建通过，仅既有 NU1900 漏洞源网络警告；未运行全量回归或发布包装。WPF 处理器检查不等于物理输入、OS IME 或完整性能门禁。

参考：[Excel AutoFilter](https://support.microsoft.com/en-us/excel/use-autofilter-to-filter-your-data)、[Range.AutoFilter](https://learn.microsoft.com/en-us/office/vba/api/excel.range.autofilter)、[Worksheet.ShowAllData](https://learn.microsoft.com/en-us/office/vba/api/excel.worksheet.showalldata)。

## XC-0605a 补充 / Base color filters

2026-11-05，1.24.0：列筛选菜单支持基础填充色、字体色及无填充，双语界面可输入十六进制颜色。条件格式或 Table 样式所在列暂拒绝，不将显示颜色误解释为基础颜色。条件为文档历史并持久化于 XLSX/XLSQ，修改基础颜色后重应用及 SUBTOTAL 同步更新；手动隐藏继续独立保留。脚本能识别筛选已启用、清除或重应用，尚不暴露新增颜色条件对象，读取该对象明确报告未支持。

The comparison color is stored in a fill DXF for both fill and font filters, matching independently generated Excel files. The colorFilter cellColor flag chooses the cell property. Unsupported patterns retain their original package. Verification and package evidence are recorded in [83](83-e6-e7-implementation-log.md).

## XC-0605b 补充 / Top and bottom filters

2026-11-05，1.25.0：前/后 1–500 项、1–100 百分比按完整筛选列的数字排名，包含并列、手动隐藏，独立于其他列条件；百分比向下取整且至少一项。文本、布尔和空白不计数；含错误或没有数值的列拒绝，匹配本机 Excel 行为。Table 支持相同排名语义。旧 filterVal 只作格式验证，阈值重新由当前数据推导；来源隐藏状态与条件不符时仍保留原包。

Ranking filters persist through native top10 elements. SUBTOTAL dependencies include the full ranking column even when its own sum range is smaller, so threshold changes invalidate the correct results. Imported fractional counts or unsupported filter combinations remain preserved and reported.

## XC-0605c 补充 / Calendar date groups

1.26.0 支持 1900–9999 公历年、年月、年月日分组及 OR 组合，与值列表/空白共存。数字必须使用支持的日期格式，常规数字、文本日期、布尔及错误不匹配日期分组；不改变小数时间，包含 1900 虚构闰日。两种日期系统、Table 与普通筛选使用相同模型；最多 10,000 分组并计入历史/存储预算。桌面输入使用不依赖区域的 YYYY、YYYY-MM、YYYY-MM-DD。

Standard dateGroupItem filters and the exact Excel richdata2 date-filter wrapper are read. Output uses standard dateGroupItem elements. Non-Gregorian calendars, finer time groups and unknown extension content remain preserved. Script criteria access reports the unsupported date-group object explicitly.

13.8.0 起，列筛选菜单将日期按年、月、日排列。单击展开按钮查看下一级，勾选父级可同时选择折叠的子项。方框中的横线表示部分选中。搜索支持原显示值、完整日期和本地化月份名称，搜索期间的勾选仅作用于匹配项。

日期格式数字按工作簿日期系统分组，同一天的不同时间合并显示。完整的年在前文本日期支持横线、斜线、点和中文年月日，可带时间。ISO 时间戳取原文中的日历日期。推断的文本日期仍按原显示值保存筛选条件，单元格类型不变。普通数字、纯时间、顺序不明或无效的文本日期及空白单独列出。手动输入年月日分组的规则保持不变。

13.9.0 起，“日期筛选”子菜单提供早于、晚于、介于、相对日期和原有的手动年月日分组。早于和晚于排除指定当天，介于包含首尾两天。相对日期沿用条件格式的本机日历，每周从周日开始，最近七天包含今天。日期条件取代本列已有条件，其他列保持不变。下方树状勾选显示匹配情况，未更改勾选时保留原日期条件。

QuickExcel 在 XLSX 和 XLSQ 中保存日期条件。标准 customFilters 写入保存当日的序号边界，工作表扩展保留日期语义和计算日期。读取时核对表、区域、列和序号边界，按保存日期验证隐藏行，再按当前日期计算相对条件。Excel 等忽略扩展的程序重新应用时使用固定数值边界，日期文本和普通数字的匹配结果可能不同。

后续评估：图标筛选依赖条件格式图标集及显示图标身份，目前没有完整渲染/比较模型，保持原包保护；从左到右排序需要按列搬移所有附件、名称与结构引用的专用变换，不能复用按行复制语义；地区排序需要固定 Excel 排序语言、版本和拼音/笔画对照样本，现有固定比较规则不宣称地区一致。这三项属于 82 号文档要求的评估，未开放不可靠的编辑能力。

Icon filtering needs modeled icon-set display identities. Horizontal sorting needs column-specific attachment/reference transforms. Locale sorting needs pinned collation and independent Excel evidence; these evaluated extensions remain outside the editable subset.
