# 脚本交互表单设计

2026-12-08 · 方案评估。推荐首版采用异步 Workbook 代理和可选显式事务。接口和命令行参数均为提案。

## 选择依据

| 场景 | Workbook 代理 + 消息桥 | HTTP + 脚本处理器 |
| --- | --- | --- |
| 录入、查询、批量修改工作表 | 页面复用 Worksheet、Range 等熟悉的名称，使用类型提示，按按钮即可读写 | 每个表单要约定路径、请求和响应，在页面和处理器中分别维护字段 |
| “应用”同时修改多个区域 | 作者用一个事务表示用户的一次操作；单个矩形也可直接一次 `setValues` | 一个 POST 处理器也能提供同样的原子性和一次撤销 |
| 共享复杂业务规则，例如“审批订单” | 页面拥有授权范围内的读写能力，普通前端函数适合交互校验；宿主仍须执行强制规则 | 把规则集中在受信任的命名操作，页面只具有调用该操作的能力，多个界面可以共用 |
| 大量数据与跨平台集成 | 逐格跨桥会产生大量往返，需要矩形批读批写、消息尺寸限制和独立的异步类型声明 | 一次业务请求可以聚合多项数据；宿主要额外维护 HTTP 服务、身份凭据、路由和订阅 |

针对 QuickExcel 的内部 Action 和本机 CLI，两者都能使用同一 WebView 消息桥。推荐为常见表单实现一套代理。即使以后出现必须由隔离 worker 执行的命名业务操作，也可以沿同一消息桥调用，按需增加该能力。用户实际感受到的差异来自“应用”何时生效、能否一次撤销、是否会覆盖别人刚改的数据，两种传输都需要单独设计这些行为。

## 推荐接口

Action 的 `main` 登记表单后即可结束。两种入口都绑定显式传入的工作簿和稳定工作表 ID。CLI 省略输入文件时，仍可从空白工作簿开始。

```javascript
export function main(workbook, host) {
  const book = workbook ?? host.createWorkbook();
  host.ui.openForm("order", {
    title: "编辑订单", workbook: book, access: "readWrite",
    state: { sheetId: book.getActiveWorksheet().getId() }
  });
  return book;
}
```

页面从宿主提供的 `quickForm.workbook` 取得绑定对象。`getWorksheet(id)` 和 `getRange(address)` 在页面构造定位信息，真正取数、修改或提交时才跨桥并返回 Promise。代理首版提供按 ID 定位工作表、矩形值读写、事务和变更订阅。工作簿的同步脚本声明与表单的异步声明分别生成，编辑器据此给出正确的补全。

```javascript
const { workbook, state } = quickForm;
const sheet = book => book.getWorksheet(state.sheetId);

// 点击“标记已核对”。单个写方法自动提交一次。
async function markReviewed() {
  await sheet(workbook).getRange("E2").setValue("已核对");
}

// 打开编辑区时读取数据，并记下用户实际看到的版本。
async function loadOrder() {
  return await sheet(workbook).getRange("B2:C2").read();  // { values, version }
}

// 点击“应用”时传入输入值和 loadOrder 返回的版本。
async function applyOrder(quantity, price, viewedVersion) {
  await workbook.transaction(async draft => {
    await sheet(draft).getRange("B2:C2").setValues([[quantity, price]]);
    await sheet(draft).getRange("E2").setValue("已核对");
  }, { ifUnchangedSince: viewedVersion });
}
```

两个写方法在一次提交中生效，按一次撤销即可同时恢复数量、单价和核对状态。回调正常返回后 SDK 提交，抛出错误时 SDK 回滚并将错误交回按钮处理函数。DOM 输入值由页面保留到保存成功。需要自行决定何时提交的页面也可写成以下形式。

```javascript
async function applyManually(workbook, sheetId, quantity, viewedVersion) {
  const tx = await workbook.beginTransaction({ ifUnchangedSince: viewedVersion });
  try {
    const sheet = tx.workbook.getWorksheet(sheetId);
    await sheet.getRange("B2").setValue(quantity);
    await sheet.getRange("E2").setValue("已核对");
    await tx.commit();
  } catch (error) {
    try { await tx.rollback(); }
    finally { throw error; }
  }
}
```

### 提交、冲突与撤销

- **写入归属。** `workbook` 平时读取已提交内容，每个独立写方法是一个原子操作。同一窗口最多打开一个显式事务。事务期间所有草稿写入使用 `tx.workbook`，回调参数 `draft` 就是该对象。根代理仍可读取已提交状态，根代理或旧 Range 试图绕开草稿写入时返回 `TransactionActive`。这能防止另一个按钮的异步事件误入当前事务或提前写入。
- **草稿。** 开始事务时宿主捕获基线和版本，按调用顺序记录有界修改。事务内可以读到自己的写入，网格及其他读者只能看到已提交数据。某次写入失败后整份草稿不可提交，即使页面捕获了该错误。宿主按事务 ID 和序号处理消息，提交前已接纳的写入须全部完成。空提交、回滚均不新增撤销记录。
- **非模态编辑冲突。** 默认从 `beginTransaction` 开始检测版本变化。用户先读数据、填写数分钟再点“应用”时，示例的 `ifUnchangedSince` 还能覆盖此前的填写时间；独立写方法也接受同一可选条件。提交时在发布临界区重新核对，发生冲突返回 `Conflict`、报告当前版本并保留 DOM 草稿。页面显示“工作表已更新”，供用户重新读取和核对。首版按文档内容版本和相关计算结果保守校验，改动无关单元格也可能提示重读。这是简单可靠与减少误冲突之间的取舍。
- **通知和撤销。** `workbook.onChanged(listener)` 在已提交的改动、撤销、重做或计算结果更新后通知页面并返回取消订阅函数。每个有实际修改的 commit 只增加一条文档历史记录；通知可合并，页面根据版本重新取值。正在编辑的输入框保留用户草稿，避免后台刷新覆盖输入。
- **中断和重试。** 已提交事务用原事务 ID 重试 `commit()` 可查询同一结果。宿主保存有界终态并拒绝过期 ID 重放。`rollback()` 可重复调用，只清理尚未提交的数据；若提交已生效则报告该终态，之后的恢复通过文档撤销。连接中断且无法确认提交结果时 SDK 明确报告结果未知，提示重新读取，保留原始错误和草稿。回滚失败不能掩盖提交结果未知这一事实。

### 窗口寿命、权限与实现取舍

1. **窗口由宿主管理。** 内部 Action 成功提交并释放执行权后显示非模态窗口；可选模态模式只影响所属窗口的输入。浏览器处理 DOM 和表单交互，用户填写期间没有运行中的 Action。`beginTransaction()` 也只建立有界草稿，等待期间不持有文档锁、Action 执行权或 worker 租约。设置草稿大小和闲置期限，过期仅释放草稿，用户可从保留的输入重新开始。
2. **读写通过专用消息桥。** 只向已验证的表单顶层页面提供 JS SDK。宿主为每条读写验证文档、窗口代次、授权、事务身份、操作和参数。打开表单时显式授予该工作簿的读或读写能力；工作表保护、只读状态和现有单元格校验仍由宿主实施。页面不取得原生 .NET/COM 对象，也不继承 `host.fs`、fetch 授权或脚本管理能力。自定义页面加载自已登记、校验过的资源，仍需独立验证外部网络、文件访问、导航与弹窗限制。应用可沿用本地静态页面加载机制，工作簿操作无需 HTTP API。[现有消息格式](../../QuickExcel.Presentation/Web/WebMessage.cs) · [WebView2 宿主安全建议](https://learn.microsoft.com/en-us/microsoft-edge/webview2/concepts/security)
3. **复用 Core 的命令和撤销。** 当前 `ScriptWorkbookModel` 对活动 Action ID 和取消令牌做检查，长期表单需使用独立的草稿身份。可复用其私有视图和命令准备逻辑，提交通过 `DocumentSession` 的单命令发布路径。在同一临界区校验版本、权限、全部修改和历史容量。另一 Action 独占时，修改或需要独占计算的读取返回 `Busy`，保留前端输入。普通取值可以从最新已提交快照返回；公式结果尚未就绪时显式返回忙或待计算，不能把旧缓存标为最新值。事务内公式读若需重算，复用有界私有计算，在实现验证前显式报告暂不可用。不能用 `BeginAction` 探测是否空闲，因为它会取消旧工作。[事务模型](../../QuickExcel.Core/Scripting/ScriptWorkbookModel.cs) · [文档提交](../../QuickExcel.Core/Documents/DocumentSession.cs)
4. **CLI 共用窗口与 SDK。** 拟议调用为 `quickxl-cli.exe run order.js --ui gui --form order=order.html --out result.xlsx`。CLI 宿主持有绑定的工作簿，页面提交更新作业中的文档。点击“完成任务”才按 CLI 输出规则发布文件，有未提交的显式事务时先要求用户提交或放弃。取消作业时跳过待发布的主输出。桌面关闭表单则保留此前已提交的改动，当前草稿随窗口释放。两种入口在文档关闭、撤权、源码变动或页面代次失效时都撤销旧代理。[CLI 契约](89-headless-xlsx-automation-plan.md)

授权给页面的每个写方法都可由其 JS 调用，隐藏按钮无法约束页面代码。普通订单录入可以把读写范围进一步限定为指定工作表或区域；必须强制验证审批身份、状态流转的流程应只开放相应的命名业务操作，并在受信任端校验。宿主应对每窗在途消息、每轮单元格数、累计草稿字节和请求速率设限；批量读写用矩形方法，避免逐格往返。

**首版定向验收。** 在桌面和 CLI 用同一页面验证单次自动提交、两处修改一次撤销及重做、第二笔改动失败时零写入、读到自己的写入而网格仍显示原值、两个异步按钮不串入同一事务、表单加载后网格改值产生冲突、普通 Action 与表单互不抢占，以及提交回执丢失时不重复写入。另测关闭窗口释放草稿、CLI 发布最终版本、超大请求和不可用平台明确报错。此工作属于拟议实现。

## 备选方案记录 · HTTP 和脚本处理器

下列接口与验收描述保留用于比较这一备选设计。它让模块导出的 `onFormRequest` 处理页面 HTTP 请求，适合业务规则集中在脚本后端的场合。

### 数量编辑器示例

将下面的 `quantity.html` 以表单 ID `quantity` 加入工作簿，在 v4 Actions 角色的模块中写入以下代码。同一模块也可保存为外部 `quantity.js`。示例记住打开时的工作表 ID，以 A1 为订购数量。用户切换工作表后，表单仍编辑原表。

```javascript
export function main(workbook, host) {
  const book = workbook ?? host.createWorkbook();
  host.ui.openForm("quantity", {
    workbook: book,
    title: "编辑订购数量",
    state: { sheetId: book.getActiveWorksheet().getId() }
  });
  return book;
}

export function onFormRequest(book, request) {
  const sheet = book.getWorksheet(request.state.sheetId);
  if (!sheet) return { status: 404, body: { message: "原工作表已删除" } };
  const cell = sheet.getRange("A1");
  if (request.path === "/quantity" && request.method === "GET") {
    return { body: { quantity: cell.getValue() } };
  }
  if (request.path === "/quantity" && request.method === "POST") {
    const n = request.body?.quantity;
    if (!Number.isSafeInteger(n) || n < 1 || n > 500) {
      return { status: 422, body: { message: "请输入 1 至 500 的整数" } };
    }
    cell.setValue(n);
    return { body: { quantity: n } };
  }
  return { status: 404, body: { message: "未知操作" } };
}
```

页面拥有普通 DOM 和浏览器事件。这里用原生 `fetch` 展示读写，用 SDK 的 `onChanged` 订阅工作簿变化。输入中的草稿保留到用户提交或主动重载；遇到冲突时显示提示，用户可核对新值后再改。

```html
<!doctype html>
<html lang="zh-CN">
<meta charset="utf-8">
<title>订购数量</title>
<style>body { font: 1rem system-ui; margin: 1.5rem } input { width: 6em }</style>
<form id="editor">
  <label>数量 <input id="qty" type="number" min="1" max="500" required></label>
  <button id="apply" disabled>应用</button>
</form>
<p><button id="reload">读取工作表的当前值</button></p>
<output id="status" aria-live="polite"></output>
<script type="module">
  const qty = document.querySelector("#qty"), status = document.querySelector("#status");
  const apply = document.querySelector("#apply");
  const headers = quickForm.headers(); // 本窗口的请求凭据，由 QuickExcel 注入
  let etag, dirty = false, busy = false, refreshPending = false, generation = 0;
  qty.oninput = () => { dirty = true; generation++; };
  async function read() {
    const id = ++generation;
    const r = await fetch("./api/quantity", { headers });
    const data = await r.json();
    if (id !== generation || busy) return;
    if (!r.ok) { status.textContent = data.message; return; }
    qty.value = data.quantity === "" ? "" : String(data.quantity);
    etag = r.headers.get("ETag");
    dirty = false;
    apply.disabled = false;
    status.textContent = "已读取当前数量";
  }
  function report(e) { status.textContent = String(e.message ?? e); }
  document.querySelector("#reload").onclick = () => { if (!busy) read().catch(report); };
  document.querySelector("#editor").onsubmit = async e => {
    e.preventDefault();
    if (busy || !etag) return;
    busy = true; apply.disabled = qty.disabled = true; generation++;
    try {
      const r = await fetch("./api/quantity", {
        method: "POST",
        headers: { ...headers, "Content-Type": "application/json", "If-Match": etag,
                   "Idempotency-Key": quickForm.nextWriteId() },
        body: JSON.stringify({ quantity: qty.valueAsNumber })
      });
      const data = await r.json();
      if (!r.ok) { status.textContent = data.message; return; }
      etag = r.headers.get("ETag"); dirty = false;
      status.textContent = "已写入工作表";
    } catch (error) { report(error); }
    finally {
      busy = false; apply.disabled = qty.disabled = false;
      if (refreshPending) { refreshPending = false; changed(); }
    }
  };
  const changed = () => {
    if (busy) { refreshPending = true; return; }
    if (dirty) status.textContent = "工作表已有变化，可重新读取后核对";
    else read().catch(report);
  };
  quickForm.onChanged(changed);
  read().catch(report);
</script>
</html>
```

两种入口都按稳定的工作簿和工作表身份定位数据。重命名原表后仍可编辑；删除原表得到 404。表单可将控件、样式及联动函数直接写在 HTML 中。页面自己的即时计算在浏览器完成，需要最新工作簿值或产生持久修改时再调用后端。

### HTTP 方案的窗口与脚本生命周期

- `host.ui.openForm(id, { workbook, title, state? })` 是 v4 用户 Action 专用的同步登记操作，返回 `void`。模块顶层、初始化、Events、UDF、调试控制台和表单请求处理器均无权打开窗口。宿主检查资源、工作簿归属和 UI 可用性，等入口成功提交且释放本次执行权后才显示并接收请求。入口失败则释放预留资源；显示阶段的故障单独报告。
- `mode` 默认为 `"modeless"`。桌面端可以在窗口间切换、编辑单元格和撤销。需要用户先完成填写时可选择 `"modal"`，仅禁用所属文档窗口的输入，两种模式采用相同的脚本生命周期。每个文档首版同时保留一个表单，再次打开同一实例将其前置，打开其他表单返回 `Locked`。关闭表单不关闭工作簿。关闭或替换文档、撤销脚本授权、修改模块或页面源码，立即关闭对应表单并取消在途工作。
- 窗口归桌面文档或 CLI 作业所有，绑定文档会话、脚本授权及源码修订，并保存表单 ID、目标和有界的 JSON 初始状态。打开窗口的那轮 Action 结束后，其操作 ID、事务、取消令牌和工作簿句柄都随之到期。每次请求重新取得工作簿对象。Windows/macOS 可以复用空闲的隔离上下文，脚本侧跨请求需要的数据应显式保存在文档、窗口状态或前端草稿中。
- 桌面上的“应用”成功即提交，一次写请求产生的所有工作簿修改可以一次撤销。关闭窗口会舍弃页面尚未提交的输入。要实现“填写后统一确定”，前端可在 DOM 中暂存多项编辑，最后一次 POST 提交整批修改。编辑期间不占用工作簿事务或长期挂起 Action。[事务与上下文](77-udf-context-isolation-and-transaction-calculation.md)

#### 执行时限与同一文档的互斥

| 用户所见 | 宿主工作 | 脚本执行权 |
| --- | --- | --- |
| 点击 Action 打开表单 | `main` 登记窗口并返回，宿主完成该轮提交 | 入口占用一轮 |
| 窗口开着，用户填写了半小时 | WebView 处理键盘与界面联动，宿主监听 HTTP 和文档变更 | 空闲，可以运行另一个 Action |
| 另一个 Action 正忙，页面请求 A1 | 宿主立即返回 `503 Busy` 和 `Retry-After`，页面保留输入 | 当前 Action 继续，表单请求尚未开始 |
| 稍后页面重新读取或点“应用” | 宿主接纳请求并调用一次 `onFormRequest`，读取完成或写入提交后归还执行权 | 该回调独占一轮 |

**接纳要早于启动。** 当前 `DocumentSession.BeginActionCore` 会推进计算代次并取消上一项工作。worker 的互斥检查发生得更晚。如果在 HTTP 路由里直接调用 `RunAction` 来试探是否空闲，一个 GET 就可能取消用户正在运行的 Action。实现时应在文档会话内为表单新增“仅在空闲时开始”的原子入口，与普通 Action、事件、控制台和独占计算的启动协调。在同一临界区检查占用及授权、取得执行权、捕获本轮版本，避免先读一个“空闲”标志再启动。繁忙时在分配操作 ID、改代次、占用幂等编号之前返回。执行权覆盖回调和提交，在成功、异常或取消的清理路径归还。普通脚本在回调期间按同一规则串行，网格编辑仍可按文档原有规则使在途的旧版本失效。[现有 Action 入口](../../QuickExcel.Core/Documents/DocumentSession.cs) · [现有 worker 互斥](../../QuickExcel.Infrastructure/Scripting/SharedScriptWorkers.cs)

**计时只覆盖执行轮次。** 开窗入口和每次获准执行的回调分别使用当前用户 Action 的执行时限，默认 10 秒；原生 JS 单次操作看门狗和平台上限照常适用。脚本作者没有跨请求挂起并等待下一次点击的调用栈。单次业务处理超时，丢弃该请求的未提交修改；如果因此丢失已初始化的脚本上下文，关闭绑定窗口，需由用户重新应用脚本。空闲等待、长轮询和 CLI 等待“完成任务”均由宿主负责。CLI 保持作业进程和文档会话，进入等待前已释放入口 Action。[时间配置](../../QuickExcel.Core/Scripting/ScriptNetworkOptions.cs) · [worker 轮次](../../QuickExcel.Infrastructure/Scripting/ScriptWorkerRuntimeFactory.cs)

### 表单专用 HTTP 服务

HTTP 服务属于当前桌面或 CLI 宿主。宿主在本机回环地址的随机端口上为窗口分配独立来源和一次性实例标识，内存中供应页面。页面用相对 URL 调用同源服务。隔离 worker 只通过已有宿主 IPC 接收经过校验的请求，不创建套接字。脚本可调用的业务端点统一位于 `./api/` 下。

| 通道 | 契约 |
| --- | --- |
| `GET ./api/<path>` | 在同一已提交版本读取一致的工作簿视图。宿主提供只读对象，并在模型边界拒绝写入。响应附带该次读取的强 ETag。|
| `POST ./api/<path>` | JSON 数据或业务指令，由绑定模块的 `onFormRequest` 处理。要求 `If-Match` 和请求唯一键。宿主先校验版本，然后在提交点再次检查。2xx 且响应可序列化才提交；处理器返回 4xx、抛错、超时或提交竞争失败均丢弃整个草稿。|
| `GET ./changes?after=<cursor>` | 宿主持有的可取消长轮询。工作表编辑、撤销/重做、可见计算结果变化或表单写入触发失效通知。宿主在返回时提供新游标，SDK 的 `onChanged` 负责续订；游标过期返回全量刷新标记。等待期间不占用 worker。|

**请求与返回值。** `onFormRequest(book, request)` 是绑定 Action 模块上的命名导出。宿主按打开窗口时确定的模块调用一次，不重新调用 `main` 或初始化。请求含 `formId`、大写 `method`、去掉 `/api` 前缀的 `path`、有界查询参数、JSON `body` 和 `state` 副本。凭据和原始请求头由宿主处理。处理器返回 `{ status?, body }`，默认 200。仅允许约定的 2xx/4xx 状态和 JSON 值；重定向、自设响应头和可执行响应均由宿主拒绝。读取和写入均沿用脚本授权；首版处理器只开放绑定工作簿的模型能力，文件发布、网络、主输出选择和再开窗口只在已有入口的权限规则内可用。

**并发。** ETag 由宿主按文档版本及可见计算结果生成，用户即使把一个值改回原值也会推进版本。缺少版本返回 428，版本冲突返回 412，页面保留草稿并让用户重新读取。读刷新遇到 Busy 可以合并重试；重送同一次写操作须沿用原编号和版本。HTTP 线程和 UI 线程均不在持有文档锁时等待对方。变更通知在提交成功、文档版本可读之后发布，相邻通知可合并。“清除筛选”“应用折扣”等业务指令各自对应一个作者定义的 POST 路由。

**后端通知前端。** 除了变更通知，POST 处理器还可在返回值中附带 `messages: [{ type: "order.saved", payload: { quantity: n } }]`。宿主在提交后经同一长轮询通道发给本窗口；页面用 `quickForm.onMessage("order.saved", fn)` 决定怎样提示、切换视图或重载数据。SDK 按事件序号去重，游标落后太多时触发重新读取。消息只用于界面反馈，持久业务结果应能通过 GET 重新取得。

**重试与关闭。** SDK 为每个窗口生成单调递增的写入编号。宿主按序接纳写入，在执行前记录编号，缓存最近一批响应及请求摘要。重复编号先查缓存再检查 ETag，相同请求可取回原结果；复用编号改变内容、或编号早于已保留的记录，均返回 409 并要求重新读取。宿主在窗口生命周期内保留最高已接纳编号，即使旧响应被淘汰也不会再次执行旧指令。网络断开后可复用原编号核对，或重新 GET。窗口关闭或撤权后拒绝新请求，取消尚未提交的请求，丢弃迟到响应。已提交的写入仍可在桌面撤销。

### HTTP 方案的 CLI 运行方式

```powershell
quickxl-cli.exe run quantity.js --ui gui --form quantity=quantity.html --out result.xlsx
```

- `--ui gui` 显式启用图形表单；`--form <id>=<文件.html>` 可重复，文件相对调用目录解析。CLI 启动时读取并固定明确列出的页面，将其纳入作业输入路径保护。仅传文件参数不授予弹窗权。省略 `--ui gui` 的既有任务继续无窗口执行，脚本实际请求表单时才以 `InteractionRequired` 失败，退出码 1。请求 GUI 但没有可交互的用户桌面，启动检查以配置错误退出 2。
- CLI 继续执行一个外部 JS/TS 入口。GUI 模式只启动与桌面共用的表单窗口和消息循环；作业执行在后台，stdout、stderr、JSONL 和 Ctrl+C 处理仍由原 CLI 持有。工作表修改回传后，CLI 保留作业的私有文档会话，直至用户在宿主窗口选择“完成任务”或“取消任务”。
- 需要主输入时向命令添加 `--input template.xlsx`。省略输入时仍调用 `main(null, host)`。此时 `openForm` 可显式绑定本轮 `host.createWorkbook()` 创建的工作簿，入口成功后由宿主接管其快照作为本次作业的活文档，后端回调每次取得新的工作簿对象。首版每作业一个绑定目标。声明 `--out` 时让 `main` 返回同一工作簿；若显式选择了另一主工作簿则报配置冲突，避免保存错误的副本。
- “完成任务”停止接收写请求，等待已接纳请求结算，再对绑定工作簿的最终版本计算并原子发布 `--out`。已有显式 `book.saveAs("name.xlsx")` 仍选择调用时的快照，并按现有规则优先。没有主输出参数或显式快照时可正常完成。CLI 的关闭按钮、“取消任务”、Ctrl+C 均终止作业并跳过待发布主输出，退出 3；入口已经发布的外部文件或已发送的 HTTP 请求沿用既有副作用语义。窗口或渲染进程异常退出记为运行失败 1。[CLI 发布与退出码](89-headless-xlsx-automation-plan.md)

### HTTP 方案的页面来源与隔离

- 首版表单资源是一份自包含 UTF-8 HTML，作者直接编写内联 CSS 和 JS。工作簿脚本编辑器提供“添加表单”、源码编辑和资源 ID；预览使用隔离表单窗口和模拟数据，运行已授权 Action 才能连接实际工作簿。CLI 只装入显式 `--form` 文件。接口按 ID 引用冻结资源，页面路径、URL、单元格内容和虚拟文件均不能直接作为可执行源码入口。
- XLSQ 新增必需能力 `script-forms` 和带 ID、规范路径、SHA-256 的表单清单。脚本签名、信任指纹和修订计算覆盖表单 ID 及内容。更改页面与更改 JS 源码采用相同的撤权和重新签名规则；没有表单的既有签名保持原有签名字节。CLI 输出 XLSX 时和临时外部 Action 一起剥离绑定的页面。首版建议最多 16 份资源，模块和 HTML 合计沿用 1 MiB 源码预算。[现有签名](20-script-signatures.md) · [模块契约](12-m4-modules.md)
- 表单使用专用 WebView，原生标题栏显示工作簿和 Action 身份。浏览器执行作者的页面代码，JSC 继续在隔离 worker 中执行工作簿逻辑。页面只接收当前窗口的 HTTP 凭据和显式传输的 JSON；不给页面注入 `workbook`、`host`、通用 .NET 对象或已有编辑器消息桥。页面没有打开文件、下载、打开外链、启用设备或复用编辑器登录态的权限。用户数据作为 JSON/text 传递，与 HTML 源分开。[现有 Web 组件](65-avalonia-web-components.md) · [WebView2 宿主安全建议](https://learn.microsoft.com/en-us/microsoft-edge/webview2/concepts/security)
- 服务仅监听 `127.0.0.1`，限制本次 Host、方法、资源路径和内容类型。首次 HTML 导航由宿主附加一次性请求头，服务验证后才交付作者源码。宿主只对这次已验证的顶层页面提供 `quickForm` SDK，`headers()` 返回本窗口的业务请求头。业务请求及长轮询均须提交高熵凭据，写请求另核对 Origin。拒绝跨源预检，凭据不进 URL、报告或日志。静态资源采用精确白名单和禁止缓存响应，提交数据不出现在查询字符串。资源服务和业务路由与 Monaco/PDF 原点隔离。
- 专用页面响应设置 CSP，仅允许自身 API 连接、内联页面代码和样式；同时由平台层限制外部请求、导航、弹窗、文件选择/拖放、下载、WebRTC 和持久浏览器存储。Windows 原型须验证浏览器进程的实际出站能力及本机文件访问。发现平台拦截覆盖不全时，应采用受限的独立渲染进程，验证通过后才在该平台启用。页面网络能力与 Action 的 `--allow-host` / `--safe-scope` 分开。[WebView2 请求拦截机制及限制](https://learn.microsoft.com/en-us/microsoft-edge/webview2/how-to/webresourcerequested)
- 建议单个请求或响应 JSON 最多 64 KiB、嵌套最多 16 层；每窗口同时一个后端请求、一个变更订阅，另设请求速率上限和有界的幂等响应缓存。每次回调使用现有 Action 时间预算和 JSC 单次操作看门狗。窗口等待用户时没有活跃脚本轮次，Linux 五秒 OS 生命周期继续有效；页面自身的 JS 卡死由宿主侧失联检测和独立的原生关闭入口处理。服务关闭时注销凭据、订阅和窗口资源。[脚本执行与网络预算](85-script-fetch-and-network.md)

### HTTP 方案的接入位置与验收

| 范围 | 实施点与定向验收 |
| --- | --- |
| 执行互斥与时限 | 在高于 Action 默认时限的空闲等待后运行普通 Action，再向表单发 GET/POST。使用同步屏障覆盖普通 Action 与表单请求同时到达，验证最多一轮执行，Busy 在改变代次前返回，在途 Action 可正常提交。单独验证回调超时回滚、窗口关闭释放订阅与 CLI 等待期间执行权空闲。|
| 脚本与存储 | 在 ApiGen 手写扩展源添加 API；在 Action 模块约定处理器导出，更新 worker 请求类型与源生成 JSON，版本化现有 IPC 14 的扩展。验证旧工作簿、表单签名失效、保存重开及 CLI 主输出。|
| 事务与会话 | 为表单请求开短事务，接入文档版本、撤权和通知。检验 GET 的写入拒绝、POST 先写后返回 422 的完整回滚、一次撤销、桌面改格冲突、重复 POST、提交与关闭同时发生。|
| 窗口与服务 | 先在 Windows x64 用一个真实页面验证 JS 事件、fetch 往返、失效通知、中文输入、键盘焦点、窗口不阻挡网格和宿主可关闭失联页面。验证其他本地进程/页面缺少凭据时被拒绝，以及资源无法取得外部网络或本机文件。|
| 两入口集成 | 用文中同一 JS 与 HTML，分别运行 XLSQ 内部 Action 和真实 CLI + Native AOT worker。桌面依次验证修改 A1、用户改格、表单读取新值、撤销；CLI 验证无输入创建、带输入、完成发布最终值、取消无主输出、无 GUI 参数立即失败，以及 CLI 不占用 stdin。|

Windows 原型优先验证自定义页面隔离和 CLI 消息循环，随后实现共同的 HTTP/事务契约。macOS 桌面需用其原生 WebView 验证相同限制；Linux 的回调还需在既有 worker 生命周期内完成。本文记录设计，两种入口的运行验收属于后续实现。
