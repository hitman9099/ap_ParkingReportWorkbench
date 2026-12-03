# 停车报表工作台 · 工程交接

## 第一次接手

停车报表工作台是 Windows x64 免安装应用。Electron 管理界面与任务，Python 工作程序通过 Scrapling／Patchright 查询两个停车平台，以 openpyxl 和 lxml 生成并核验 Excel。

1. 阅读 [AGENTS.md](../AGENTS.md)，在项目根目录核对工作区与远端。2026-12-03 的交接基线为 GitHub `main` 上的 `ad29a0d`，包含双平台、智慧停车限流控制和「已运营停车场台账2」名称。继续开发时以实际取到的提交为准。[工程仓库](https://github.com/hitman9099/ap_ParkingReportWorkbench)
2. 在 Windows x64 上准备 Git、Python 3.13 x64、Node.js 24 和 npm，按 [README 的构建步骤](../README.md#从源码构建) 克隆并安装依赖。仓库根目录使用 `.venv`，Electron 依赖安装在 `desktop`。默认产物为 `desktop/dist/ANPING.exe`。
3. 开始改代码前，至少运行 [开发检查](#开发与验收) 中的测试。验证界面时可用隔离配置启动；核验报表时先用合成数据。真实账号由用户在官方页面授权，平台操作按本次任务的授权范围执行。
4. 接手未完成任务时，先找到对应的历史项和输出目录，按 [已有任务排查顺序](#已有任务排查顺序) 读取证据。选择「继续未完成」会使用同一统计条件；需要改变条件时新建任务。

当前源码的版本字段为 **v1.2.1**，位于 `desktop/package.json` 和 `desktop/package-lock.json`。源码提交、Windows 便携包、真实平台验收和 GitHub Release 各自有独立的验收记录。 [已发布的 v1.0.6 便携版](https://github.com/hitman9099/ap_ParkingReportWorkbench/releases/tag/v1.0.6)

```powershell
git status --short --branch
git log -4 --oneline --decorate
git ls-remote origin refs/heads/main
```

## 业务入口与统计口径

正常入口为 Electron 侧栏 → `preload.cjs` → `main.cjs` → `desktop/worker/main.py` → 平台查询 → 报表核验 → 台账副本。

| 界面名称 | 持久化业务标识 | 输入与写入范围 |
| --- | --- | --- |
| 已运营停车场台账 | `operated` | 台账、首尾日期和输出目录。更新月总停车时长并生成核对页。 |
| 已运营停车场台账2 | `unfilled` | 另需同一统计期间的月租明细。核验时长、日均停车量、月租车数、过饱和和收入，沿用泊位利用率公式。 |

历史记录和续跑使用业务标识。界面名称更新后，原有 `unfilled` 任务仍可从「已运营停车场台账2」筛出。

| 项目 | 利民停车管理平台 | 智慧停车 |
| --- | --- | --- |
| 车场范围 | 普通台账地块，经项目编号、规范化名称或经核实的别名确认。 | 北街建行门前路外停车场、通州区西门绿洲路外停车场、通州区梨园中路路外停车场。 |
| 日期和通道 | 含首尾日期，出入状态留空，每个入场通道单独查询。按记录状态核验入场或出场时间。 | 含首尾日期，按入场时间筛选，出入状态为全部。每个入场通道按至多 16 天分段。 |
| 月总停车时长 | 累加可解析的出场停车时长。 | 累加符合入场时间条件且可解析的页面停车时长。 |
| 台账2日均停车量 | 平台查询总条数 ÷ 含首尾的统计天数，入场和出场均计入。 | 月总停车时长（小时）÷ 30。 |
| 台账2临停金额 | 「电子支付账单」的临停交易金额。 | 「收费日报」的实收金额，按至多 32 天分段。 |

两套时长均换算成小时并显示两位小数。台账2的过饱和以未舍入的日均值与规划车位数比较；收入为临停金额加月租金额，预算为实收的 80%。月租人数、金额及临停数据分别核验，缺项在副本中保留相关字段的原值并记录原因。

## 代码导航

| 任务 | 入口 |
| --- | --- |
| 改窗口、表单、日志、结果弹窗和历史记录 | [`desktop/src/renderer/`](../desktop/src/renderer/) 中的 HTML、CSS 和 `renderer.js`。保留工作区宽窄布局、历史导航和终态提示。 |
| 改任务按钮、状态流转、续跑、取消、输出目录和历史 | [`desktop/src/main.cjs`](../desktop/src/main.cjs) 的 `registerIPC`、`launchJob`、`applyResult`、`recoverHistoryItem`。IPC 由 [`preload.cjs`](../desktop/src/preload.cjs) 暴露。 |
| 改会话验证、车场并行、状态事件和落盘 | [`desktop/worker/main.py`](../desktop/worker/main.py) 的 `verify`、`run`、`export_with_sessions`、`process_queue` 和 `publish_result`。标准输出是 UTF-8 JSON Lines 事件。 |
| 查找认证、验证窗口和本地会话恢复 | [`desktop/worker/session.py`](../desktop/worker/session.py)、[`parking_scrapling_session.py`](../parking_scrapling_session.py)。 |
| 改智慧停车的三个指定车场、分段和收费日报 | [`desktop/worker/cxyun.py`](../desktop/worker/cxyun.py) 与 [`desktop/worker/main.py`](../desktop/worker/main.py) 中的 `export_cxyun`。明细按入场日期校核，工作簿格式由 `parking_channel_report.py` 和 `ledger.py` 管理。 |
| 改平台目录和车场匹配 | [`parking_batch.py`](../parking_batch.py) 的 `read_catalog`、`resolve_roster`，以及 [`parking_batch_match.py`](../parking_batch_match.py) 的 `match_catalog`、`search_keywords`。桌面的已确认别名在 `desktop/worker/main.py` 的 `ALIASES`。 |
| 改通道筛选、提交、下载和平台等待 | [`parking_channel_batch.py`](../parking_channel_batch.py) 的 `process_park`、`read_channels`、`query_channel`，以及 [`parking_export.py`](../parking_export.py) 的 `export_park`、`wait_for_report`。 |
| 改「已运营停车场台账2」的临停交易金额与月租 | [`desktop/worker/billing.py`](../desktop/worker/billing.py) 的 `read_temporary_amount`，以及 [`desktop/worker/ledger.py`](../desktop/worker/ledger.py) 的 `read_rent`、`_write_unfilled`。 |
| 改报表校核、分钟换算、异常明细及公式保留 | [`parking_workbook.py`](../parking_workbook.py)、[`parking_channel_report.py`](../parking_channel_report.py) 和 [`desktop/worker/ledger.py`](../desktop/worker/ledger.py)。 |
| 依赖、版本和打包 | [`requirements-build.txt`](../requirements-build.txt)、[`desktop/package.json`](../desktop/package.json)、[`desktop/package-lock.json`](../desktop/package-lock.json)、[`desktop/build.ps1`](../desktop/build.ps1)。 |

`parking_batch.py`、`parking_export.py` 的独立命令保留旧的出场口径和默认日期。`parking_channel_batch.py` 的独立命令仍从 TXT 名单读取地块。桌面流程从界面传入 Excel 台账和日期，复用共用模块的函数。新增桌面能力时需验证 `desktop/worker/main.py run --request` 入口。

工作程序请求由 Electron 写成临时 JSON。必需字段为 `ledger`、`outputDir`、`profile`、`start`、`end`，可带 `workers`、`browser`、`cancelFile`、`business`。日期采用 `YYYY-MM-DD`，输出目录须已存在，取消标记须位于任务目录。`unfilled` 另需 `rent` 指向月租明细，缺少业务标识的请求和旧历史按 `operated` 处理。进度和结果由 `progress`、`issues`、`log`、`auth`、`result` 等 UTF-8 JSON Lines 事件传回界面。新增 IPC 时须核对 preload 暴露接口、主进程对本地页面来源的校验和任务文件路径范围。

## 业务流程和边界

1. **验证会话。** 「验证浏览器」分别核对两个平台的目录权限。利民的项目管理菜单可能在拒绝过期会话前短暂出现，须等待实际目录响应成功。返回 401、1102 或跳回登录时，核对对应平台的状态。需要登录时由用户在官方页面完成验证。导出使用 Scrapling 后台会话，快照由 Windows DPAPI 保护。
2. **读取台账并匹配。** 台账须恰有一张可见工作表在前 100 行内含 `地块名称` 和 `月总停车时长（小时）` 同行表头，地块名称须为唯一文本。可附同行的 `项目编号` 或 `项目编码` 列。项目目录按编号、规范化名称和已核实别名确认对应关系，同任务续跑也会参考已核验编号。简称和关键词用来查找候选，自动确认仍需明确编号或可信的名称对应。任务明细及台账记录搜索词、候选名称与编号、冲突或查询失败原因。
3. **查询通道并取得明细。** 利民路径为「项目管理 → 项目/编码 → 车场 → 记录查询 → 车辆进出记录」，从「报表汇总 → 报表导出下载」下载。智慧停车路径为「车场管理 → 报表查询 → 车辆进出记录」，按通道保存页面查询结果。日期统一覆盖首日 `00:00:00` 至末日 `23:59:59`，零条通道也写入核对结果。
4. **核验并生成工作簿。** 核对项目、通道、日期和条数，再按对应平台的时长口径汇总。利民的出场记录若缺少入场时间或时间差异常，仍按可解析的报表时长累计，并记录该问题。智慧停车核验的是入场时间，出场时间可以落在统计范围之外。
5. **完成或待核对。** 地块所有通道通过核验或查询为零，且目标格没有公式时，才写入该地块。其余格保留原值或公式。在副本的「车场查找与导出」「最终汇总」中标明关键词匹配、失败原因、源台账公式问题及需核对的异常。完整的车辆明细在通道汇总工作簿中。

`_duplicate_group` 将相同订单号作为复核线索。只有项目、车牌、入场时间、出入场通道一致且各行都有有效出场记录时，才建议保留最晚出场并列出拟扣减分钟。汇总主值保留原报表口径。调整扣减规则属于业务口径变更，须有用户依据。

日均停车量以通道核对表及明细实际行数为依据，每个通道只计一次。月租和临停收入均接受显式零值，平台查询失败保留失败状态。

## 任务、续跑与性能

- 新建任务会清除上次的台账、日期、任务结果和日志显示，保留输出目录与并行数偏好。单日以日期、多日以 `开始至结束` 建新目录，同范围重复任务创建 `_02` 等新路径。历史续跑保留原台账、日期和任务目录，校验名单和查询范围后复用已核验通道。新输出文件加 `_续跑`、`_续跑_02` 等后缀。
- 共享项目目录每次任务读取一次，并对照平台总数核验。待核对地块最多补查一个已知编号和两个简称或关键词，编号确认后结束补查。任务内复用相同搜索词的结果，包括已核验的空结果。逐页读取有明确上限，分页不完整按查询失败处理。查找请求计入 `请求统计*.json`。导出车场并发上限为 4，队列只分发尚待处理的车场。辅助会话采用独立 Chromium 配置并顺序启动，同一车场各通道串行。辅助会话启动失败时，剩余正常会话继续，单个会话连续两处导出失败后会停止消费队列。
- 「已运营停车场台账2」一次读取月租文件，并在每个待查车场的现有页面查询电子支付账单。平台初始化账单页面会自动加载，应用只提交一次明确筛选的账单请求，不逐页读取或轮询。查询等待上限 15 秒，核验平台的交易金额与交易笔数卡片和本次查询响应。持久化每个车场的已核验金额与状态，同范围同项目续跑只重查待核对账单。中途错误独立记录，通道任务继续执行。线上请求和峰值纳入 `请求统计*.json`。
- 报表任务用车场、日期、状态和入场通道计算 `.pending` 键，提交前落盘。续跑优先找原提交，按车场、提交时间和已知报表 ID 区分候选。报表页先读现状，随后按 4、8、16、24、24 秒延迟至多刷新五次，单次等待上限 120 秒，离开页面时立即停止。条数不符时最多重新查询一次，核对后继续处理原报表任务。多份候选无法唯一匹配时保留失败及原因。一般查询或提交等待 15 秒，下载等待 45 秒。下载先用临时文件校验，再保存正式原始报表。
- 查看进度时优先读任务目录的 `入场通道导出进度.json`。结果保存在 `任务结果.json`，启动时由 Electron 用它恢复未正常刷新到历史的终态。`partial` 显示为「已完成（有问题）」，可以和已完成车场数同时查看；`error`、`cancelled` 分别表示失败和停止。只有历史提示可续跑时才续跑。取消通过当前任务的标记在检查点生效，已保存的结果可继续使用。
- 性能证据以 `请求统计*.json` 为准。`workersRequested` 是配置，`workers` 是实际处理过车场的线程数，`parksPeak` 是车场并行峰值；`http`／`api` 与 `httpPeak`／`apiPeak` 为浏览器监听到的平台请求数和峰值，`elapsedSeconds` 包含平台阶段，`totalElapsedSeconds` 还包含本地 Excel 汇总。这些字段不包含平台数据库计数。需要比较速度时使用相同账号权限、日期、车场和通道，分开运行、独立目录，核对最终结果一致后再比较。保持现有正式任务独立运行，并注明未测的线上多人负载、SQL 和缓存数据。

## 常见问题定位

| 现象 | 优先检查 |
| --- | --- |
| 新建页显示上次任务 | `new-export` IPC 是否清空当前任务，`renderer.js` 是否仍将历史快照赋给新建页。分别测试首次启动、在新建页再点新建、历史页新建和主动续跑。 |
| 登录后仍要求验证 | 看窗口是否出现「项目管理」、当前服务商页面是否正常、后台能否恢复标签页状态。使用界面的验证入口，保留用户的真实配置，离线测试用隔离配置。 |
| 智慧停车显示「平台限流待续」 | 先查看任务的 `pausedUntil` 和界面的最早续跑时间。冷却期内续跑不会向智慧停车发请求，已核验车场仍可复用。达到界面时间后，再按本次授权继续。 |
| 进度百分比不动或部分完成 | 同时看进度清单修改时间、任务日志及明细、`任务结果.json`。区分仍在等待平台、正在汇总、任务已停止和已完成但有问题。 |
| 车场未找到或匹配歧义 | 打开「车场查找与导出」或「最终汇总」核对实际搜索词、候选名称和编码。沿 `resolve_roster` 检查目录覆盖、空结果、方位或场号冲突及平台查询失败。已通过核验的名称和编号可补入 `ALIASES`。 |
| 通道条数不一致或报表生成超时 | 使用核对表、原始报表和 `.pending` 查明待生成、歧义或范围不符。用「继续未完成」复查原任务。 |
| 台账总时长和预期不同 | 先看该地块各通道是否通过核验，再对照「最终汇总」的未计入行、重复订单建议和未更新地块原值。用原始台账对照写入副本。 |

### 已有任务排查顺序

从历史记录的「打开目录」进入对应任务，按下面顺序核对。

| 读取对象 | 核对内容 |
| --- | --- |
| `任务结果.json` | 实际终态、可否续跑、产物位置、完成数和问题列表。历史恢复以此为依据。 |
| `入场通道导出进度.json` | `scope`、名单、来源平台、项目和通道标识、核验状态、原始报表路径及账单状态。 |
| `请求统计*.json` | 平台请求数、耗时、并行度、智慧停车限流次数和冷却截止时间。比较时使用同一查询范围和相同计数口径。 |
| 通道核对表及台账副本 | 对照各通道查询与核验条数，再读「最终汇总」「车场查找与导出」。涉及智慧停车时继续核对「智慧停车分段核对」中的日期、通道和实收来源。 |
| `.pending/` | 利民已提交、待核对的报表线索。下载失败时优先用原提交续跑。 |

运行配置在 `%APPDATA%\ParkingReportWorkbench\settings.json`，包含历史和偏好。平台会话放在同一目录下的 `browser`，智慧停车使用 `browser\cxyun`，其中 `report-cooldown.json` 以 Unix 时间戳记录冷却截止时间。任务产物以历史记录里的输出路径为准。账号、会话、车牌、业务 Excel、原始报表和任务输出均在本机使用。

## 智慧停车查询

- 一个验证按钮发送两套独立的 `auth` 状态，智慧停车事件带 `platform: "cxyun"`。在官方 HTTPS 窗口手动完成验证，随后于后台用车场目录确认权限。两套会话分别保存，智慧停车快照位于 `browser/cxyun`，由 Windows DPAPI 保护。单个平台验证失败时，另一个已验证平台的工作可继续。
- `cxyun.SITES` 定义三个指定车场。按当前账号可访问的目录确认名称，匹配失败时记录原因。智慧停车的项目标识使用 `CXYUN-` 前缀区分来源。
- 每任务读取一次智慧停车所属车场目录并复用，处理到每个车场时查询一次入场通道。车辆进出记录按 16 天分段，每通道逐页读取，页大小 100，每段至多 1,000 页，核验页总数、停车记录号、车场、通道和入场时间。续跑复用已通过校核的通道工作簿；失败通道从首段重新核对。
- 「已运营停车场台账2」每车场每 32 天分段查询一次收费日报，校核车场和日期并累加「实收金额」。保留已通过的分段金额，续跑仅查缺段。每段收费日报的核验条数指日报日期行数。
- 智慧停车目录、通道、车辆分页和收费日报共用串行请求节奏。每个请求结束后至少等待 2 秒，单请求最多等待 16 秒。遇到明确限流时，保存截止时间并暂停 60 秒，整次任务最多重试一次，之后请求间隔至少 5 秒。若平台的 `Retry-After` 超过 60 秒，本轮直接暂停。再次限流时停止这一平台的后续请求，至少冷却 5 分钟，并遵守更长的 `Retry-After`。这些间隔是客户端策略，平台的真实阈值尚未公布。
- 冷却截止时间保存在本机智慧停车配置目录的 `report-cooldown.json`。验证与续跑均先读截止时间，再决定是否联系平台。界面和工作簿记录受影响车场及最早续跑时间。完成并通过本地校验的车场直接复用，无须重新查询目录中的对应车场或通道。零条停止分页，取消在等待和请求边界检查。
- `请求统计*.json` 内的 `cxyun` 记录智慧停车的实际 HTTP、API 和峰值，`reportQueries` 记录目录、通道、车辆分页及收费日报查询数，含失败与重试。另记录 `rateLimits` 和 `pausedUntil`。浏览器初始化的请求单列在总数和峰值中。平台内部 SQL、缓存命中和多人负载需另行测量。

## 开发与验收

全新环境按 [README](../README.md#从源码构建) 安装依赖。如果系统的 `python` 指向 Microsoft Store 别名，用已安装的 Python 3.13 x64 解释器创建仓库自己的 `.venv`。以下检查从仓库根目录运行。

```powershell
.\.venv\Scripts\python.exe -m pip check
.\.venv\Scripts\python.exe -m py_compile (git ls-files -- '*.py')
npm --prefix desktop run check
node --check .\desktop\src\renderer\renderer.js
.\.venv\Scripts\python.exe -m unittest discover -s desktop/worker/tests -v
```

要打开开发界面，从 `desktop` 运行 `npm start`，首次启动时 Electron 可能准备开发用二进制。没有 `build/chromium` 时，先运行 `.\build.ps1 -Target browser`。开发端默认使用项目的 `.venv`，也可用 `PARKING_WORKER_PYTHON` 指定开发解释器。需要构建全包时，在 `desktop` 运行 `.\build.ps1`，依次准备 Chromium、Python 工作程序和便携 EXE。

只查工作程序的参数时，可在仓库根目录运行以下命令。实际运行 `verify` 或 `run` 会使用平台会话，按本次授权选择范围。

```powershell
.\.venv\Scripts\python.exe .\desktop\worker\main.py --help
.\.venv\Scripts\python.exe .\desktop\worker\main.py verify --help
.\.venv\Scripts\python.exe .\desktop\worker\main.py run --help
```

| 改动 | 至少核验 |
| --- | --- |
| 界面／IPC | 未登录、运行中、新建导出、续跑、成功、部分完成、失败、停止。窄窗口单列和大窗口双列，弹窗操作按钮仍可用。 |
| 匹配／下载／并行 | 核验完整名称、已确认别名、台账编号、编号冲突、方位或场号不同、关键词空结果和查询超时。检查任务明细和两张台账核对页记录一致。再覆盖多通道、报表数量不符、辅助会话启动失败、取消和续跑。并行前后相同输入的车场、通道、行数一致，每条工作项只处理一次。 |
| 台账核验／公式 | 合成 `.xlsx` 覆盖有效出场、缺时长、缺入场、重复订单、通道未完整、原公式。有明确条数、时长及格式预期，并用 Excel 读回核对。 |
| 智慧停车分段／限流 | 核对 16 天和 32 天分段的首尾衔接、车辆实际页数与记录数、收费日报实收字段、整任务只重试一次、冷却续跑零请求及已完成车场复用。离线用 `desktop/worker/tests/test_cxyun.py`，线上另记真实响应。 |
| 打包 | 检查 Windows 版本资源、内置 Chromium 和 Worker 启动；核对界面名称及 `workerChoices`。登录和真实报表出口按需独立验收。 |

### 开发版隔离启动检查

先安装依赖并准备 Chromium，再从仓库根目录执行。命令使用临时用户配置，读取启动结果后自动退出。

```powershell
$runFolder = Join-Path ([IO.Path]::GetTempPath()) ('parking-dev-smoke-' + [guid]::NewGuid())
New-Item -Path $runFolder -ItemType Directory | Out-Null
$output = Join-Path $runFolder 'smoke.json'
npm --prefix desktop start -- "--smoke-output=$output"
if ($LASTEXITCODE -ne 0) { throw '开发版启动失败' }
$state = Get-Content -LiteralPath $output -Raw -Encoding utf8 | ConvertFrom-Json
if ($state.title -ne '停车报表工作台' -or $state.packaged -or
    -not $state.bundledBrowser -or $state.workerExitCode -ne 0 -or
    $state.body -notmatch '已运营停车场台账2') {
    throw "开发版资源或界面检查失败，详情见 $output"
}
$state | Select-Object title, packaged, bundledBrowser, workerExitCode, workerChoices
```

### 便携版离线启动检查

下面的命令从仓库根目录运行，默认检查 `build.ps1` 生成的 EXE。仅当打包时指定了输出目录，才需要改第一行路径。`--smoke-output` 让 Electron 隔离用户配置并隐藏窗口，启动内置工作程序的 `--help`，输出 JSON，随后退出。它适合检查打包与 IPC，线上导出须另行验证。

```powershell
$exe = (Resolve-Path -LiteralPath '.\desktop\dist\ANPING.exe').Path
$version = (Get-Content -LiteralPath '.\desktop\package.json' -Raw | ConvertFrom-Json).version
if ((Get-Item -LiteralPath $exe).VersionInfo.ProductVersion -ne $version) {
    throw "EXE 版本与源码版本不一致，请重新构建 $version"
}
$runFolder = Join-Path ([IO.Path]::GetTempPath()) ('parking-smoke-' + [guid]::NewGuid())
New-Item -Path $runFolder -ItemType Directory | Out-Null
$output = Join-Path $runFolder 'smoke.json'
$run = Start-Process -FilePath $exe -ArgumentList "--smoke-output=`"$output`"" -WindowStyle Hidden -Wait -PassThru
if ($run.ExitCode -ne 0) { throw "便携版启动检查失败，退出码 $($run.ExitCode)" }
$state = Get-Content -LiteralPath $output -Raw -Encoding utf8 | ConvertFrom-Json
if ($state.title -ne '停车报表工作台' -or -not $state.packaged -or
    -not $state.bundledBrowser -or $state.workerExitCode -ne 0 -or
    ($state.workerChoices -join ',') -ne '1,2,3,4' -or
    $state.body -notmatch '已运营停车场台账2' -or $state.body -notmatch '智慧停车') {
    throw "便携版资源或界面检查失败，详情见 $output"
}
$state | Select-Object title, packaged, bundledBrowser, workerExitCode, workerChoices
Get-FileHash -LiteralPath $exe -Algorithm SHA256
Write-Output $output
```

### 验收记录与待处理项

| 日期与版本 | 已验证 | 待处理或验收边界 |
| --- | --- | --- |
| 2026-12-03，`ad29a0d`、v1.2.1 | 从 GitHub 全新克隆，在独立目录重新创建 `.venv` 并执行 `npm ci` 和默认构建。8 项离线测试、开发版和便携版隔离启动均通过，包内 Chromium 可加载本地页面。 | Windows x64，PowerShell 7.6.9、Python 3.13.18、Node.js 24.20.0。复用了本机通用下载缓存，验收覆盖构建和离线启动。 |
| 2026-12-03，v1.2.1 | 智慧停车后台验证通过。北街建行门前的逐通道分段明细可核验并复用。三处车场的收费日报均可读取。 | 梨园中路车辆查询在等待后仍返回「操作频繁」，任务按策略暂停，西门绿洲在该次续跑中未继续请求。两处车辆时长仍待平台恢复后核验。 |
| 2026-12-03，v1.2.1 | 限流复测记录了 1 次目录查询、1 次通道查询和 2 次车辆分页请求。随后的冷却期内续跑为 0 次 HTTP/API 请求。 | 属于单会话的限流场景，平台 SQL、缓存命中和多人负载未测。 |
| 2026-12-03，v1.1.4 | 利民只读复查 37 个地块。16 个匹配、20 个无结果、1 个候选方位不符。耗时 13.6 秒，159 次 HTTP、38 次 API，API 峰值并发为 5。 | 本次覆盖查询和匹配阶段。结果取决于当时账号的可见范围。 |
| 2026-12-02，v1.0.6 | 从 GitHub 的 `a570c9b` 全新克隆，重装 Python 和 npm 依赖，从空 Chromium 缓存构建。开发版、便携版和包内 Chromium 通过隔离启动。 | 历史构建证据，覆盖离线启动。 |

## 发布和复核

1. 依据发布范围更新 `desktop/package.json` 和 `desktop/package-lock.json` 的根版本，保证标签、EXE 产品版本和说明一致。保持文件名 `ANPING.exe`。
2. 在 `desktop` 运行 `build.ps1`，或顺序准备 `browser`、`worker` 和 `portable`。既有版本仍在使用时，用 `npm run dist -- --config.directories.output=dist/vX.Y.Z` 打到独立目录。执行上面的离线检查，并用 `Get-FileHash -Algorithm SHA256` 取校验值。
3. 本地核对变更范围和 `git diff --check`，按用户授权的分支提交和推送。用 `git ls-remote origin refs/heads/main` 核对远端提交号，再读该提交中的文档。若使用已授权的 GitHub 连接提交，发布前核对远端代码树与本地验收代码树一致。
4. 需要发版时，创建 `vX.Y.Z` 标签和 GitHub Release，并上传单独的 `ANPING.exe`。核验标签指向、附件大小、SHA-256 与下载链接，并更新 README 中公开便携版本。分别记录代码推送、真实运行验收及发布结果。
