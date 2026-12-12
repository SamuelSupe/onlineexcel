# 验证记录

日期：2026-09-20。版本：0.1.0。所有数字来自本次实际运行，不是预计值。

## 核心与文件

OrbStack / Linux arm64 / Node v24.19.0 执行了类型检查、189 项行为测试和 ESM/IIFE/Worker/声明构建，全部通过。用例聚焦跨表依赖、结构引用调整、事务回滚（包括样式池）、撤销重做、排序读取同事务新结果、动态数组遮挡/合并/溢出依赖、条件数组、查找匹配、日期与错误值、CSV 引号和换行、共享公式、未知公式原文保留与缓存拒用、导入取消，以及编辑中的嵌套参数识别、光标位置补全、公式引用切换、相邻数据区域及值列表筛选。

运行命令（仓库目录下）：

```sh
docker run --rm \
  -v "$PWD:/workspace" \
  -v onlineexcel-node-modules:/workspace/node_modules \
  -w /workspace node:24-bookworm \
  sh -c 'npm ci && npm run check && npm run bench'
```

网络需要企业 CA 时将受信任证书配置给 Node；本次没有关闭 TLS 校验。前端开发服务器及 Chrome 在本机运行；未安装 Playwright。

独立文件验证使用 openpyxl 3.1.5：先生成含两个工作表、1904 日期、样式、名称、合并、冻结、公式及图表的样本，由本库导入、编辑并导出，再用 openpyxl 的公式模式和 data_only 模式分别读取。值、公式缓存、动态数组、样式、日期、名称、合并及冻结通过；图表等不支持内容进入损失报告。脚本为 scripts/interop.py 与 scripts/interop.ts。

```sh
# 在带 openpyxl 的 OrbStack Python 容器中
python scripts/interop.py generate
# 在 OrbStack Node 容器中
npx tsx scripts/interop.ts
# 回到上述 Python 容器
python scripts/interop.py verify
```

还在 Chrome 通过真实文件选择器导入该外部样本，将数量改为 4，确认公式值为 160，确认损失报告后导出。实际下载的 Workbook.xlsx 再由 openpyxl 读取，D2=160 通过。浏览器工具的 download 事件等待超时，但文件确实生成；因此验收依据是下载文件的独立读取结果。

## 浏览器与集成

本机 Chrome 153 验证：

- 在真实网格编辑数值/中文，公式栏输入、复制粘贴、撤销、切换工作表、冻结行滚动；观察截图与活动单元格内容。
- 公式提示：真实键盘输入 `=SU` → Tab 补全 → `SUM(1,2)` 得到 3；公式栏鼠标补全 `AVERAGE(10,20)` 得到 15。验证方向键选择、嵌套函数当前参数高亮、Esc 取消、底部单元格提示向上定位和中英文提示。构建产物集成页覆盖补全同步、普通等号文本不触发提示，以及输入法组合期间收起提示（合成事件）。
- 发布构建的 ESM 和真实 Worker 消息链路、JSON 保存恢复、XLSX 导入导出、取消不替换数据、失败事务回滚。
- 两个独立 Workbook 与两个编辑器同时挂载；卸载重建；只读模式拒绝键盘写入；工具栏隐藏。
- 中文 compositionstart/compositionend 和 isComposing 的浏览器事件回归：组合阶段 Enter 不提交，组合结束后提交中文。这是合成事件验证，加上真实中文文本输入；没有将其表述为操作系统拼音候选窗口的人工验收。
- React StrictMode 示例、Vue 挂载示例；IIFE 原生示例在限制脚本与 Worker 为同源、样式使用 nonce 的 CSP 下正常工作，控制台无 CSP 错误。
- 多语言追加验收：OrbStack 类型检查与 ESM/IIFE/Worker/声明构建通过。Chrome 构建产物集成页同时挂载简体中文、繁体中文、英文、日语、韩语编辑器，逐一验证工具栏、弹窗、公式提示、补全、计算和实例语言隔离；工作表原名称保持不变。真实 Chrome 操作检查繁体中文与日语布局、日语行高错误提示，以及严格 CSP 下 IIFE 版的韩语弹窗和公式提示。未知 JS 语言值回退到简体中文，控制台无错误。未对其他浏览器或日语/韩语系统输入法候选窗口进行本轮验收。

库构建后的稳定验证页：npm run qa:serve → http://127.0.0.1:5174/qa。分别点击 Run integration checks 和 Run million-cell benchmark；该页使用 dist/ 产物。演示入口为 npm run dev → http://127.0.0.1:5173/。

多语言安装包在 OrbStack 临时项目中实际安装，ESM/core/editor/XLSX 入口检查和独立 TypeScript 消费端编译通过，包括主入口与 editor 入口的 `Locale` 类型、`supportedLocales` 和五种语言配置。

## 明显缺陷修复回归（2026-09-20）

本轮先运行复现用例，再修复编辑状态、可见区域读取和数字渲染。修复前确认：公式栏草稿切换后为空；编辑 J7 时调用 select(J8) 会把 42 写到 J8；普通文本 =1+1 在 F2/Enter 后变为 2；只读公式栏 Enter 增加工作簿版本；10 万行筛选仅剩第 1、50001、100000 行时读取超出 200,000 单元格上限；30 位小数格式触发 RangeError。

修复后：

- 单元格与公式栏共用绑定原始地址的草稿；切换选区、失焦和工具栏操作先提交，Esc 取消，未修改内容不产生写入。
- 普通等号文本保持文本，文本格式输入不被当作公式；只读公式栏不发起写入。
- 筛选或隐藏造成的可见行列间隔被拆分，重叠预读区域合并，并按 Worker 单次读取上限分块。
- 数字与科学计数法显示最多使用 20 位小数，保留文件中的原始格式，避免超长精度使网格渲染抛错。

OrbStack 完成 154 项行为测试、类型检查与发布构建。Chrome 构建产物集成页的编辑回归、10 万行稀疏筛选、五语言、只读、多实例、撤销事务、导入取消及文件往返全部通过；真实 Chrome 重跑公式栏点击加粗后得到 30、普通文本 F2/Enter 后仍显示 =1+1，控制台无错误。本轮未重跑百万单元格性能基准，也未新增桌面 Excel 实机验收。

### 第二轮：复制与范围引用

先在 OrbStack 复现：A1:A3 的 1、2、3 以数值方式复制到 A2 后变成 1、1、1；剪切并仅粘贴数值后目标为空；`SUM($1:$1)` 和 `SUM(Data!1:1)` 返回 `#VALUE!`；`SUM(A3:A1)` 删除中间行后错误地变为 `#REF!`。

修复后，数值复制先保存源计算值和目标格式，再执行清空与写入，重叠区域和剪切均能保持数据。整行引用支持绝对标记和工作表限定，并在复制、重命名和结构调整时保留语义。反向范围以归一化边界计算行列变动，同时保留两个端点的方向和绝对标记。

OrbStack 的 158 项测试、类型检查和发布构建通过。Chrome 构建产物集成页新增 Worker/API 回归，覆盖重叠数值复制、剪切、撤销重做、范围删行和 XLSX 往返，全部通过；现有五语言、只读、多实例、编辑、取消及文件集成检查也通过。真实 Chrome 在演示网格粘贴 1、2、3，输入 `SUM(L3:L1)` 得到 6，删除第 2 行得到 4，撤销恢复 6；跨表绝对整行公式计算正确。页面正常渲染，无错误覆盖层，控制台无错误或警告。本轮未重跑容量性能，也未进行桌面 Excel 实机验证。

### 第三轮：连续输入、剪贴板和 CSV 空行

修复前通过 Chrome 构建产物页确认：Enter 后光标仍停留原格，紧接的下一次输入丢失；公式栏提交的异步回调抢回新焦点；API `select()` 返回后，竞争中的后台选区读取使立即复制报“选区正在加载”。代码中的第二次粘贴还会因为工作簿版本已变化而退化为纯文本。OrbStack 复现了单列 CSV 末尾空记录往返后减少一行的问题。

修复后，Enter/Tab 同步移动选区和焦点，数据仍按 Worker 队列顺序提交；相同工作簿版本和选区的读取共用进行中的请求。复制保存源区域快照，通过一个可撤销的 `paste` 事务恢复值、公式和完整格式，避免重复粘贴读取已改变的源区域或丢失精度。CSV/TSV 写出单字段空记录时使用引号，区分空记录与文件末尾换行。

OrbStack 161 项测试通过，包含快照重复/重叠粘贴、相对与绝对引用、等号文本、精确数值、格式覆盖、撤销重做、溢出保护回滚及 CSV/TSV 空记录；类型检查和发布构建通过。Chrome 构建产物集成页验证连续两个键盘编辑分别写入两个单元格、提交不抢焦点、API 选中后立即复制、重复粘贴公式及样式，全部通过；此前的五语言、只读、多实例、文件和取消检查也通过。真实 Chrome 在演示网格复制加粗并保留两位小数的 `=L1*2`，连续粘贴至 M2、M3 得到 6.00、8.00，M3 公式为 `=(L3*2)`。截图确认界面正常，控制台无错误或警告。极短间隔键入使用浏览器合成事件覆盖，真实剪贴板与键盘粘贴另行验证。本轮未重新进行性能、移动端、其他浏览器或桌面 Excel 验收。

### 第四轮：条件数组、查找、事务和地址输入

OrbStack 先复现了以下错误：`IFERROR({#N/A;#N/A},{10;20})` 得到 10、10；`IF({TRUE;FALSE},{1,2},{3,4})` 丢失第二列；精确查找文本 `>5`、`>=x` 时将其误作比较条件；在同一事务中重定义命名区域后，仅复制值仍读取旧计算结果。

修复后，IF/IFERROR/IFNA 按对应位置读取数组分支并扩展单行、单列维度，保留未使用分支的延迟求值。精确查找将比较符视为文本，按查找函数规则处理通配符，并区分数字与数字文本。事务中的复制和排序会先重算命名区域等结构变化。数组错误替换与查找语义参考 Microsoft 的 [IFERROR](https://support.microsoft.com/en-us/excel/functions/iferror-function) 和 [MATCH](https://support.microsoft.com/en-us/excel/functions/match-function) 文档；该轮没有桌面 Excel 实机对照结果。

Chrome 连续操作另外复现了地址输入竞态：较早的地址跳转回调抢走新草稿焦点，延迟的程序滚动事件提前提交草稿，后台刷新覆盖尚未提交的地址文本。现在只有地址框仍持有焦点时才自动切回网格；编辑开始时记录滚动位置，无位移的旧滚动事件不会提交草稿；地址框持有焦点时保留用户输入，失焦后恢复实际选区地址。回归同时确认真正滚动仍会提交草稿。

OrbStack 的 180 项测试（模型 24、公式 147、文件 9）、类型检查和发布构建通过。Chrome 构建产物集成页覆盖上述公式、事务、XLSX 往返和地址输入回归，连同已有五语言、只读、多实例、剪贴板、撤销及导入取消检查全部通过。真实 Chrome 连续输入 IFERROR 数组后跳转 D21 显示 20，输入二维 IF 数组后跳转 H21 显示 4；截图确认结果区域正常，控制台无错误或警告。本轮未重跑性能、其他浏览器、系统 IME 候选窗口或桌面 Excel 验收。

### 办公功能补齐：排序、查找、引用、草稿、筛选与格式

本轮增加排序对话框（默认保留表头、选择当前/相邻数据区域、多关键字），逐条查找与 F3 回绕，鼠标点击/拖选公式引用和 F4 切换绝对/混合引用，跨表引用与本次引用高亮。公开 getEditState/commitEdit/cancelEdit 和 destroy({commit:true})，让宿主在保存和卸载前等待草稿提交；保留原有同步 destroy 的取消语义。

筛选支持逐列编辑两个 AND 比较条件，或单列值列表多选（列表内 OR、跨列 AND、含空白），并支持列头入口和 XLSX 读写。行高/列宽应用于全部选中行列，新增按字体/文本测量的自动适应、自定义数字格式、垂直对齐及外边框/清除边框。新增界面文案覆盖五种语言，工具栏新增按钮均为图标加文字。

OrbStack 184 项测试（模型 26、公式 148、文件 10）、类型检查和发布构建通过。新增回归覆盖空白分隔的数据区域、结果为空的公式仍参与范围识别、查找顺序和溢出结果、值列表/条件组合的撤销回滚、F4 引用切换及 XLSX 筛选往返。独立 openpyxl 样本新增值列表和空白筛选，导入后编辑、导出，再由 openpyxl 读取，候选值、blank 标志及筛选隐藏行通过；其余独立数据/公式/样式检查仍通过。

本机 Chrome 桌面验证页 http://127.0.0.1:5174/qa 的完整集成检查通过。新增办公回归包括多关键字排序及单步撤销、两列组合筛选、F3 连续查找/回绕、批量尺寸、自动列宽、换行文本自动行高、自定义格式和边框清除。生命周期回归确认草稿 dirty 状态、提交后计算值可读、取消不改数据、IME 组合期间提交被拒绝、提交失败不销毁视图，以及成功提交后销毁保留最后输入。

真实 Chrome 鼠标/键盘操作：拖选 A40:A42，再按 F4，公式 `=SUM($A$40:$A$42)` 得到 60；跨表点击生成 `='Lookup''s'!A1`，原工作表计算为 7；两级排序保留标题与数据整行；组合筛选后仅保留 Amy/30，方向键从第 61 行跳到第 64 行；列头入口正确恢复已有筛选条件。检查截图确认紧凑排序表单与筛选结果正常，页面非空、无错误覆盖层，控制台无错误或警告。

本轮未重跑百万单元格性能，也未新增其他浏览器、手机、操作系统 IME 候选窗口或桌面 Excel 实机验收。复杂 OOXML 保真、结构化表及 LET/LAMBDA 等仍按兼容矩阵列出的范围处理。

## 固定容量数据集

单表 100,000 行 × 100 列，1,000,000 个非空单元格，集中在前 10 列；其中前 50,000 行的 J 列为 SUM(A:I)。其余数值通过固定模运算生成。完整数据生成器见 scripts/benchmark.ts 和 demo/qa.ts。该场景不代表 50,000 条复杂财务公式或长依赖链的性能。

硬件：Apple M5 Max，64 GiB 内存。CPU/显示刷新率、浏览器负载和文件内容都会影响结果。

### OrbStack 核心测量

| 指标                       |            实测 |
| -------------------------- | --------------: |
| 模型加载（含建图/重算）    |        564.7 ms |
| 普通编辑核心 P95（50 次）  |        1.128 ms |
| 重建依赖索引               |        187.7 ms |
| 50,000 公式全量重算        |        204.8 ms |
| 100,000 行 × 10 数据列排序 |       1302.0 ms |
| XLSX 导出                  |       1410.1 ms |
| XLSX 解包/解析             |       1681.0 ms |
| 导入后建模/重算            |        654.1 ms |
| 导出文件                   | 4,285,289 bytes |
| 整个基准进程峰值 RSS       |      2092.5 MiB |

峰值 RSS 包括源快照、历史差异、导出/导入缓冲区以及同时保留的原模型和重新导入模型，**不是浏览器单个工作簿的常驻内存**。原始记录见 [benchmark-core.json](benchmark-core.json)。浏览器全进程/Worker 峰值内存尚未独立采样。

### Chrome 编辑和滚动

最终结果：Worker 加载 2,864.9 ms，编辑反馈 P95 **23.3 ms**，滚动 **120.0 FPS**，帧间隔 P95 9.7 ms；视口 1456 × 481 CSS px，DPR=2。原始记录见 [benchmark-browser.json](benchmark-browser.json)。编辑耗时从 API 写入开始，等待编辑器的活动单元格反映结果，再等一帧绘制，包含 Worker 往返与 UI 更新。30 次编辑取 P95。滚动使用 180 帧连续改变滚动位置，网格持续实际绘制；显示刷新率约 120 Hz。

验收目标为滚动 ≥50 FPS、普通编辑反馈 P95 ≤100 ms；本数据集达到这两个目标。结果仅适用于记录中的硬件、Chrome、视口和工作负载。

## 交付检查与未验证项

可安装 tarball 位于 artifacts/onlineexcel-0.1.0.tgz；包包含 ESM、IIFE、独立 Worker 入口、共享 chunk、TypeScript 类型、源码、三类示例及文档。已在 OrbStack 独立临时目录安装 tarball：ESM 顶层与 core/editor/xlsx 入口可加载，打包后的公式和 XLSX 往返通过，独立 TypeScript 消费方类型检查通过。复现脚本：scripts/package-smoke.mjs。

尚未验证：桌面 Excel 实机打开/重算/保存、其他浏览器、真实操作系统 IME 候选窗口、手机完整编辑、全部 OOXML 扩展、逐函数 Excel 精度和边界一致性、浏览器全进程峰值内存。功能范围以 [兼容矩阵](compatibility.md) 为准。本次没有远程发布。

## 功能缺口补齐（2026-09-20）

OrbStack 类型检查、189 项行为测试及 ESM/IIFE/Worker/类型构建通过。本轮覆盖可见行快照粘贴、转置引用、完整合并区域粘贴、部分溢出保护、验证失败整批回滚、保护对 API/复制的约束、名称重命名/删除与撤销、工作表复制/最后可见表限制、条件格式重算、类型识别与数字标识保护，以及规则/隐藏属性的 XLSX 往返。

Chrome 构建产物完整集成检查通过：格式工具栏状态与混合样式、可见数据统计和复制、粘贴跳过隐藏目标行、类型化 CSV、验证下拉写入、工作表选区恢复、滚动时保留未完成公式草稿，以及此前全部五语言/生命周期/文件/只读/多实例回归。

独立 openpyxl 样本扩展为四表：验证列表、条件格式、锁定、隐藏表、结构化表、传统注释、图片及图表。导入后编辑数据、导出，再由 openpyxl 读取，以上内容及原有值、公式缓存、日期、合并、冻结检查均通过。Pillow 仅安装在 OrbStack 验证工具卷中用于生成独立图片，不是库运行依赖。

对象保留是文件互通能力，Canvas 内尚无图片/注释/结构化表对象编辑器；含保留对象的工作表不支持复制和行列插删。复杂条件格式、地区化数字格式、桌面 Excel 实机重算仍按兼容矩阵边界处理。

真实 Chrome 操作补充：文件选择器打开 CSV 预览，明确选择文本/百分比/日期列后，`00123`、`25.00%`、`2026-09-20` 正确保留；下拉选择写入，开放区在保护后仍可改，修改锁定 B40 被拒且原值保留；仅值转置得到普通数值 `0.25`；名称管理器重命名后公式结果为 25；复制表隐藏/恢复保留数据和条件底色。截图核对预览表单与网格无覆盖层错误，控制台无错误/警告。

本轮容量复测同为 100,000 行 × 100 列、1,000,000 非空单元格和 50,000 个 SUM 公式：Chrome 编辑反馈 P95 23.3 ms、滚动 120.06 FPS 达标；OrbStack 全量重算 204.8 ms、排序 1302.0 ms、XLSX 导出 1410.1 ms、解析 1681.0 ms、导入建模 654.1 ms，基准进程峰值 RSS 2092.5 MiB。原始记录已更新；浏览器全进程峰值内存仍未采样。

## 五项功能衔接修复（2026-09-20）

OrbStack / Node v24.19.0：192 项行为测试、类型检查、ESM/IIFE/Worker 和类型构建通过。新增回归覆盖隐藏行列中的合并保留、部分合并拒绝与事务回滚、可见区域转置时的规则映射、API 复制/剪切规则与撤销，以及条件格式完整基础样式往返和不支持样式的有损导出拦截。

独立 openpyxl 样本增加条件格式字体、斜体、下划线、数字格式、对齐、换行、边框及保护；经本库导入编辑导出后，由 openpyxl 检查全部通过。已有数据、公式缓存、对象保留验证也通过；桌面 Excel 仍未实机验收。

本机 Chrome，`http://127.0.0.1:5174/qa`，1512 × 861 视口：构建产物完整集成检查通过。新增界面回归覆盖复制模板下拉及条件格式、非法值拒绝与撤销、HTML/TSV 粘贴的数字格式和基础样式、日期规则原样确认及修改。实际键盘剪贴板粘贴显示 `25.00%` 和 `2026-09-20`，HTML 粗体/斜体/居中保留；日期规则重新打开显示 ISO 日期，修改后再次打开仍正确；复制后的日期规则拒绝范围外日期且旧值保留。页面标识、非空内容、无框架错误覆盖层、截图及控制台检查通过，未观察到错误或警告。此次修复未重复容量基准，上方性能数字属于前一轮记录。

## JS 库与宿主集成增强（2026-09-20）

OrbStack / Node 24：203 项行为测试通过（模型 31、公式 148、文件 13、SDK 边界 11）。类型检查、ESM/IIFE/Worker/React/Vue 和声明构建通过。SDK 边界测试覆盖工厂和版本握手、初始化及写入超时、拒绝未知结果的自动重试、Worker 错误/反序列化失败、并发请求上下文隔离、地址错误、分块部分提交、自定义数组及非法返回值、业务校验的重算后整批回滚。

安装 tarball 后独立验证 ESM/IIFE 运行时导出完全一致、core/editor/xlsx 入口、独立 XLSX 往返和消费者 TypeScript 声明。新增 examples/installed：在隔离目录安装实际 tarball 和宿主依赖，执行资产复制 CLI、消费者类型检查与 Vite 7.3.6 生产构建。验证脚本使用内容哈希命名归档，确保重复构建相同版本号时不会误用 npm 缓存中的旧包。

本机 Chrome 在严格 CSP 的生产页面 `http://127.0.0.1:5174/.cache/sdk-example/dist/index.html` 完成全部 SDK 集成检查，包括：真实 Worker 自定义公式与动态数组、函数目录和补全、事件来源和操作 ID、业务校验/导入失败不替换原状态、记录字段及字面量公式、分块一致性和撤销、取消、运行时五语言入口/只读/工具栏配置、配置失败保留草稿和原视图、相同配置保留视图、选区及滚动恢复、自定义图标文字按钮、宿主导入导出回调、多个 Worker 的函数隔离。

React 生产组件在 StrictMode 包裹下验证创建、保持数据的配置更新、相同配置重新渲染不重建视图、卸载释放自有工作簿，以及初始化未完成就卸载时清理迟到的 Worker 且不再挂载。Vue 组件验证外部工作簿接入、响应配置变化，以及卸载视图后外部工作簿仍可用。没有安装或引入 Playwright。

真实 Chrome 键盘在 M30 输入 `=ACME.DOUBLE(7)`，显示公式模式提示，提交得到 14，N30 溢出为 7。截图核对生产页面及网格正常、无错误覆盖层，控制台无错误或警告。已有 `/qa` 完整编辑器回归也通过；回归中修复了保存验证规则后立即重新打开读取旧缓存的时序问题，验证和条件格式对话框改为读取最新 Worker 元数据。

独立 openpyxl 样本再次经本库编辑导出，再由 openpyxl 验证值、公式、规则、保护、隐藏表、结构化表、传统注释、图片和图表保留，全部通过。此次没有重跑百万单元格容量基准；前文性能数字仍属于原测量轮次。桌面 Excel、其他浏览器、真实系统 IME 候选窗口及 React 18 的实机运行本轮未验证；自定义 JS 函数不宣称可在 Excel 中重算。


## 编辑与剪贴板数据一致性修复（2026-09-20）

先复现并修复三个模型回归：合并区域非左上角写入隐藏内容、非等差/向前填充改写原值、超过 2,000 行的 setValues 在内部检查点错误拒绝完整溢出区域替换。OrbStack / Node 24：206 项测试通过（模型 34、公式 148、文件 13、SDK 11），类型检查及 ESM/IIFE/Worker/React/Vue/声明构建通过。新增测试验证整批回滚、向前等差与重复填充、保留源值，以及 3,001 行动态数组替换后的撤销和取消。

本机 Chrome 的构建产物完整集成检查通过。新增浏览器回归覆盖 HTML rowspan/colspan 与 br 换行、相邻单元格位置、基础样式及合并的原子撤销、外部相同文本不能回放内部公式/样式、内部复制仍保留公式/样式、剪切到隐藏目标时保持源与目标不变。

真实工具栏及键盘检查：HTML 合并表格通过“Paste special / All”与 Meta+V 粘贴成功；工具栏 Copy 写入 text/plain 与带来源标记的 text/html；工具栏再粘贴保留 =(1+1) 公式及结果 2，随后外部纯文本 2 只写入普通数值。多行单元格 F2 后原样确认仍保留换行。画布、工具栏与截图检查正常，控制台未见错误或警告。

独立 openpyxl 样本经过导入、修改、导出后，值、公式缓存、合并、冻结、日期、规则、保护、隐藏工作表以及表/注释/图片/图表保留检查全部通过。未重复百万单元格容量基准、React/Vue 宿主运行时或其他浏览器验收；上文相关结果属于此前轮次。桌面 Excel 实机打开、重算和保存仍待验证。

## 产品体验补齐（2026-09-21）

完成可选持久化控制器与 IndexedDB 适配器、自动保存/状态/重试/离页提示/显式草稿恢复；诊断面板支持严重程度与工作表筛选、影响与处理说明、跨表单元格定位；新增真实网格缩放、Ctrl/Command+方向键数据边界跳转、Shift 扩展、格式刷和 F1 快捷键帮助。界面文案覆盖五种语言，新增工具栏按钮为图标加文字。

OrbStack / Node 24 的 212 项测试通过（模型 36、公式 148、文件 13、SDK 15），类型检查和 ESM/IIFE/Worker/React/Vue/声明构建通过。新增行为回归保护保存期间的新修改串行落盘、失败后的有限重试与手动恢复、加载失败不写入、旧草稿不自动覆盖、恢复校验失败保留当前状态、销毁取消存储，以及隐藏行列/溢出结果导航、格式刷规则和值分离及单步撤销。

本机 Chrome 的构建包完整集成检查通过。新增流程验证 IndexedDB 实际读写、已有不兼容数据库能正常拒绝而不挂起、Ctrl+S 提交当前输入再保存、未提交草稿的 beforeunload 事件阻止标记、显式恢复并清除旧输入、保存失败按钮重试、问题筛选与跨表定位、缩放在语言切换后保留及 F1 帮助。浏览器回归中的键盘/离页事件由测试页合成；原生关闭提示本身和浏览器进程崩溃未作破坏式测试。

真实 Chrome 鼠标操作在 150% 网格缩放下将 A1 格式刷到 D4，命中地址正确、原值“云端协作版”保留，加粗生效后可单步撤销；PageDown 后冻结表头仍正确显示。输入 `=1/0` 后在中文诊断面板看到公式错误、影响和修复方向，从“分析看板”点击问题定位回“销售明细!L70”；随后撤销该测试公式。截图确认网格和面板正常，演示页与验证页控制台均无错误或警告。

本轮未重新运行百万单元格性能、独立 openpyxl 文件样本、React/Vue 宿主运行时、其他浏览器、真实系统 IME 候选窗口或桌面 Excel 验收；前文相关结果仍属于原测量轮次。新自动保存使用完整快照，每个存储键只支持一个写入控制器，不提供跨标签页或跨设备冲突合并。

## 性能 P0/P1 修复审计（2026-10-03）

本节记录 2026-10-03 的本地修复与验收；验收结束时修复尚未发布，npm/GitHub Release 版本为 0.1.1。本轮检查卡死、错误结果、事务一致性、保存与导出边界，以及固定容量目标。以下列出已复现问题、修复和实际证据；速度指标适用于记录中的硬件、数据和负载，不保证任意宿主压力下的延迟。

| 已复现问题 | 修复与行为证据 |
| --- | --- |
| 5,000 条向前公式依赖得到 `#VALUE!` | 显式计算栈及依赖顺序；初算、编辑、撤销/重做、真实循环和惰性 IF 分支回归通过。额外 50,000 依赖链本机实测加载 805.6 ms、传播编辑 427.4 ms，结果正确。 |
| 5,000 条小命令触发 5,001 次事件循环让出，格式化 CSV 导入极慢 | 按命令数/时间批量让出；Worker 消息队列回归覆盖 4,000 行百分比/日期、单次撤销、取消整批回滚。宽表写入同时按格数分块。 |
| 超过 32 层的溢出依赖丢失结果，循环解除后结果未恢复 | 同步/异步使用同一传播过程，保留失效溢出的依赖来源；64 个数组锚点、数组循环、解除循环与撤销回归通过。 |
| NETWORKDAYS/WORKDAY/COMBIN 极端参数导致计算不结束 | 原 0.1.1 包的独立进程探针超过 1.5 秒被终止；修复后受限子进程得到 `#NUM!`。日期改为星期计数/二分查找，数值溢出及时停止。 |
| 全尺寸稀疏表清空、汇总遍历数百亿空白位置 | 清空和溢出写保护按已存单元格/溢出区域判断；常用汇总按非空数据枚举。最大行列范围、空白/布尔/空字符串、动态数组增长、保护、清空和撤销在受限子进程通过。 |
| 普通撤销/重做全量重建 50,000 公式 | 使用差异失效与增量重算，结构操作仍重建；同一百万单元格数据集的本机撤销/重做 P95 从 670/704 ms 降至 0.163/0.084 ms。 |
| CSV 先分配整个矩形二维数组，纯格式扩张范围 | 逐行编码、按格数检查取消、纯格式不扩大默认范围；保留分隔/引号/换行/溢出结果，超限返回 `RESOURCE_LIMIT`，失败后 Worker 仍可读取和导出。 |
| 编辑重复读取视口并重建全部行列位置 | 合并刷新、复用未变化几何与可见选区缓存；变化事件立即失效缓存，API select 等待元数据更新。Chrome 回归发现并保护“筛选后立即复制”的一致性。 |
| 大区域公式和文本拼接可能耗尽内存 | 常用聚合保持稀疏语义，密集计算设置明确资源边界；CONCAT/TEXTJOIN 流式拼接并限制结果长度。限制见兼容矩阵。 |
| 百万单元格自动保存阻塞编辑约 2.45 秒 | 固定版本的分块快照、按修改保留旧单元格、分块 Blob 编码后原子提交 IndexedDB；最新修改完整落盘，取消保留上一条成功记录；另补重叠溢出公式的保序恢复回归。最终保序方案保存期间编辑 P95 96.3 ms，达到目标。 |
| 最大尺寸稀疏区域排序和复制仍遍历数百亿空白 | 受限进程原操作均超过 1.5 秒被终止；改为只移动已存单元格，重复填充按非空模板生成；最大尺寸排序、复制、空白目标清理、填充及撤销通过。 |
| CSV 单行大量引号可能在检查总长前分配超大字符串 | 编码前计入引号转义、分隔符和剩余容量，提前返回同一个 RESOURCE_LIMIT；覆盖引号展开及空白单列记录边界。 |
| 撤销列宽后立即自动调整行高偶发使用旧宽度 | Chrome 完整回归复现；自动调整读取最新工作表尺寸，复用现有换行行高行为回归。 |
| 格式化后的滚动降至 33 FPS | 按分组及小数位选项复用有界数量的 Intl.NumberFormat；组合基准复测格式化滚动 109.7 FPS。 |
| 隐藏 50,000 行的筛选表每次编辑全量计算筛选，编辑 P95 201–362 ms | 依赖失效通知驱动筛选行更新；跨表公式、溢出增长/缩小、撤销/重做、失败回滚回归通过，组合基准复测筛选编辑 P95 36.3 ms。 |

本机 Node 24.15.0 / macOS arm64 的 228 项行为测试、类型检查及全部库入口构建通过。实际安装未发布候选 tarball 后，ESM/IIFE 导出一致、core/editor/XLSX 入口及公式文件往返、独立消费者 TypeScript 声明检查通过。该验证使用临时目录，没有覆盖已发布归档。

固定容量核心复测为 100,000 行 × 100 列、1,000,000 非空单元格、50,000 公式：加载 1,170.9 ms、普通编辑 P95 0.373 ms、全量公式重算 422.5 ms、排序 2,649.8 ms、XLSX 导出 2,308.3 ms、解析 2,251.0 ms、导入建模/计算 1,177.1 ms，进程峰值 RSS 1,240.8 MiB。排序后公式与同一行输入一致，XLSX 导入单元格数量及 100 个采样结果一致。撤销/重做有明确改进，其他指标不宣称全面加速；宿主负载与 GC 会影响不同轮次。

Chrome 154 的构建包完整交互回归通过，无页面错误及控制台错误/警告。真实输入在百万单元格工作簿 K20 录入 `=SUM(B1:B3)`，公式提示正常，结果 363，撤销恢复为空单元格；截图确认冻结首行与网格显示正常。当前固定数据集最后一轮编辑反馈 P95 **17.0 ms**、滚动 **119.2 FPS**、帧间隔 P95 11.6 ms，达到原目标；30 个编辑样本均处于可见页面，Worker 请求 P95 2.2 ms、最大 3.0 ms。

同日之前两轮浏览器结果分别为编辑 P95 159.7/279.3 ms、滚动 39.7/83.1 FPS，未达标的数据保留在 [本轮测量记录](performance-audit-2026-10-03.json)。当时 OrbStack Helper 进程占用约 1,370–1,405% CPU，未停止其他项目的工作负载。单次达标不代表任意宿主负载都可达到相同延迟。

扩大后的同一容量基准加入 `0.00` 格式、100,000 行筛选并隐藏其中 50,000 行。最新组合结果：普通编辑 P95 18.7 ms、普通滚动 118.0 FPS、格式化滚动 109.7 FPS、筛选编辑 P95 36.3 ms，四项均达到原速度目标。之前两轮格式化/筛选失败的测量也保留在本轮 JSON 记录中。

自动保存复测采用同一百万单元格工作簿，在保存开始后连续编辑 20 次并验证最终 IndexedDB 内容。修复前编辑 P95 2,449.8 ms；仅分块但集中复制地址时 232.1 ms；按需捕获方案曾为 **73.2 ms**，但补充一致性检查发现改变单元格顺序会改变重叠溢出公式结果，因此该方案已被保序地址缓冲区取代，不能作为最终方案的通过证据。最新普通编辑/滚动组合为 P95 **17.3 ms**、**119.9 FPS**，格式化滚动 **120.7 FPS**、筛选编辑 P95 **26.2 ms**。原始失败及通过轮次均保留在测量记录中。

OrbStack 的冻结源码复制到容器本地磁盘后，228 项测试、类型检查和构建通过（测试单 Worker，未放宽断言或普通测试超时）。之前挂载目录轮次有 5 个测试及 Vitest RPC 超时；一次临时依赖软链接布局导致类型解析失败，已改为直接挂载 node_modules。后续保序快照专项中新增保序用例及全部 17 个运行时用例通过，但两项未改动的模型用例再次因宿主调度超时，专项总计 56/58 通过，另有一次 Vitest RPC 超时，不能将该命令表述为全通过。

本轮 openpyxl 3.1.5 / Pillow 12.3.0 独立生成及读取检查通过，验证值、公式缓存、日期、规则、保护、隐藏表、表、注释、图片和图表保留。实际安装候选包的 ESM/IIFE、core/editor/XLSX 及消费者声明检查通过；严格 CSP 的原生 JS、React StrictMode、Vue 宿主完整回归通过。最终源码的安装包检查见下方收尾记录。

当前宿主存在明显资源压力：OrbStack Helper 约 1,438% CPU、约 29.2 GiB RSS，空闲内存约 125 MiB，压缩内存约 21.2 GiB。同一容量加载在容器耗时 53.2 秒，本机 1.15 秒；只停止本任务的容量容器，未更改其他项目进程。容器性能计时不用于通过验收。本机最后核心基准：加载 1,153.5 ms、编辑 P95 0.684 ms、撤销/重做 P95 0.163/0.095 ms、重算 402.9 ms、排序 2,496.6 ms、XLSX 导出 2,246.4 ms、解析 2,374.7 ms、导入建模 1,166.5 ms，进程峰值 RSS 1,361.3 MiB。

保序快照的第一次 Chrome 复测仍未达标：普通编辑 P95 165.2 ms、筛选编辑 354.4 ms、保存期间编辑 556.1 ms；滚动 97.7 FPS、格式化滚动 58.2 FPS。保存数据与取消语义通过，无页面错误，但最终速度目标不能据此标记通过。这些失败样本保留；在本任务容器均结束后，最终源码复测通过，详见下方。桌面 Excel、其他浏览器、系统 IME 及浏览器全进程峰值内存仍未实机验收。

最终容量复测（Chrome 154，1456 × 481 CSS px，DPR 2）：加载 **1,599.2 ms**，普通编辑 P95 **16.7 ms**，滚动 **120.0 FPS**，格式化滚动 **120.3 FPS**，筛选编辑 P95 **27.8 ms**，自动保存期间编辑 P95 **96.3 ms**，五项速度门槛全部通过。保存后确认 1,000,000 个单元格、原始公式、保存中输入的最新值、最新修订号；取消编码保留原成功记录。保序快照另验证修改、删除/重新添加、撤销/重做、回滚、结构调整及重叠溢出公式恢复，未放宽性能门槛。

| 验收范围 | 证据与结果 |
| --- | --- |
| 模型、增量重算、深依赖、动态数组、结构、回滚/撤销 | 本机完整 228 项通过；OrbStack 完整 228 项通过；最后保序快照专项中的新增用例及运行时 17 项通过，环境超时轮次如实保留。 |
| 固定容量与响应目标 | 同一百万单元格/五万公式数据集；最终五项 Chrome 门槛通过；核心排序、重算、导入导出及峰值 RSS 有记录。 |
| 文件与持久化一致性 | 独立 openpyxl 生成/读取通过；CSV 引号/大小/取消、JSON 保序、IndexedDB 旧格式兼容、原子替换与取消通过。 |
| 编辑器和宿主 | Chrome 完整办公/五语言/剪贴板/冻结/只读/多实例回归，以及严格 CSP 的原生 JS、React、Vue 安装包宿主检查；自动行高的原复现流程已通过。 |
| 发布边界 | 本轮只更新本地源码与未发布候选包；原 artifacts/onlineexcel-0.1.1.tgz SHA-256 保持 d48caded02eb55ada232e451d972b7ae61a0d8a1e43aaba78c3987b83a187cd6。 |

收尾检查：最终源码的 Chrome 完整交互回归通过，自动行高原复现流程通过；实际在 M20 输入 `=SUM(2,3)`，公式模式提示显示，提交得到 5，撤销恢复为空。最终代码实际安装后的 ESM/IIFE、模块入口、声明、文件往返，以及原生 JS、React、Vue、CSP 全部通过，页面与控制台无错误。除上文明确列出的非本轮实机项目及高负载失败记录外，本轮确认的 P0/P1 均有修复和行为证据。

## Release verification: v0.1.2 (2026-10-04)

This GitHub release packages the October 3 performance/correctness fixes and the English README with editor screenshots. The library version is 0.1.2 and the Worker protocol is 2; deploy the main library, Worker, and shared chunks together. npm remains at 0.1.1; install the 0.1.2 GitHub archive to use this release.

Fresh release checks:

- OrbStack / Linux arm64 / Node 24.21.0: TypeScript checking, all 228 behavior tests (41 model, 157 formula, 17 runtime, 13 file), and ESM/IIFE/Worker/adapter/declaration builds passed. Tests ran with one Vitest worker and unchanged assertions/timeouts.
- Local Chrome: the complete built-package interaction suite passed, including five locales, formula editing, office operations, persistence/recovery, lifecycle, cancellation, and import/export. No relevant console warnings or errors were observed.
- A production build from an actually installed 0.1.2 archive passed the native JavaScript, React StrictMode, Vue, Worker extension, and strict-CSP integration suite. No window errors, rejected promises, or CSP faults were reported. The example build warns about a combined bundle above 500 kB; it includes the test harness and both frameworks.
- Independent package installation passed ESM/IIFE export parity, core/editor/XLSX entry points and file round-trip, plus TypeScript consumer compilation. The initial npm request encountered `SELF_SIGNED_CERT_IN_CHAIN`; that retry was stopped, and the check passed with `NODE_USE_SYSTEM_CA=1`. TLS verification was not disabled.
- Package contents include both READMEs, the two English screenshots, browser/Worker assets, declarations, and the framework adapters. Final distribution verification compares runtime/source bytes with the browser-tested archive and checks SHA-256 before publication.

These checks do not remeasure the million-cell performance baseline or repeat the independent openpyxl fixture run. Those results retain their October 3 scope above. Desktop Excel, other browsers, operating-system IME candidate windows, and whole-browser peak memory remain unverified.

## Demo bug fixes (2026-10-15)

Two defects were reproduced in local Chrome: Undo removed the seeded guide header formatting before any user edit, and opening the large-sheet benchmark while draft recovery was pending replaced its button label with `Resolve saved draft recovery before saving`. Inspection also found that the benchmark copied the current sheet's optional metadata and disposed autosave before import succeeded.

The demo now imports its seeded document before mounting the editor, so undo history starts with the user's edits. The benchmark opens a separate tab with a fresh workbook and no persistence controller. This leaves the original workbook, filters, protection settings, and stored recovery draft independent of benchmark loading or failure. The new tab preserves the requested editor locale. Startup failures show a retry action instead of leaving an empty editor area.

Verification in this round:

- OrbStack / Linux arm64 / Node 24: TypeScript checking, all 228 existing behavior tests, and ESM/IIFE/Worker/adapter/declaration builds passed. The container used the existing trusted CA certificate after an initial npm certificate-chain error; TLS verification remained enabled.
- Local Chrome: the complete built-package integration suite passed, including eight new demo assertions covering initial history, sample formatting, first-edit undo/redo, and cross-sheet recalculation. Existing clipboard, formula assistance, five-language, office-operation, persistence, cancellation, and file round-trip checks also passed.
- Actual demo interaction: changed E2 from 10 to 20 and observed G2 = 25,600; pasted two values and calculated their sum as 5; checked `=` guidance, undo/redo, explicit save, refresh, and draft restoration. Opened the benchmark with recovery pending, navigated to J50000, and observed its SUM formula and calculated result. The original draft then restored successfully with the earlier edit intact. Demo, benchmark, and integration-page console checks reported no application warnings or errors.
- The million-cell demo loaded successfully. This was a functional check, not a fresh FPS, P95 latency, or peak-memory acceptance run. Desktop Excel, system IME candidate windows, other browsers, and the standalone React/Vue host examples were not revalidated in this round.

Only local demo code, regression checks, and documentation changed. No new release or npm publication was performed.

## v0.1.3 发布前的优化验证（2026-12-12）

本轮以开始工作时的本地工作区为基线（`9ccf511` 加已有演示页改动）。测量时两份工作区的 SDK 版本均为 0.1.2，Worker 协议均为 2。以下性能数据采集于更新版本号之前。正式发布包的验证单独记录在文末。

### 功能与集成

- 在 OrbStack 的 Linux arm64 容器中用 Node 24.21.0 执行 `npm run check`，类型检查、239 项测试（模型 45、公式 161、运行时 19、文件 14）以及 ESM、IIFE、Worker、框架适配器和类型声明构建全部通过。
- 粘贴区域同时包含原动态数组公式和占用溢出位置的新值时，编辑器会保留新值，公式返回 `#SPILL!`，引用该位置的公式同步更新。回归覆盖单行和 3,001 行写入、撤销、重做、跨表批量计算与失败回滚。值读取验证了空白、`0`、`false`、错误值、旧 Worker 返回格式和分块版本冲突。
- 使用 `scripts/interop.py`、`scripts/interop.ts` 和 openpyxl 3.1.5 独立核对了 XLSX 往返后的数值、公式及其缓存、1904 日期系统、名称、冻结、样式、验证规则、保护、隐藏表，以及表格、批注、图片和图表的保留情况。部分包元数据和打印设置等仍会产生兼容性提示。
- 临时目录中实际安装本地 `npm pack` 生成的包，ESM/IIFE 导出、子路径、文件往返和 TypeScript 消费端检查通过。示例生产构建的原生 JavaScript、React StrictMode、Vue、Worker 扩展及严格 CSP 检查通过。安装后 `dist` 与本次构建逐文件比对一致。
- 生产示例按需加载 React 和 Vue。入口脚本由 506,602 字节降至 220,304 字节，加载全部框架后的脚本合计为 513,179 字节（两版均不计独立 Worker）。首个脚本缩小 56.5%，加载两个框架后脚本总量增加 1.3%。库本身的 IIFE 从 384,457 增至 391,120 字节。

### Chrome 159

用本机 Chrome 打开 OrbStack 提供的 `/qa` 构建页，182 项检查全部通过。另在 390 和 740 CSS 像素宽的嵌入面板上检查了工具栏、工作表区域和窄屏布局。构建页和安装示例均未观察到控制台错误或警告。

百万格测试的画布为 1,237 × 489 CSS 像素，DPR 为 2。普通编辑和筛选后编辑各 30 次，计时到编辑器显示已提交的值并再经过一帧。普通与带数字格式滚动各 180 帧。编辑反馈 P95 目标为不超过 100 ms，滚动目标为至少 50 帧/秒。

| 轮次 | Worker 加载（ms） | 普通编辑 P95（ms） | 筛选后 P95（ms） | 保存时 P95（ms） | 普通滚动（帧/秒） | 带格式滚动（帧/秒） | 读取 20 万格（ms） |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| 初次，滚动未达标 | 10,247.5 | 26.5 | 25.0 | 未测 | 120.0 | 33.5 | 61.3 |
| 刷新后通过 | 1,183.9 | 16.9 | 21.8 | 58.2 | 120.3 | 120.8 | 56.3 |
| 同页再次通过 | 1,205.0 | 17.0 | 17.7 | 33.9 | 120.0 | 119.9 | 45.2 |

初次测试期间观察到浏览器活动窗口切换，无法确定低帧率的原因。随后一次重试停留在加载提示，刷新前未取得结果，因此没有纳入计时表。刷新后的两轮分别在保存期间连续编辑 20 次，均验证了单元格和公式完整、最新版本已保存，取消编码后仍可读出上一条持久化记录。两轮压力测试后，182 项交互检查再次全部通过。

### 百万格对照

[本轮测量数据](performance-2026-12-12.json)保留分组数据、统计口径和环境信息。工作表有 10 万行、100 列，前 10 列共 100 万个非空单元格，其中 5 万条公式。在同一容器中，按基线、本轮、本轮、基线的顺序启动独立进程。下表按每版各操作的所有样本取中位数，耗时单位为 ms。负值表示耗时减少。

| 操作 | 每版样本数 | 基线 | 本轮 | 耗时变化 |
| --- | ---: | ---: | ---: | ---: |
| 修改 10 万格数字格式 | 6 | 2,346.2 | 145.2 | -93.8% |
| 撤销上述格式 | 6 | 1,746.4 | 62.7 | -96.4% |
| 重做上述格式 | 6 | 1,732.9 | 70.5 | -95.9% |
| 从 B2 识别连续数据区 | 6 | 872.4 | 129.7 | -85.1% |
| 在筛选列改单个值 | 50 | 4.56 | 0.16 | -96.6% |
| 跨线程读取 20 万个计算值 | 10 | 494.0 | 116.1 | -76.5% |
| 跨线程读取单列 10 万个值 | 10 | 207.2 | 40.6 | -80.4% |
| 按记录读取 5 万格 | 10 | 119.2 | 45.4 | -61.9% |
| 导入 2 万行百分比和日期 CSV | 6 | 2,366.7 | 313.6 | -86.7% |
| 导出指定 10 × 10 区域 CSV | 10 | 150.58 | 2.75 | -98.2% |

格式操作交替设置 `B1:B100000` 的小数位数，逐次检查撤销和重做后的公式结果。筛选条件为 B 列 ≥ 50，在 B1000 写入命中和未命中的值并核对行可见性。跨线程读取通过 Node `worker_threads` 传递消息，预热一次后计时。记录读取每块 1,000 行，共 5,000 行、10 列。CSV 通过同进程 Worker 队列，不含跨线程复制。导入写入 P1:Q20000，每次检查末行值和日期格式后撤销，导出读取 A1:J10。

`npm run bench` 每版运行两次，均往返 1,000,000 格，核对 100 个抽样行，文件均为 4,285,289 字节。进程峰值 RSS 中位数从 1,892.5 降至 1,779.8 MiB，涵盖初始数据、历史、排序、导出、导入和重建的模型。排序从 7.04 降至 5.22 秒，解析 XLSX 从 8.10 降至 6.65 秒，导出从 6.00 变为 5.88 秒。

同一套基准下，初次建模从 2.81 增至 3.48 秒，依赖重建从 0.74 增至 1.21 秒，全量重算从 1.00 增至 1.08 秒。模型层单格编辑 P95 从 3.64 增至 3.85 ms，撤销 P95 从 1.06 增至 1.38 ms。每版只有两次整套运行，且每次只撤销 5 步。两个版本的测量期间还有其他本机任务运行，不宜将这些读数外推到其他设备或负载。

### 独立复核

- 将优化前后两个同版本构建的客户端与 Worker 交叉配对，四种组合在 Node 线程间全部通过。检查了空白和错误值、公式与溢出归属、样式、分块读取版本冲突、读取上限和撤销。正式发布后主库与 Worker 的版本必须一致。
- 按相同顺序交替测试两版，预热 100 轮后每版执行 2,000 轮写入、撤销和重做，每步核对公式。模型层 P95 依次从 0.123、0.075、0.069 ms 变为 0.112、0.062、0.059 ms，不含消息传递和绘制。另做 20 轮筛选测试，批量修改 500 个筛选值的中位耗时从 3.70 降至 1.69 ms。
- 每版 8 次独立建模并验证 496 个公式结果。初次建模为 1.97 和 1.90 秒，依赖重建为 582 和 591 ms，全量重算为 723 和 600 ms。结合整套运行的结果，暂不认定建模、依赖重建或全量重算能稳定加速。
- 每版各计算 6 次 `SUM(B1:I100000)`，结果均为 39,996,000。耗时从 782 降至 695 ms，执行前强制 GC 到执行后采样的堆增量从 86.35 降至 30.55 MiB。此处测量的是采样差值，不能据此推算峰值。
- 预热后另做 8 组配对重算，在重建依赖和强制 GC 后开始计时。全量重算中位耗时从 698 变为 654 ms，主线程 CPU 用时从 688 变为 639 ms。
- 用同一份 6,136,675 字节的未排序 XLSX，每版分别读取 4 次。每隔 97 行核对全部 10 列，按 B 列降序排序后，检查全部行的顺序和 5 万个公式结果。解析耗时为 7.42 和 7.57 秒，建模为 2.10 和 1.98 秒，排序为 4.89 和 3.87 秒，导出为 3.76 和 3.52 秒。8 次导出均为 4,284,162 字节，逐项校验解压后各部分的 SHA-256，内容一致。此处使用了相同输入，未执行整套基准中的 50 次编辑，输出文件大小因此与整套基准不同。两种流程里排序均有改善，文件解析和导出仍有波动。
- 在独立进程里重复读取上述文件，每版各两次，强制 GC 后采样。保留解析快照时，Node 堆内存从 190.7 降至 160.2 MiB，同时保留快照和工作簿模型时，从 338.5 降至 268.7 MiB。另在空表上给 100 万格设置再取消粗体，保留两条撤销记录，堆内存从 336.3 降至 290.6 MiB。

复现标准基准时，在 OrbStack 中执行 `npm run check` 和 `npm run bench`。再运行 `npm run qa:serve`，在 Chrome 的 `/qa` 页面依次运行交互、百万格性能和自动保存检查。标准命令不包含上述临时对照脚本。性能采样来自共享机器。未验证桌面 Excel、其他浏览器、系统输入法候选窗及整个浏览器进程的峰值内存。

## Release verification: v0.1.3 (2026-12-12)

[GitHub Release v0.1.3](https://github.com/SamuelSupe/onlineexcel/releases/tag/v0.1.3) includes the demo fixes and the large-workbook optimizations above. Use the release archive and its matching `SHA256SUMS`. The npm registry still serves 0.1.1.

- A clean installation from the lockfile in OrbStack (Linux arm64, Node 24.21.0) passed TypeScript checks, all 239 tests, and production builds. Regenerating the 187-function catalog produced identical JSON and Markdown files.
- Chrome passed 182 editor checks with zero page errors. An independent installation of the 0.1.3 archive passed ESM/IIFE export parity, XLSX round-trip, and TypeScript consumer checks. The production example passed 35 checks in Chrome, including JavaScript, React StrictMode, Vue, and Worker extensions under strict CSP. Neither page logged warnings or errors.
- Both the 0.1.2 and 0.1.3 clients initialized and calculated correctly with their matching Workers in Node worker threads. Both mixed-version combinations failed at initialization with `PROTOCOL_MISMATCH` as expected. Deploy the main library, Worker, and shared chunks together even though both releases use protocol 2.

The million-cell measurements and openpyxl results above were obtained before the version bump. Release verification did not repeat those runs or test desktop Excel, other browsers, or system IME candidate windows.
