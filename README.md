# GMR 供需管理工具

把 GMR 表 / 客户 FCST / 833 订单表 / 未交货订单 / 每周物料盘算 五份 Excel 读进来，
自动算出 Order / Intake / Supply / Shortage，在界面上看缺口热力图，并导出与现有 GMR 表同格式的 Excel。

> v1.1（本次优化）：交互改成"四步引导 + 诊断式报错"，鲁棒性重写（校验后替换、不可变快照、
> 按内容定位列、全量问题清单）。审核报告与逐条改动见 **[docs/REVIEW.md](docs/REVIEW.md)**。

## 快速开始

```bash
python -m pip install openpyxl

# 1) 打开界面（数据目录为空也行，页面上会引导导入）
python -m gmr_core.cli serve --data ../WK2647-GMR

# 2) 没有数据想先看效果：生成一套虚构演示数据
python -m gmr_core.cli demo  --out ../demo-data
python -m gmr_core.cli serve --data ../demo-data

# 3) 与现有 GMR 表逐格比对（验收"算得对"）
python tools/compare_with_gmr.py --data ../WK2647-GMR
```

界面里的「没有数据？先看示例」和 `demo` 命令是同一套逻辑（`gmr_core/demo.py`），
生成的全部是虚构数据，不含任何客户信息。

## 用户流程

```
双击启动 → 首次选一次数据目录（会记住）→ 浏览器自动打开 → 拖入 5 份 Excel → 看缺口 → 导出
```

- **数据目录只问一次**：选择写进 `%LOCALAPPDATA%\GMR\config.json`，以后启动直接复用；
  想换在页面里换（「数据与导入」页底部 → 更换目录），或双击 `选择数据目录.bat`；
- **端口固定 8765**：被占用时弹窗让你选——旧的 GMR 占着就问"关掉旧的并启动 / 停止"，
  别的程序占着就问"换端口启动 / 停止"；也可 `--port` / `GMR_PORT` 指定并记住；
- 页面分三个页签：**缺口看板 / 数据与导入 / 原始数据**（当前页高亮，没数据时后两个置灰）；

| 页签 | 用途 |
|---|---|
| **缺口看板** | 计算后的 P/N × 周缺口矩阵、四行明细、筛选排序、导出 |
| **数据与导入** | 导入/更换 5 份 Excel，看每份文件的状态、行数与问题 |
| **原始数据** | 只读浏览导入进来的 5 类表（可搜索、分页），以及导入记录与人工调整记录 |

- **当前周有明确标签**：顶栏「当前周」下拉只改变高亮与过去周淡化；FO 缺 / Open PO / Total
  按表格首周→末周计算，不受当前周选择影响。**右键点表格里任意一个周列**，可直接把该列设为当前周；
- **四步引导**：导入 → 校验 → 看缺口 → 导出，缺哪份、卡在哪一步都写在页面上；
- **按表头认数据**：插列、删列、换 sheet 名、改文件名都不影响；认不出会明确说哪一份不行；
- **不静默丢数**：日期认不出、数量非数字、12NC 没有物料认领、订单落在窗口外，全部进问题清单
  （带文件 / 工作表 / 行号 / 列名 / 修法），导出后可复制给同事；
- **校验后替换**：新文件解析通过才替换旧文件，旧文件归档到 `archive/`，传错不会毁掉本周数据；
- **修改要过两道门**：点「修改数据」进入修改模式 → 改完点「提交修改」→ 弹窗逐条核对并填写原因
  → 才写入。系统原始数据永远不被覆盖，可切换「仅系统值 / 含人工调整」，也能逐条撤销；
- **导出前检查**：先告诉你会写多少组、跳过几个人工组、有几个格与模板原值不同。

### 人工调整（修改数据）

1. 在「缺口看板」点 **修改数据**，展开的明细行里 Order / Intake / Supply 与 Stock 变成可输入；
2. 改完底部出现 **N 处待提交**，点 **提交修改…**；
3. 弹窗逐条列出「物料 / 行 / 周 / 原值 → 新值」，**必须填写原因**才能提交；
4. 提交后缺口立即重算，改动标记为橙色，并写入 `数据目录/.gmr-overrides.json`；
5. 撤销：**原始数据 → 导入 / 调整记录**，可逐条撤销或清空全部。

> 设计取舍：人工值只做"叠加"，不动系统基线。所以任何时候都能切回系统值对照，
> 也不会因为改错而污染原始数据。

## 目录

```
gmr-tool/
├── gmr_core/
│   ├── week.py          周编码（WK2647 / W47 2026 / 2026 年 53 周）
│   ├── normalize.py     料号·型号·日期·数值归一（容忍脏值）
│   ├── problems.py      问题模型（block/warn/info + 定位 + 修法）
│   ├── ingest.py        5 类文件读取（表头驱动 + 行级诊断）
│   ├── classify.py      12NC 覆盖检查 / 归类异常清单
│   ├── engine.py        计算引擎（人工组整组跳过）
│   ├── export_gmr.py    导出（sheet/列/行全部按内容定位）
│   ├── store.py         数据目录清单（原子登记、去重、归档、认领）
│   ├── rules.py         口径常量（可读 config/rules.yaml）
│   ├── demo.py          虚构演示数据生成器
│   ├── server.py        本地服务 + API（不可变快照）
│   └── web/index.html   界面
├── config/rules.yaml    口径配置（客户确认的 12 条规则）
├── tools/               make_demo_data.py（演示数据）/ compare_with_gmr.py（逐格比对）/ ui_smoke.mjs（前端冒烟）
├── build/               打包与启动脚本（mac / windows）
└── tests/               93 个测试（自建样本 + 真实样本；无真实样本时 11 个自动 skip）
```

## 命令行

```bash
python -m gmr_core.cli check --data ../WK2647-GMR              # 只校验，打印问题清单
python -m gmr_core.cli run   --data ../WK2647-GMR --out out    # 算 + 导出，附 Top 风险
python -m gmr_core.cli serve --data ../WK2647-GMR --port 8765  # 指定端口
python -m gmr_core.cli demo  --out ../demo-data                # 生成演示数据
python -m unittest discover -s tests                           # 跑测试
```

环境变量：`GMR_DATA_DIR`（数据目录）、`GMR_PORT`（端口）、`GMR_NO_BROWSER=1`（不自动开浏览器）、
`GMR_RULES`（指定 rules.yaml）、`GMR_NODE`（前端冒烟测试用的 node 路径）。

## 表格格式的容错能力

刻意**不依赖列号与固定 sheet 名**：

| 维度 | 做法 | 效果 |
|---|---|---|
| 找 sheet | 关键字模糊匹配 | `订单总表-20260224` → `订单总表-20261201` 照读 |
| 找列 | 表头文字 + 别名，精确优先，一列只归属一个字段 | 插列、删列、调换顺序都不影响；`PO` 不会误命中 `Customer PO` |
| 找行标签列 | 按内容识别（Order/Intake/Supply/Shortage） | GMR 表该列表头是空的也能定位 |
| 找周列 | 列头文字解析 | `WK2647` / `W47 2026` / `2026W47` / `W272027` 全认 |
| 编号多行 | 按「有没有序号/SKU」识别订单行 | 833 一个订单占 3 行，后两行（入库数/交货数/欠交）静默跳过并汇总提示 |
| 多版本文件 | 同类型取文件名周次最新的一份，`自留版/副本/备份` 跳过 | 目录里同时有 WK2633 自留版与 WK2647 时不会算错版本 |
| 数值 | 千分位、全角、带单位、Excel 浮点 | `1,200` / `1200.5` / `1200pcs` / `#VALUE!` 各有明确处理 |
| 脏值 | 进问题清单，带行列与修法 | 不静默跳过，也不整次失败 |
| 缺列 | 进 `missing` + 界面红字 | 阻断时会说清楚要补哪一列 |

改列名时只需在 `gmr_core/ingest.py` 顶部的别名字典里加一项。

## 口径（2026-12-01 客户确认，2026-12-04 补充）

| 项 | 规则 |
|---|---|
| Order | 833「要求入库交期」数量 × 用量，**整体提前一周** |
| Intake | FCST `Unconstr Snapshot` 数量 × 用量，不偏移；国内 A17 另加 CN 来源（AG ID - Name (RS)=`1045 Flux RGBWWIC SL`、Product Description 含 `CN` 的行按周求和 × 用量），配置见 `config/rules.yaml` |
| Supply | 未交货订单「到货时间」数量，不偏移；到货时间早于预测窗口时按真实周落 Supply（自动扩展窗口，GMR 模板须有该周列）并提示；「处理中」等无日期行不落周并告警 |
| Stock | 每周物料盘算「金鼎胜库存数量」 |
| 缺口 | 库存 + 累计 Supply − 累计 Order − 累计 Intake |
| 三项汇总 | FO / Open PO / Total 均按**表格首周 → 末周**计算，每周做表随周列自动滚动；当前周只用于高亮，不影响这三项 |
| 用量 | 按 12NC 取 FCST `Base UOM to PCE`（延展包 1 / 带线连接器 4 / I·L 型 4 / 卡扣 10 / 螺丝 10） |
| 人工组 | 越南版两组（`OB-40962400-06\|442296444861`、`YYDF-000000-000A17\|442296664301`，Description 含 Vietnam/越南）只自动算 Intake（FCST 12NC `929004610401`），Order/Supply/Stock 保留 GMR 手工值与人工调整，程序不覆盖 |
| 物料主键 | `P/N + PH-12NC`（P/N 有重复，不能只用 P/N）；A17 国内/越南 PH-12NC 相同，按 Description 区分 |
| 控制器汇总 | 国内 A17 / 室外 A18 的 Intake、Order 按 `config/rules.yaml` 配置的电源规格组汇总 |
| 833 已出货 | 交货优先级为 `ok` 的订单不计入 Order（库存表已是本周最新库存，避免重复扣减） |
| 看板排序 | 默认按 GMR 表行顺序，可切换缺口/库存等排序 |
| 悬停说明 | 每个计算数值显示计算口径，并附本周命中的源数据实际值（833 / FCST / 未交货 / 库存），便于核对 |
| 导出命名 | 下载文件名与上传的 GMR 表一致，不再拼周次 |
| 导出公式 | 公式只引用单元格/列，不写结果数字：控制器 A17/A18 沿用模板样式按当前周引用同周电源行（如 `=CT2+CT10+...`）；其余物料用隐藏「GMR源数据」明细表做 SUMIFS；Shortage/FO/Open PO/Total 按表格首周→末周引用本周数据 |
| 导出表头 | 第一行周列按 `WKYYXX` 自动矫正（如 2026 年第 53 周 = `WK2653`），原表头错误写入导出前检查告警 |
| 零值显示 | Intake（及 Shortage）的 0 明确显示 `0`；Order / Supply 的 0 留空，避免看花眼。Excel 与看板一致 |
| 导出清理 | 计算窗口内的周一律按本周结果重写：本周无值的周清空 GMR 模板里残留的上周手工值（越南人工组的 Order/Supply 除外，保留手工值）；窗口外的历史周保留原值 |
| 未归类 12NC | 进「归类异常清单」，不计入需求、不静默丢弃 |

## 打包

| 平台 | 命令 | 产物 | 用户怎么用 |
|---|---|---|---|
| macOS | `bash build/build_mac.sh` | `GMR-mac-<arch>.zip`（内含 `GMR.app`） | 双击 .app |
| Windows | 双击 `build\build_windows.bat` | `GMR-windows.zip`（内含 `GMR.exe`） | 双击 .exe |

> PyInstaller 不支持交叉编译：Windows 包需在 Windows 上打，或推 tag 让
> `.github/workflows/build.yml` 自动构建两个平台。
> 用户数据在 `~/Documents/GMR/data`（mac）或 `我的文档\GMR\data`（win）。

## 测试

```bash
python -m unittest discover -s tests
```

- `test_pipeline.py`（33）：归一 → 解析 → 计算 → 导出 → 清单，用 `tests/fixtures.py` 现场生成的小样本；
- `test_server.py`（10）：真起 HTTP 服务，走导入/去重/坏文件不毁数据/导出/换周/删除；
- `test_overrides.py`（9）：修改模式的校验/落盘/重算/留痕/撤销、原始数据分页搜索、重启后仍在；
- `test_ui_smoke.py`（2）：用 Node + 极简 DOM 真跑前端脚本，含修改模式与原始数据页渲染；
- `test_calc_real.py` / `test_real_headers.py`（11）：需要客户真实样本 `WK2647-GMR/`（不入库），
  没样本时自动 skip。样本在位时**全部执行**，是"算得对"的验收基准。
