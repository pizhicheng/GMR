# GMR 供需管理工具

把 GMR 表 / 客户 FCST / 833 订单表 / 未交货订单 / 每周物料盘算 五份 Excel 读进来，
自动算出 Order / Intake / Supply / Shortage，在界面上看缺口热力图，并导出与现有 GMR 表同格式的 Excel。

## 目录

```
gmr-tool/
├── gmr_core/            内核（可独立命令行运行）
│   ├── week.py          周编码（WK2647 / W47 2026 / 2026 年 53 周）
│   ├── normalize.py     料号·型号·日期归一
│   ├── ingest.py        5 类文件读取 + 告警
│   ├── engine.py        计算引擎
│   ├── export_gmr.py    导出（以现有 GMR 表为模板原位写回）
│   ├── server.py        本地服务 + API
│   └── web/index.html   界面
├── config/rules.yaml    口径配置（客户确认的 12 条规则）
├── build/               打包与启动脚本（mac / windows）
├── release/             打包产物
└── tests/               39 个测试（含真实数据回算）
```

## 源码运行

```bash
python3 -m pip install openpyxl
python3 -m gmr_core.cli serve --data ../WK2647-GMR        # 打开界面
python3 main.py                                            # 同 .app 的运行方式（数据在 ~/Documents/GMR）
python3 -m gmr_core.cli run   --data ../WK2647-GMR --out out   # 命令行导出
python3 -m unittest discover -s tests                     # 跑测试
```

## 打包

| 平台 | 命令 | 产物 | 用户怎么用 |
|---|---|---|---|
| macOS | `bash build/build_mac.sh` | `GMR-mac-<arch>.zip`（内含 `GMR.app`） | 双击 .app |
| Windows | 双击 `build\build_windows.bat` | `GMR-windows.zip`（内含 `GMR.exe`） | 双击 .exe |

> PyInstaller 不支持交叉编译：Windows 包需在 Windows 上打，或推 tag 让
> `.github/workflows/build.yml` 自动构建两个平台。

## 用户流程（v1.1 起不需要手动整理文件）

```
下载 → 双击 → 浏览器自动打开 → 把 5 个 Excel 拖进页面 → 出结果
```

- 文件类型自动识别（GMR / FCST / 833 / 未交货 / 物料盘算）
- 同类型文件自动替换，换周只需再拖一次
- 数据保存在 `~/Documents/GMR/data`（mac）或 `我的文档\GMR\data`（win）

界面：`docs/screenshot-empty.png`（导入页）、`docs/screenshot.png`（数据页）

## 表格格式的容错能力

刻意**不依赖列号与固定 sheet 名**：

| 维度 | 做法 | 效果 |
|---|---|---|
| 找 sheet | 关键字模糊匹配 | `订单总表-20260224` → `订单总表-20261201` 照读 |
| 找列 | 表头文字 + 别名 | 插列、删列、调换顺序都不影响 |
| 找行标签列 | 按内容识别（Order/Intake/Supply/Shortage） | GMR 表该列表头是空的也能定位 |
| 找周列 | 列头文字解析 | `WK2647` / `W47 2026` / `2026W47` / `W272027` 全认 |
| 缺列 | 进 diag.missing + 界面红字 | 不静默跳过 |

改列名时只需在 `gmr_core/ingest.py` 顶部的别名字典里加一项。

## 口径（2026-12-01 客户确认）

| 项 | 规则 |
|---|---|
| Order | 833「要求入库交期」数量 × 用量，**整体提前一周** |
| Intake | FCST `Unconstr Snapshot` 数量 × 用量，不偏移 |
| Supply | 未交货订单「到货时间」数量，不偏移 |
| Stock | 每周物料盘算「金鼎胜库存数量」 |
| 缺口 | 库存 + 累计 Supply − 累计 Order − 累计 Intake |
| 窗口 | 当前周 → FCST 末尾周（滚动） |
| 用量 | 按 12NC 取 FCST `Base UOM to PCE`（延展包 1 / 带线连接器 4 / I·L 型 4 / 卡扣 10 / 螺丝 10） |
| 人工组 | 越南版两组（`OB-40962400-06\|442296444861`、`YYDF-000000-000A17\|442296664301`）四个数人工维护，程序不覆盖 |
| 物料主键 | `P/N + PH-12NC`（P/N 有重复，不能只用 P/N） |
