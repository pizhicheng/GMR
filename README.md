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
python3 -m gmr_core.cli run   --data ../WK2647-GMR --out out   # 命令行导出
python3 -m unittest discover -s tests                     # 跑测试
```

## 打包

| 平台 | 命令 | 产物 |
|---|---|---|
| macOS | `bash build/build_mac.sh` | `release/GMR-mac-<arch>.zip` |
| Windows | 双击 `build\build_windows.bat` | `release\GMR-windows.zip` |

> PyInstaller 不支持交叉编译：Windows 包必须在 Windows 机器上打，或推 tag 让
> `.github/workflows/build.yml` 自动构建两个平台。

## 分发包结构

```
GMR-mac-arm64/
├── GMR                    可执行文件
├── _internal/             运行时依赖
├── data/                  把 5 个 Excel 放这里
├── 启动 GMR.command       双击运行（macOS）
└── 使用说明.txt
```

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
