# GMR 供需管理软件 —— 数据字典与技术方案

| 项 | 内容 |
|---|---|
| 文档版本 | v0.1（草案，待业务确认） |
| 编制日期 | 2026-12-01 |
| 数据样本 | `WK2647-GMR/`（从 `WK2647-GMR.rar` 解压，17 项） |
| 目标 | 做一款 macOS / Windows 本地软件，统一管理与计算这批表格的数据 |
| 文档状态 | 第 1–7 章为**已核实的现状事实**；第 8 章为**从 Excel 公式反推、需确认**；第 9–10 章为**待你决策**；第 11–14 章为方案 |

---

## 目录

1. [业务链条与数据流](#1-业务链条与数据流)
2. [文件清单与角色](#2-文件清单与角色)
3. [字段字典 · Signify 预测（FCST）](#3-字段字典-signify-预测fcst)
4. [字段字典 · GMR 物料风险表（核心）](#4-字段字典-gmr-物料风险表核心)
5. [字段字典 · 订单 / 采购 / 升级 / 价格](#5-字段字典-订单-采购-升级-价格)
6. [时间维度统一规则](#6-时间维度统一规则)
7. [数据质量问题清单](#7-数据质量问题清单)
8. [计算逻辑（反推，待确认）](#8-计算逻辑反推待确认)
9. [待确认问题（决策清单）](#9-待确认问题决策清单)
10. [设计原则](#10-设计原则)
11. [技术框架方案](#11-技术框架方案)
12. [数据模型（SQLite）](#12-数据模型sqlite)
13. [里程碑与验收标准](#13-里程碑与验收标准)
14. [附录 · 术语表](#14-附录-术语表)

---

## 1. 业务链条与数据流

这是一条 **Signify（昕诺飞）→ KingUnion / 金鼎胜（惠州）→ 二级供应商（天宝 Tenpao、众耀 ZOYO、Liteon、THK）** 的供需链。KingUnion 位于中间，是唯一的"人工中枢"：把客户成品级预测拆到物料级，再向二级供应商下采购、催料、申请提前或推迟。

```
Signify IBP 系统
   │  ① WK2647 FCST KingUnion.xlsm          12NC 级 周/月 需求（5 个 Key Figure）
   ▼
KingUnion PMC（人工中枢）
   │  ② GMR 表（WK47 GMR）               ★核心★  12NC 需求 → 物料 P/N 级
   │      输入：Stock / Open PO / FO(firm order)
   │      输出：Order / Intake / Supply / Shortage 四行 × 每周
   │  ③ GMR电源规格整理公式表            12NC → 电源规格 的反向聚合
   │  ④ 833订单管理表                    成品 SKU 级订单 + 每日入库/交货/欠交
   ▼
   ├── ⑤ PO Details / 金鼎胜未交货订单   向天宝/ZOYO 下的采购订单及在途
   ├── ⑥ FAP3Escalation（pull in / push out）  向 Signify 申请提前 / 推迟
   ├── ⑦ 价格表（Signify 审核单价）       成本 & OB 风险金额
   └── ⑧ 每周物料盘算填写                反发给供应商确认的三个数
```

**核心耦合点：`12NC`（成品料号）与 `P/N`（物料内部代码）多对多；单机用量 `Total Usage` 目前恒为 1。**

### 关键实体对照

| 概念 | 举例 | 出现位置 |
|---|---|---|
| 成品 12NC | `929004610402` | FCST、833 表、GMR 表 F 列、电源规格表 |
| 物料内部代码 P/N | `OB-40962400-05` | GMR 表 E 列、PO Details、物料盘算、FAP3 EMS Part No. |
| Signify 侧物料 12NC（PH-12NC） | `442296444851` | GMR 表 K 列、价格表、PO Details |
| 厂内料号 MPN / TP PN | `S020AYV2400083-L003464C-NH0R` / `L003464C-NH0R` | GMR 表 L 列、价格表、FAP3 SOC |
| 产品族 AG / Family | `1045 Flux RGBWWIC SL`、`1054 Neon RGBWWIC outdoor SL`、`1053 Flux RGBWWIC outdoor SL`、`1049 Flux RGBWWIC SK` | FCST、电源规格表、Summary/Balance 页 |

---

## 2. 文件清单与角色

| # | 文件 | 大小 | Sheet | 角色 | 数据量 |
|---|---|---|---|---|---|
| 1 | `WK2647 FCST KingUnion.xlsm` | 2.0 MB | Read me / Intake Plan / Summary / Balance / Comparison / +3 hidden | 客户官方预测（12NC × 周） | 55 个 12NC × 5 Key Figure = 275 行 |
| 2 | `KingUnion GMR WK2647.xlsx` | 133 KB | WK47 GMR / 实单 / PO Details | ★核心物料供需平衡表 | 137 行 = 26 组 × 4 行；25 个唯一 P/N |
| 3 | `KingUnion GMR WK2633 - 自留版.xlsx` | 124 KB | WK28 GMR / 实单 / PO Details | 历史版本（第 28 周），结构与 #2 完全一致 | 同上 |
| 4 | `pull in and push out/KingUnion GMR WK2647.xlsx` | 133 KB | 同上 | #2 的副本，**数据区域逐格相同**（md5 不同仅为保存元数据差异） | 同上 |
| 5 | `833订单管理表-2026-11-17-V2.xlsx` | 2.2 MB | 订单总表 / 日产能 / Sheet1–4 | 成品 SKU 订单 + 每日入库/交货/欠交 | 1058 个订单，604 个日期列 |
| 6 | `GMR电源规格整理数据整合公式表-WK2647.xlsx` | 40 KB | 电源+控制器 / 配件 / Sheet3 | 电源规格 → 12NC → 周需求 | 电源+控制器 73 行、配件 20 行 |
| 7 | `金鼎胜未交货订单-需要推迟的订单需求.11.26.xlsx` | 1.3 MB | Sheet1 | 供应商未交订单池（需 push out 的候选） | 申报 104 万行（实际约 1 屏有效行） |
| 8 | `833电源价格/000-833-金鼎胜价格-(Signify 审核单价）-…xlsx` | 324 KB | 2026.07.03 / 2025-11-28 / 报价 / 20260501 | 4 个时间版本的报价 | 每版约 40 行 |
| 9 | `833电源价格/V2-OB物料整理文件(带单价）.xlsx` | 52 KB | OB物料 | GMR 表 + 单价/金额 —— 缺料"金额化"口径 | 73 行 |
| 10 | `每周物料盘算填写-2026.11.18.xlsx` | 11 KB | Sheet1 | 反发给供应商确认的三个数 | 24 个物料 |
| 11 | `pull in and push out/FAP3Escalation-…2026.11.18.xlsx`<br>`… - 控制器.xlsx`<br>`…-越南美规.xlsx` | 各 105 KB | ReadMe / EscalationPODetails / MD | Signify 供应商升级（pull in/push out）标准模板 | 3 / 1 / 2 条数据行 |
| 12 | `记录到了10.13订单.txt` | 0 B | — | **空文件**（压缩包内本身即为 0 字节） | — |
| 13 | `企业微信截图_17938474715501.png`<br>`填写备注.png`<br>`预测手工单数量.png` | — | — | 调价对照 / FAP3 填写规则 / 手工单数量 | — |

> 另：`~$KingUnion GMR WK2633 - 自留版.xlsx` 是 Excel 锁文件（`~$*`），必须跳过。

### 三个 FAP3 文件的差异（已逐行核对）

| 文件 | 内容 |
|---|---|
| `…2026.11.18.xlsx`（无后缀） | 全部 3 条：TB 电源 × 2 + ZOYO 控制器 × 1 |
| `… - 控制器.xlsx` | 仅 ZOYO 控制器 1 条 |
| `…-越南美规.xlsx` | 仅 TB 电源（越南/美规）2 条 |

即：**同一个模板按物料类别拆成多个版本分别发给不同的 Signify 对接人。**

---

## 3. 字段字典 · Signify 预测（FCST）

### 3.1 `Intake Plan` 主数据列

| 列 | 字段 | 含义 | 值域 / 样例 |
|---|---|---|---|
| 1 | Version | 版本 | 恒 `Unconstr.`（未约束） |
| 2 | Location ID | Signify 地点 | `11007033_NL06`、`11028813_NL06` |
| 3 | MRP Controller | 物料计划员代码 | `3A1` |
| 4 | Product ID | 成品 12NC | `929004610702` |
| 5 | Product Description | 品名 | `HUE FLUX STRIP LIGHT 6M EU` |
| 6 | AG ID - Name (RS) | 产品族（Family/AG） | `1045 Flux RGBWWIC SL` |
| 7 | Base UOM to PCE Conversion | 单位换算 | `1`（1 SE = 1 PCS） |
| 8 | Total Replenishment Leadtime | 补货提前期 | `42`（PDT+1） |
| 9 | Plant Specific Material Status | 12NC 的 PIPO 状态 | 多数空 |
| 10 | Key Figure | 指标类型 | 见下表 5 种 |
| 11 | Total (>8Wks) | 8 周以后合计 | 数值 |
| 12… | `W39 2026 … W45 2027` | 周列（共 60 个周列 + 2 个月列） | 数值 |

### 3.2 Key Figure 五种（`Read me` 页原文）

| Key Figure | Read me 定义 | 中文理解 |
|---|---|---|
| `Production Requested (Vendor)` | Open PO（不包含已 create LA 的 PO） | 客户已下实单 |
| `Vendor Intake Plan - Unconstr - Snapshot (N)` | intake demand | 未约束的预测需求 |
| `Production Confirmed` | PO 交期（ETD base，根据 AB date 转化成 ETD，若没交…） | 我方已承诺的交期 |
| `Vendor Intake Plan - Supplier Input (N)` | intake confirmation | 供应商反馈确认 |
| `BALANCE (Excel)` | Balance | 缺口（负数 = 缺料） |

**这 5 个 Key Figure 与 GMR 表的 4 行标签一一对应**（见第 4 章），是整个模型的骨架。

### 3.3 其他 Sheet

| Sheet | 结构 | 含义 |
|---|---|---|
| `Summary` | 行：Family / AG / Total Replenishment LT；列：`2026.011 … 2027.011` + Grand Total | 产品族 × 月 汇总 |
| `Balance` | 行：Family / AG；列：`2026W50 …` 周 | 各族周度缺口，含 `Grand Total` 行 |
| `Comparison` | 列：`SuoM Delta`；源标注 `Source Location WK N-1`、`\\cnhshacdc1na002.lux.intra.lightin…` | **与上周版本逐格差异** —— 软件需原生支持这个能力 |
| `SapIbpChartFeeder`、`SAP IBP Formatting Sheet`、`VendorSubName` | 隐藏页 | 系统辅助，可忽略 |

> `Comparison` 页证明：**"周版本快照 + 周环比差异" 是业务的既有刚需，不是附加功能。**

---

## 4. 字段字典 · GMR 物料风险表（核心）

文件：`KingUnion GMR WK2647.xlsx` › Sheet `WK47 GMR`（137 行 × 339 列）

### 4.1 结构：每个 P/N 固定 4 行一组

第 23 列（W）为行标签，循环四行：

| 行标签 | 业务含义 |
|---|---|
| `Order` | 客户实单（FO）在该周的出货需求 |
| `Intake` | 我方**要求**供应商在该周到料的数量 |
| `Supply` | 供应商**已确认**可到料的数量 |
| `Shortage` | 滚动净缺口（库存 + 累计供给 − 累计需求） |

26 组 = 25 个唯一 P/N + 1 组 P/N 空白（该组 Type 仍为 `TB电源`、PH-12NC = `442280134651`）。

### 4.2 主数据列（A–V）

| 列 | 字段 | 含义 | 值域 / 样例 |
|---|---|---|---|
| A | Risk | 占位 | 空 |
| B | GMR Review Input 31July | 客户评审输入 | 空 / 文本 |
| C | Urgency | 紧急度 | — |
| D | **Type** | 物料大类 | `TB电源`(60 行)、`ZOYO`(12)、`liteon`(8)、`THK线束连接器`(4)、`THK电源五米延长线`(4)、`THKI型连接器`(4)、`THKL型连接器`(4)、`室内安装14.5*6卡扣`(4)、`螺丝`(4) |
| E | **P/N** | 物料内部代码 | `OB-40962400-06` |
| F | Including product 12NC | 该物料覆盖的成品 12NC，**换行分隔、一对多** | `929004610401\n929004610801\n929004610601` |
| G | Description | 物料描述 | `IP20美规20WUL+CUL`、`IP44欧规30WCE` |
| H | Total Usage | 单机用量 | 恒 `1` |
| I | Unit | 单位 | `PCS` |
| J | Manufacturer | 制造商 | 天宝 / ZOYO / liteon / THK |
| K | **PH-12NC** | Signify 侧物料 12NC | `442296444861` |
| L | **MPN** | 厂内料号 | `S020AXU2400083`、`E030LPV2400125-L003462C-NH0R` |
| M | MOQ | 最小订量 | `1000` / `3000` / `5040` |
| N | MPQ | 最小包装量 | `1` |
| O | L/T(weeks) | 采购提前期（周） | `10` / `12` / `15` |
| P | Urgency | 缺料性质 | `1`=实单缺料，`2`=预测缺料 |
| Q | Reason | 人工备注 | `实单缺料\n备料1W`、`越南天宝1.28电源交期` |
| R | Risk | 风险等级 | `H` / `M` / `L` |
| S | **Stock** | 现有库存 | 数值 |
| T | **FO shortage** | 库存 − 实单累计 | 可为负 |
| U | **Open PO** | 采购在途未交 | 数值 |
| V | **Total shortage** | 库存 + Open PO − 窗口内累计需求 | 可为负 |
| W | 行标签 | Order / Intake / Supply / Shortage | — |
| X… | `WK2530 … WK2745` | ISO 周列（第 24 列起，共 121 列） | 数值 |

### 4.3 周列编码

`WK2530 … WK2552`（2025 年，23 周） → `WK2601 … WK2653`（**2026 年有 53 周**） → `WK2701 … WK2745`（2027 年）。

### 4.4 同文件其他 Sheet

**`实单`**：`Product ID / Product Description / WK51 … WK50`
- 成品级实单周分布，滚动 52 周
- **周列起点从 `WK51` 开始，与主表 `WK2530` 不同** ← 这是"时间 buff"的一个落点

**`PO Details`**（120 行 / 68 个 PO / 21 个物料内部代码）

| 列 | 字段 | 说明 |
|---|---|---|
| 1 | 采购订单号 | `JDSCGDD25050908`、`CGDD028708` |
| 2 | 订购日期 | 混存 `2025/3/10` 文本与日期型 |
| 3 | 12NC | Signify 侧 `442296444851`（与 GMR 表 K 列同源） |
| 4 | 物料编码 | MPN 主体 `L003464C-NH0R` |
| 5 | 物料内部代码 | P/N `OB-40962400-05` |
| 6 | 订单数 | 下单数量 |
| 7 | 已入库数量 | |
| 8 | 待入库数量 | 27 行非空 |
| 9 | 计划交货日期 | **几乎全空** |
| 10 | 行项目备注 | 几乎全空 |
| 11 | 计量单位 | `PCS` |
| 12 | 行项目号 | 空 |
| 13 | 初始需求交期 | 空 |
| 14 | PMC需求交期 | 空 |
| 15 | 工厂 | 恒 `JDS` |
| 16 | 供应商名称 | `Tenpao`(77) / `Zoyo`(39) / `liteon`(4) |
| 17 | 制造商名称 | 同上 |

> **重要**：PO Details 里"计划交货日期 / PMC需求交期"大面积空白，说明"在途按周分布"目前是人工填到 GMR 表的 `Supply` 行里的，而不是从 PO 系统自动带出。这正是软件可以补上的最大一块。

---

## 5. 字段字典 · 订单 / 采购 / 升级 / 价格

### 5.1 `833订单管理表` › 订单总表（成品交付视角）

**1058 个订单，每个订单占 3 行：`入库数` / `交货数` / `欠交`（第 19 列标签）。**

| 列 | 字段 | 值域 / 说明 | 数据质量 |
|---|---|---|---|
| 1 | 序号 | | |
| 2 | PO日期 | | |
| 3 | 要求入库交期 | | |
| 4 | 交货优先级 | `OK`(907) / `ok`(2) / `2`…`8` | ✗ 文本数字混用 |
| 5 | 运输方式 | 海运(686) / 火车(75) / 空运(35) / 快递 / 陆运… | ✗ 自由文本，含日期与长句 |
| 6 | 订单状态 | `已出货` / `未出货` / `2026-03-25出货` / `样品` … **100+ 种取值** | ✗ 自由文本 |
| 7 | 生产单 | `JDSKU1820250618149` | |
| 8 | PO | Signify 采购单号 `2562316034` | |
| 9 | Customer PO | Signify 客户单号 `2515509128` | |
| 10 | 目的地 | Poland / Australia / United Kingdom … | |
| 11 | SKU | 12NC `929004610402` | ✗ **数字与字符串混存** |
| 12 | 数量 | | |
| 13 | 单位卡板数 | | |
| 14 | 整卡板数 | | |
| 15 | 卡板尾数 | | |
| 16 | 型号 | `Indoor ` / `indoor Pro` / `NEON` / `OUTDOOR` / 各配件中文名 | ✗ 空格、大小写、中英混排 |
| 17 | 长度 | 3 / 4 / 5 / 6 / 10 | |
| 18 | 地区 | EU(797) / NAM(89) / UK(68) / CH(42) / ANZ(24) / SG / TR / KR / JP / CN / EU+ANZ | ✓ 基本枚举 |
| 19 | 交货明细 | 3 行标签 | |
| 20 | 数量 | 该子行数量 | |
| 21–624 | **2025-07-28 起每天一列** | 604 天；第 1 行是周号（31、32、33…） | ✗ 超宽表 |

其他 Sheet：

| Sheet | 内容 |
|---|---|
| `日产能` | SKU / 长度 / 数量 / **日产能需求 = 数量 ÷ 20**（如 25797 ÷ 20 = 1289.85）；另有 待生产/生产中/待出货/已出货/部分出货/结案 状态列表 |
| `Sheet1` | 833 产能需求 9 月份：型号 / 长度 / 需求数量 / 单价 / 金额 |
| `Sheet2` | 部分 PO 清单（PO / Customer PO / 目的地 / SKU / 数量 / 型号 / 长度 / 地区） |
| `Sheet3` | 订单子集（同结构，列更少） |
| `Sheet4` | 验货数据：型号 / 国家 / 长度 / 数量 |

### 5.2 `金鼎胜未交货订单-需要推迟的订单需求`

| 列 | 字段 | 说明 |
|---|---|---|
| 1 | 下单日期 | |
| 2 | 客户 | 恒 `金鼎胜` |
| 3 | 惠州销售订单号 | `230160826` |
| 4 | P.O. NO. | `JDSCGDD26100530` |
| 5 | 产品型号 | `S060ZBK2400250`（TP PN） |
| 6 | 产品编号 | `R039382N-KH0R` |
| 7 | 客户物料号 | `OB-409624R5-08`（P/N） |
| 8 | 型号 | `IP20 60W KR` |
| 9 | 出货数量 | |
| 10 | 到货时间 | ✗ 混存日期与 `处理中` 文本 |
| 11 | 备注（来料需求日期） | 推迟原因与目标周，如 `pending 到1.14，后续需求没有再pending到3月份` |

**这是"需要 push out 的订单池"**：每一行都是我方已下单但要申请推迟的采购订单。

### 5.3 `FAP3Escalation` › EscalationPODetails

结构为 3 行表头：第 1 行填写说明、第 2 行格式提示（`MM/DD/YYYY`、`Number Only Unit pcs`、`XXX@Signify.com`、`DO NOT Add, Delete, Change, Hide columns`）、第 3 行才是真表头。

| 列 | 字段 | 说明 |
|---|---|---|
| 1 | Commodity | 下拉，如 `Others` |
| 2 | Signify contact (Escalation raised by) | `Molly Yin` / `Isabella` / `April Li` |
| 3 | Supplier Name | `TENPAO` / `ZOYO` |
| 4 | Supplier Contact | `张超兰` / `叶若然` |
| 5 | Business | `Hue Connected` |
| 6 | PO ship to | `King Union` |
| 7 | Distribution | `天寶國際興業有限公司` / `东莞市众耀电器科技有限公司` |
| 8 | 12 NC | Signify 侧 `442296444861` |
| 9 | Description Of Material | `IP20美规20WUL+CUL` |
| 10 | SOC | 供应商料号（标准件才有，非标/定制可空） |
| 11 | EMS Part No.（KingUnion 料号） | `OB-40962400-06` |
| 12 | PO Release Date | 日期 |
| 13 | PO Nr | `VNCGDD26100043`（注意有前导空格 ` VNCGDD26110022`） |
| 14 | Item / PO line | 常空 |
| 15 | Original Request date | 原需求日 |
| 16 | Open Q'ty | 未交量 |
| 17 | Supplier current confirmation Date | 供应商当前承诺日 |
| 18 | New Request Date | 我方新要求日 |
| 19 | Urgent Q'ty | 紧急数量 |
| 20 | Factory Comment | `实单缺料，订单超预测` / `预测缺料，放于仓库预备年尾订单` |
| 21 | **Pull in / Push out / Cancel** | 动作，下拉 |
| 22 | Impacted Finished Goods | 填 **12NC 的 product name**（不用到 12NC 这么细，据 `填写备注.png`） |

`MD` 页 = 下拉合法值字典（Supplier / Site / Business / Commodity / Component Planner，458 行，如 Commodity：`Active`/`Passive`/`LED`/`PCB`/`WWC`/`CCW`/`Mechanical`/`Others`；Planner：`Dinah`/`Vivian Wu`/`Carrie Chong`/`April Li`/`Molly Yin`）。

### 5.4 价格表（4 个时间版本）

`报价`（原始） → `2025-11-28` → `20260501` → `2026.07.03`（最新）

| 列 | 字段 | 说明 |
|---|---|---|
| 1 | NO | 分组序号（每组重新计数） |
| 2 | 防水 | `IP20` / `IP44` |
| 3 | 功率 | `20W` / `30W` / `60W` |
| 4 | 物料编码 | `OB-40962400-06` |
| 5 | 12NC | Signify 侧料号 |
| 6 | TP PN | `L003188C-NH` |
| 7 | Model NO. | `S020AXU2400083` |
| 8 | Signify 不含税单价 | CNY |
| 9 | 含税价 | CNY |
| 10–11 | 6/18 调价（不含税 / 含税） | 历史版本列 |
| 12–13 | 2025-12-1 调价 | |
| 12–15 | 2026-5-1 调价 + 涨价金额 | |
| 14/16/17 | Cost Saving | 成本节约额 / 率 |
| 18/15 | 国家 | 美规 / 欧规 / 英规 / 澳规 / 瑞士接头 |
| 19/16 | 认证 | `UL+CUL` / `CE` / `UKCA` / `SAA` / `瑞士认证` |
| 20/17 | LT | `已有认证` / `TBD`（注意：此列填的其实是认证状态，列名是 LT，语义错位） |
| 21/18 | 规格书承认书 | `已附上` / `TBD` |
| 22/19 | MOQ(pcs) | |
| 23/20 | L/T | `10周/VN 15周` / `12周` |

`20260501` 页是 Signify 2026 议价结果，结构不同：`12NC / TP PN / Categery / Item / Project / TP Model NO. / Currency / 2026 STEM nego Price / Cost up% / New price`，即 **新价 = 议价基准 × (1 + Cost up%)**（如 44.237 × 1.054 = 46.626）。

### 5.5 `V2-OB物料整理文件(带单价）` › OB物料

= GMR 表结构 + 4 个成本列：

| 列 | 字段 | 说明 |
|---|---|---|
| 16 | 备注 | `根据预测+备料到W2722，OB会有882pcs` |
| 17 | OB风险数量 | 如 `882` |
| 18 | 未税价格（RMB） | 如 `33.634` |
| 19 | 总金额（RMB） | **= OB风险数量 × 未税价格** |

**这是"缺料金额化"的既有口径**，`企业微信截图` 里的调价数据与之对应（`442280134651` indoor日本20W：30.05 → 33.634）。

### 5.6 `每周物料盘算填写`（发回给供应商）

| 列 | 字段 | 对应 GMR 表 |
|---|---|---|
| 1 | 物料编码 | P/N |
| 2 | 供应商未交货 | **Open PO（U 列）** |
| 3 | 金鼎胜库存数量 | **Stock（S 列）** |
| 4 | 扣除实际订单后的实际库存 | **FO shortage（T 列）** |

已实测对齐（例：`OB-40962400-06` → 1040 / 226 / 226，与 GMR 表完全一致；`OB-41362411-03` → 4800 / 2426 / 1914 亦一致）。

24 个物料，含非 OB 类：`YYDF-000000-000A17/A18`（控制器）、`BH-000000WQ-01/02`、`OB-40960000-01/02`、`CQ-004000A5-0F/0G/0H`、`CP-16430032-01`、`RA-20120500-07`、`ML-33102100-05`。

### 5.7 `GMR电源规格整理数据整合公式表`

**12NC → 电源规格 的反向聚合表**，是 GMR 表 F 列人工拆分的明细来源。

`电源+控制器` 页：`电源规格`（分组，A 列**合并单元格**，如 `IP20欧规20WCE`、`IP20英规20W UKCA`、`IP44欧规30W CE`、`IP44英规30W UKCA`、`IP44澳规30W SAA`） / `12NC` / `产品描述` / `产品类型`(=AG 族) / `W37 2026 … W45 2027`，每组末尾一行 `总数`。

`配件` 页：同结构，20 行。

---

## 6. 时间维度统一规则

| 出现形式 | 位置 | 归一化为 |
|---|---|---|
| `WK2647` | GMR 表列头、文件名 | `2026W47` |
| `W47 2026` | FCST Intake Plan 列头 | `2026W47` |
| `WK2710` / `W10 2027` | GMR 列头 / GMR电源规格表列头 | **同一周** → `2027W10` |
| `WK2530` | GMR 表首列 | `2025W30` |
| `2026.011 … 2027.011` | Summary 的 Month 列 | 年 + 3 位月码 → 年-月 |
| `2026W50 …` | Balance 页 | 年 + 周 |
| 每天一列（604 列） | 833 订单总表 | 按 ISO 周 rollup 才能与上面三层对齐 |

### 必须处理的坑

1. **2026 年 ISO 有 53 周**：GMR 表中确实存在 `WK2653`。任何按 52 周写死的代码都会错位。
2. **同一年不同表起点不同**：GMR 主表从 `WK2530` 起，`实单` 页从 `WK51` 起，FCST 从 `W39 2026` 起，Balance 页从 `2026W50` 起。跨表对齐必须按 `WeekKey` 而非列下标。
3. **月码非标准**：`2026.011` 不是 `2026.11`，是"年.三位月序"。
4. **53 周年份判定**：ISO 8601 规则（某年若 12/31 落在周四，或闰年 12/30 落在周四，则该年 53 周）。2026 年满足。

---

## 7. 数据质量问题清单

| # | 问题 | 位置 | 影响 | 处置建议 |
|---|---|---|---|---|
| 1 | 12NC / SKU 数字与字符串混存（`929004610402` vs `'929004610402'`） | 833 订单总表 | 主键比对失败、聚合漏数 | 全库主键统一 `str(v).strip()` |
| 2 | 订单状态 100+ 种自由文本（含日期） | 833 表 | 无法按状态统计 | 建映射表 + 未命中告警，禁止静默丢弃 |
| 3 | 交货优先级 `OK` / `ok` / `2…8` 混用 | 833 表 | 排序错乱 | 同上 |
| 4 | 型号列空格/大小写/中英混排 | 833 表 | 分组错误 | 规范化 + 别名字典 |
| 5 | `#VALUE!` 错误值（M3 把「日本33.634 中国北美20.69」写成一个文本） | 价格表 2026.07.03 | 含税价失效 | 拆列（按国家分价） |
| 6 | 合并单元格（`电源规格` 列为分组标题） | 电源规格表 | 解析成空值 | 向下填充（forward fill）后入库 |
| 7 | 3 行一组 + 4 行一组的多行结构 | 833 表、GMR 表 | 扁平化易错 | 按行标签 pivot，不靠行号推断 |
| 8 | 超宽/超长表（3176×624、申报 104 万行） | 833 表、未交货订单 | 内存爆炸 | 取实际数据边界，流式读取 |
| 9 | 空文件 `记录到了10.13订单.txt`（0 字节） | 根目录 | — | 导入时提示"文件为空" |
| 10 | Excel 锁文件 `~$*.xlsx` | 根目录 | 解析报错 | 文件名过滤 |
| 11 | 重复文件（根目录与 `pull in push out/` 各一份 GMR 表，数据相同） | 两处 | 重复入库 | 文件指纹去重 |
| 12 | `PO Nr` 有前导空格（` VNCGDD26110022`） | FAP3 | 关联失败 | strip |
| 13 | 价格表列名语义错位（`LT` 列填的是认证状态） | 价格表 | 误用 | 文档标注，导入时重命名 |
| 14 | 电源规格表列头脏值 `W272027`（应为 `W27 2027`） | 电源规格表 | 解析失败 | 正则容错 + 告警 |
| 15 | **手工单在系统之外**（`预测手工单数量.png`：`929004257301` 1421、`929004257501` 4249、`929004297102` 12400） | 邮件/微信 | 漏需求 | 软件必须提供"手工调整"入口并留审计 |

---

## 8. 计算逻辑（反推，待确认）

以下公式从 `WK47 GMR` 的**原始公式**逐格还原（`data_only=False` 读取），列号↔周映射已核对。

### 8.1 列位置基准

| 列 | 字母 | 对应周 |
|---|---|---|
| 24 | X | `WK2530`（首个数据列） |
| 26 | Z | `WK2532`（Shortage 累计起点） |
| 27 | AA | `WK2533`（Intake 累计起点，**比 Order/Supply 晚一列**） |
| 46 | AT | `WK2552`（2025 最后一周） |
| 47 | AU | `WK2601` |
| 72 | BT | `WK2626`（窗口起点） |
| 73 | BU | `WK2627`（Open PO 窗口起点） |
| 99 | CU | `WK2653`（2026 第 53 周） |
| 100 | CV | `WK2701` |
| 114 | DL | `WK2715`（Open PO 窗口终点） |
| 123 | DS | `WK2724`（FO shortage 窗口终点） |
| 125 | DU | `WK2726`（Total shortage 窗口终点） |
| 144 | ER | `WK2745`（末列） |

### 8.2 核心公式（以第 2 行组为例）

```
T2 (FO shortage)   = S2 - SUM(BT2:DS2)
                     = 库存 − 窗口内累计实单

U2 (Open PO)       = SUM(BU4:DL4)
                     = Supply 行在 L/T 窗口内的和

V2 (Total shortage)= (S2 + U2) - SUM(BT2:DU2) - SUM(BT3:DU3)
                     = 库存 + 在途 − Order累计 − Intake累计

Shortage[w]        = $S + SUM($Z4:w4) - SUM($Z2:w2) - SUM($AA3:w3)
                     = 期初库存 + 累计 Supply − 累计 Order − 累计 Intake(错开一列)
```

### 8.3 需要确认的三个疑点

1. **窗口是固定的 52 周（`BT`=WK2626 … `DU`=WK2726）还是"从本周起滚动 52 周"？** 本文件中窗口起点落在过去，怀疑是模板硬编码。
2. **`Shortage` 里 Intake 累计从 `$AA3`（比 Order/Supply 的 `$Z` 晚一列）是笔误还是刻意的 buff？**
3. **`Intake` 与 `Supply` 的差值**（要求量 vs 确认量）目前没有单独的视觉提示，软件中是否需要一个"确认缺口 = Intake − Supply"的派生行？

### 8.4 已实测的一致性

`U2 (Open PO)` 与 `每周物料盘算填写` 的"供应商未交货"列完全一致（`OB-40962400-06` → 1040），`S`/`T` 亦一致 —— 证明反推方向正确。

### 8.5 其他派生计算（已确认）

| 计算 | 公式 | 来源 |
|---|---|---|
| 日产能需求 | 数量 ÷ 20 | `833订单管理表` › `日产能` |
| OB 风险金额 | OB风险数量 × 未税单价 | `V2-OB物料` |
| 新价 | 议价基准 × (1 + Cost up%) | 价格表 `20260501` |
| 含税价 | 不含税价 × 1.13 | 价格表（22.31185 / 19.745 = 1.13） |
| 卡板拆分 | 整卡板数 = ⌊数量 ÷ 单位卡板数⌋；尾数 = 余数 | 833 表 |

---

## 9. 待确认问题（决策清单）

> 前 4 题阻塞数据建模，请优先回答。

| # | 问题 | 影响 |
|---|---|---|
| 1 | **GMR 的全称/含义？** 是固定周例会报表（每周一版 `WKxxxx`）吗？除 `WK2647` 外历史版本是否都要纳入做趋势对比？ | 决定是否建"版本/快照"主表 |
| 2 | **"差一周的 buff"具体指哪些表、往哪个方向？** 我的猜测：FCST(`W47 2026`) 与 GMR(`WK2647`) 同周无偏移；`实单` 页（从 WK51 起）与某些客户预测表整体偏移一周。是否需要做成 `offset_weeks` 可配置？ | 决定是否引入"偏移层" |
| 3 | **Order / Intake / Supply 三行定义**是否为：Order=客户实单需求、Intake=我方要求供应商到料、Supply=供应商确认到料、Shortage=滚动净缺口？`Shortage` 里 Intake 从 `$AA3` 起始是否为笔误？ | 决定计算引擎口径 |
| 4 | **`Total shortage` / `FO shortage` / `Open PO` 的窗口是硬编码还是滚动 52 周？** | 决定引擎参数化 |
| 5 | **Stock 的口径**：仅金鼎胜自有仓？含在途/客供料？数据从哪来（每周手工填 or ERP 导出）？ | 决定是否需要接口 |
| 6 | **适用范围**：只服务 KingUnion 一家（1 客户 + 1 组供应商），还是要多客户/多供应商通用？会否出现"自留版 vs 外部版"双版本（对内一套数、对客户一套数）？ | 决定是否多租户建模 |
| 7 | **软件最终要替代哪些动作？** (a) 只看板+预警；(b) 还要**回写 Excel 模板**（GMR / 物料盘算 / FAP3）；(c) 还要生成 pull in / push out **建议清单** | 决定工作量与优先级 |
| 8 | **使用场景**：单机单人？多人共享（共享盘/服务器）？是否需要历史回溯与操作审计？ | 决定存储架构 |
| 9 | **价格取用规则**：同一物料 4 个时间版本，取价按 PO 日期还是永远取最新？含税/不含税用在哪类报表？ | 决定价格维度建模 |
| 10 | **833 表与本模型的定位**：两套视图并存，还是要从 833 推导 GMR 的 `Order` 行（自动化掉 F 列人工拆分）？ | 决定是否做"12NC→P/N 自动拆解" |

---

## 10. 设计原则

1. **Excel 是接口，不是存储。** 原始文件原样归档（`data/raw/WK2647/…` + 文件指纹），解析进 SQLite；计算在库内完成；导出时按模板回写。
2. **计算可验证。** 把 Excel 公式 1:1 翻成纯函数，用本目录数据做 **golden test**（137 行 GMR 逐格对齐才算通过）。这是唯一能防止"算出来和 Excel 不一样"的手段。
3. **周是一等公民。** `WeekKey(year, week)` 结构体，正确处理 53 周年份、跨年、`WK2710 ≡ W10 2027`、表内混用格式。
4. **规则外置。** 时间偏移、窗口长度、Risk 阈值、取价规则 → YAML 配置。业务变了改配置，不改代码。
5. **留档可回溯。** 每周一个 snapshot，天然支持 FCST `Comparison` 式的周环比。
6. **不静默丢数据。** 任何无法识别的枚举值、脏列头，进"告警清单"并在 UI 上可见。

---

## 11. 技术框架方案

### 11.1 总体架构

```
┌──────────────────────────────────────────────────────────┐
│  UI   React 18 + TypeScript + Vite                       │
│       · AG Grid（万级单元格虚拟滚动，撑得住 604 列宽表）    │
│       · 热力图（P/N × 周 缺口）、导入向导、版本对比          │
└────────────────────────┬─────────────────────────────────┘
                         │ 本地 HTTP (127.0.0.1) / IPC
┌────────────────────────▼─────────────────────────────────┐
│  App Shell   Tauri 2 → macOS .app/.dmg、Windows .msi      │
│              内嵌 Python sidecar（PyInstaller 单文件）     │
└────────────────────────┬─────────────────────────────────┘
┌────────────────────────▼─────────────────────────────────┐
│  Python 内核  gmr_core（可独立 CLI，零 UI 依赖）            │
│                                                           │
│  ingest/    每类源文件一个 Adapter                         │
│    fcst_ibp.py      gmr_weekly.py    orders_833.py        │
│    po_details.py    undelivered.py   fap3.py              │
│    price_sheet.py   material_calc.py ob_risk.py           │
│  normalize/  WeekKey、料号规整、枚举映射、合并单元格展开      │
│  store/      SQLite + 快照版本（SQLModel / SQLAlchemy）     │
│  engine/     供需平衡 MRP、Shortage 滚动、Risk 分级、        │
│              pull-in/push-out 建议、成本汇总                │
│  export/     openpyxl 模板回写（保格式/保公式/保下拉）        │
└──────────────────────────────────────────────────────────┘
   存储：SQLite (data/gmr.db) + 原始文件归档 + Parquet 缓存
```

### 11.2 技术选型对比

| 方案 | 体积 | Excel 保真 | UI 能力 | 上手成本 | 结论 |
|---|---|---|---|---|---|
| **A. Tauri 2 + React + Python sidecar** | ~15 MB | ★★★★★ openpyxl | ★★★★★ | 中（需 Rust 工具链） | **推荐终态** |
| B. Electron + React + exceljs | ~150 MB | ★★☆ 公式/下拉/条件格式弱 | ★★★★★ | 低 | 不推荐（回写易破格式） |
| C. Python + PySide6 单进程 | ~60 MB | ★★★★★ | ★★☆ 宽表卡顿 | 低 | 备选（不想引前端栈时） |
| D. FastAPI + 本地浏览器 | 0 | ★★★★★ | ★★★★★ | 最低 | **MVP 起步首选** |

**建议路径**：先按 **D** 交付（`uvicorn` + 浏览器 `localhost`，双击脚本启动），内核与 UI 都验证通后，再套 **Tauri** 壳出 mac/win 安装包。三段解耦（内核可测 / UI 可迭代 / 壳可替换），任一段出问题不影响其他段。

### 11.3 目录结构（建议）

```
xiadan/
├── GMR-数据字典与技术方案-v0.1.md      # 本文档
├── data/
│   ├── raw/
│   │   └── 2026W47/                    # 每周原始文件归档（原样保存）
│   ├── gmr.db                          # SQLite
│   └── cache/                          # Parquet 快照缓存
├── gmr_core/                           # Python 内核（独立可测）
│   ├── week.py                         # WeekKey 与 ISO 周换算（先写这个）
│   ├── normalize.py                    # 料号/枚举规范化
│   ├── ingest/
│   │   ├── base.py
│   │   ├── fcst_ibp.py
│   │   ├── gmr_weekly.py
│   │   ├── orders_833.py
│   │   ├── po_details.py
│   │   ├── undelivered.py
│   │   ├── fap3.py
│   │   ├── price_sheet.py
│   │   └── material_calc.py
│   ├── store/{models.py,session.py,migrate.py}
│   ├── engine/{supply_demand.py,risk.py,escalation.py,cost.py}
│   ├── export/{gmr.py,material_calc.py,fap3.py}
│   └── cli.py                          # gmr import / calc / export / diff
├── config/
│   ├── mapping.yaml                    # 枚举/别名/料号规则
│   ├── rules.yaml                      # 窗口、偏移、Risk 阈值
│   └── templates/                      # 三套导出模板
├── tests/
│   ├── fixtures/2026W47/               # golden dataset（本文档的数据）
│   └── test_*.py
├── web/                                # React + Vite
└── shell/                              # Tauri 工程
```

### 11.4 预先要打的三根桩

| 桩 | 内容 | 为什么先做 |
|---|---|---|
| 1. `WeekKey` 库 + 单测 | ISO 周换算、53 周年份、`WK2710≡W10 2027`、`2026.011` 月码、604 天列 rollup | 成本极低、收益最高，错了全盘错 |
| 2. 料号规范化器 | `str/int`、空格、大小写、`OB-` 前缀、12NC 纯数字、`' VNCGDD…'` 前导空格 | 所有 Adapter 共用，避免各写一遍 |
| 3. golden test 夹具 | 把本次文件固化为 `tests/fixtures/2026W47/` | M2 之前不写业务代码，先有"对表"基准 |

---

## 12. 数据模型（SQLite）

```sql
-- ============ 维度 ============
dim_product(id12nc        TEXT PRIMARY KEY,   -- 929004610402
            description   TEXT,
            ag_family     TEXT,               -- 1045 Flux RGBWWIC SL
            region        TEXT,               -- EU/UK/ANZ/CH/NAM/...
            length_m      REAL,
            spec_power    TEXT,               -- IP20 20W / IP44 30W
            base_uom_conv REAL,
            replenish_lt  INTEGER);

dim_material(pn           TEXT PRIMARY KEY,   -- OB-40962400-06
            type          TEXT,               -- TB电源 / ZOYO / liteon / ...
            description   TEXT,               -- IP20美规20WUL+CUL
            manufacturer  TEXT,
            ph_12nc       TEXT,               -- 442296444861
            mpn           TEXT,               -- S020AXU2400083
            moq           INTEGER,
            mpq           INTEGER,
            lt_weeks      INTEGER,
            unit          TEXT,
            usage         REAL DEFAULT 1.0);

map_material_product(pn TEXT, id12nc TEXT, usage REAL, PRIMARY KEY(pn, id12nc));

dim_price(pn TEXT, version TEXT, currency TEXT,
          price_ex_tax REAL, price_inc_tax REAL,
          cost_up_pct REAL, effective_from DATE,
          country TEXT, certification TEXT,
          PRIMARY KEY(pn, version, country));

dim_power_spec(spec_code TEXT, pn TEXT, id12nc TEXT,
               PRIMARY KEY(spec_code, id12nc));

-- ============ 事实（均带 snapshot_week，如 '2026W47'）============
fact_forecast(snapshot_week TEXT, id12nc TEXT, key_figure TEXT,
              week_key TEXT, qty REAL,
              PRIMARY KEY(snapshot_week, id12nc, key_figure, week_key));

fact_order(order_id TEXT, po TEXT, customer_po TEXT, id12nc TEXT,
           qty REAL, order_date DATE, req_date DATE,
           dest TEXT, region TEXT, model TEXT, length_m REAL,
           status_raw TEXT, priority_raw TEXT, transport_raw TEXT,
           production_no TEXT, snapshot_week TEXT);

fact_order_daily(order_id TEXT, day DATE, line_type TEXT, qty REAL,
                 -- line_type: 入库数 / 交货数 / 欠交
                 PRIMARY KEY(order_id, day, line_type));

fact_po(po_no TEXT, line_no TEXT, pn TEXT, id12nc TEXT, qty REAL,
        ordered_date DATE, etd DATE, received_qty REAL, open_qty REAL,
        supplier TEXT, factory TEXT, remark TEXT, snapshot_week TEXT);

fact_undelivered(sales_order_no TEXT, po_no TEXT, pn TEXT, tp_pn TEXT,
                 qty REAL, eta_raw TEXT, eta DATE, target_week TEXT,
                 remark TEXT, snapshot_week TEXT);

fact_escalation(po_no TEXT, line_no TEXT, pn TEXT, id12nc TEXT,
                orig_req_date DATE, supplier_confirm_date DATE,
                new_req_date DATE, qty REAL,
                action TEXT,        -- pull in / push out / cancel
                factory_comment TEXT, impacted_fg TEXT,
                snapshot_week TEXT);

-- ============ 计算结果（物化，便于留档与对比）============
calc_supply_demand(snapshot_week TEXT, pn TEXT, week_key TEXT,
                   order_qty REAL, intake_qty REAL,
                   supply_qty REAL, shortage_qty REAL,
                   PRIMARY KEY(snapshot_week, pn, week_key));

calc_risk(snapshot_week TEXT, pn TEXT,
          stock REAL, fo_shortage REAL, open_po REAL,
          total_shortage REAL, risk_level TEXT, urgency INTEGER,
          ob_qty REAL, unit_price REAL, ob_amount REAL,
          PRIMARY KEY(snapshot_week, pn));

-- ============ 元数据 ============
snapshot(week_key TEXT PRIMARY KEY, imported_at TIMESTAMP,
         file_manifest_json TEXT,    -- 文件名+大小+md5+解析结果
         warnings_json TEXT);        -- 告警清单

alert(snapshot_week TEXT, severity TEXT, category TEXT,
      source_file TEXT, message TEXT, payload_json TEXT);
```

---

## 13. 里程碑与验收标准

| 阶段 | 交付物 | 验收标准 |
|---|---|---|
| **M0** 字典与金标准 | 本文档 + `config/*.yaml` + golden dataset | 第 9 章 10 题全部有答案 |
| **M1** 解析内核 | 8 类 Adapter + SQLite + `gmr import <dir>` | 全部文件 0 报错导入；所有脏值进 `alert` 表，0 静默丢弃 |
| **M2** 计算引擎 | MRP/Shortage/Risk/成本 纯函数 + CLI | **逐格回归**：复现 `WK47 GMR` 137 行 × 121 周列，误差 0 |
| **M3** 只读看板 | GMR 视图（P/N × 周 缺口热力图）、周对比、钻取 | 打开即见本周 Top 风险物料与金额 |
| **M4** 导入向导 + 手工单 | 拖入 Excel → 自动识别类型 → 校验 → 入库；手工调整带审计 | 每周换版 ≤ 3 次点击 |
| **M5** 导出回写 | GMR / 每周物料盘算 / FAP3 三套模板回写 | 导出文件可直接发客户与供应商 |
| **M6** 打包分发 | `.dmg` + `.msi`，含更新机制 | 干净机器双击可用 |

---

## 14. 附录 · 术语表

| 术语 | 全称 / 解释 |
|---|---|
| **GMR** | 待确认（本文档核心表名，周版本命名 `WKxxxx`） |
| **FAP3** | Signify 的供应商升级（escalation）流程代号，模板名 `FAP3Escalation-Component` |
| **Signify** | 昕诺飞（原飞利浦照明），本链条最终客户 |
| **KingUnion / 金鼎胜** | 中间整机厂（EMS），本软件的甲方 |
| **Tenpao / 天宝** | 电源供应商 |
| **ZOYO / 众耀** | 控制器供应商（东莞众耀电器科技） |
| **Liteon / 光宝** | 电源供应商 |
| **THK** | 连接器 / 线束供应商 |
| **12NC** | Signify 的 12 位物料编码体系（`929xxxxxxx` 成品 / `442xxxxxx` 物料） |
| **P/N** | KingUnion 内部物料代码（`OB-4096xxxx-xx`） |
| **PH-12NC** | Signify 侧对应的物料 12NC |
| **MPN** | Manufacturer Part Number，厂内料号（`S020AXU2400083`） |
| **TP PN** | Tenpao Part Number（`L003464C-NH0R`） |
| **SOC** | Supplier Own Code，供应商料号（FAP3 用，非标件可空） |
| **OB** | 待确认（物料前缀，疑为 Out-sourced Buy / Open BOM；OB 风险 = 缺料风险） |
| **MOQ / MPQ** | 最小订量 / 最小包装量 |
| **L/T** | Lead Time，采购提前期（周） |
| **FO** | Firm Order，客户实单（`FO shortage` = 库存 − 实单累计） |
| **Open PO** | 已下未交的采购订单量 |
| **Pull in / Push out** | 向供应商申请提前 / 推迟交期 |
| **Intake** | 我方要求供应商到料的数量（需求侧） |
| **Supply** | 供应商确认可到料的数量（供给侧） |
| **BALANCE** | Signify IBP 的供需余额指标（负数=缺料） |
| **PIPO** | Plant In Plant Out（12NC 在 B 层的状态） |
| **SuoM** | Sum of Measure，IBP 的求和口径 |
| **自留版** | 内部自用版本（vs 对外版本），`WK2633 - 自留版` |
| **PCE / PCS** | 件 |

---

## 变更记录

| 版本 | 日期 | 说明 |
|---|---|---|
| v0.1 | 2026-12-01 | 首版：完成 12 个 Excel + 3 张图片的全量字段梳理、公式反推、技术方案 |
