# K Bank 需求追踪看板 · 项目进度日报

> 自动生成于 **2026-12-28 20:36:47**
> 数据源：Firebase Realtime Database（实时拉取）+ git 本地仓库
> 部署地址：https://danafeng3012.github.io/HSG-K-bank/index.html

---

## 一、核心指标

| 指标 | 数值 |
|------|------|
| GAP 总数 | **186** |
| Action 总数 | **1137** |
| Action 未关闭 | **92** · KBank 66 · HSG 25 · N/A 1 |
| Action 关闭率 | 91.9% (1045/1137) |
| Firebase 最近数据刷新 | 2026-12-28T02:13:04.000Z |

## 二、GAP 模块分布

| 模块 | GAP 数 |
|------|-------:|
| Treasury&MM | 48 |
| Trade Finance | 37 |
| FX | 23 |
| General Ledger | 22 |
| Credit &Collateral | 19 |
| Deposit | 14 |
| FX Report | 10 |
| CIF | 7 |
| Common | 5 |
| Payment | 1 |

## 三、GAP 状态分布

| 状态 | 数量 |
|------|-----:|
| 待分析 | 80 |
| 待行方确认方案 | 54 |
| 无需改造 | 17 |
| 需与行方沟通需求细节 | 16 |
| 重复需求 | 8 |
| 待行方提供材料 | 4 |
| 待内部进行方案评审 | 4 |
| 需求设计中 | 2 |
| 方案已完成内部评审 | 1 |

## 四、Open Action 按模块拆分

| 模块 | Open 数 |
|------|-------:|
| Treasury&MM | 26 |
| Trade Finance | 13 |
| Deposit | 10 |
| FX Report | 9 |
| Payment | 9 |
| Credit &Collateral | 6 |
| CIF | 5 |
| Common | 5 |
| FX | 3 |
| Trade Finance business scenario | 3 |
| General Ledger | 2 |
| Bond | 1 |

## 五、Action Owner 分布（含 Open/Closed）

| Owner | 总数 | Open | Closed |
|-------|-----:|-----:|-------:|
| KBank | 180 | 66 | 114 |
| HSG | 94 | 25 | 69 |
| N/A | 863 | 1 | 862 |

## 六、Git 仓库状态

| 项 | 值 |
|----|----|
| 当前分支 | `main` |
| Remote | https://github.com/DanaFeng3012/HSG-K-bank |
| 最新提交 | `574d1cb feat(dashboard): 功能清单列改名 Pending Bank Items；GAP 阶段拆为 7 类，待分析(To Be Analyzed)与待行方澄清(Pending Bank Clarify)分开统计` |
| 与 origin/main 差 | ahead 0 / behind 0 |

**最近 10 次提交：**

- `574d1cb feat(dashboard): 功能清单列改名 Pending Bank Items；GAP 阶段拆为 7 类，待分析(To Be Analyzed)与待行方澄清(Pending Bank Clarify)分开统计`

## 七、已实现功能清单

- 数据大盘（首屏）：5 张 KPI 卡 · 模块 GAP 占比饼图 · GAP Status Overview 表（热力）· GAP 阶段分布表（热力）· 各模块 GAP 状态构成卡片 · Action Owner × 状态卡片 · 各模块 Action 关闭进度卡 · Open Action × 模块 × Owner 卡
- 差异需求清单：Gap ID / REQ No 独立输入 · 状态/模块下拉 · 顶部 4 张统计卡 · 筛选条数提示
- Action item 清单：Action ID / Req ID / Owner 独立输入 · 状态/模块下拉 · 顶部 4 张统计卡 · 筛选条数提示
- 模块命名归一：GL→General Ledger、Credit→Credit &Collateral（字段映射表 MODULE_ALIASES）
- 卡片点击跳转：模块卡/Owner 卡 → 自动带筛选条件跳转对应清单
- Excel 同步：`sync_excel.py` 直接解析 Excel zip→xml 写入 Firebase（openpyxl 兜底）
- 部署：GitHub Pages 自动构建（main 分支 → public URL）

## 八、待办 & 路线图

- □ 方案 B：企业微信智能表格 → Firebase 自动同步（需要自建应用 corpid/corpsecret）
- □ GitHub Actions 定时自动从企微拉取（替代本地 launchd）
- □ 导出功能优化（PDF/Excel）


## 九、每日快照日志

### 2026-12-28 · Daily Snapshot

- GAP 186 · Action 1137 · Open 92 (KBank 66 / HSG 25)
- Action 关闭率 91.9%
- 最新 commit: `574d1cb feat(dashboard): 功能清单列改名 Pending Bank Items；GAP 阶段拆为 7 类，待分析(T`
