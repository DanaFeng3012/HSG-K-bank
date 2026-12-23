# K Bank 需求追踪看板 · 项目进度日报

> 自动生成于 **2026-12-23 17:44:34**
> 数据源：Firebase Realtime Database（实时拉取）+ git 本地仓库
> 部署地址：https://danafeng3012.github.io/HSG-K-bank/index.html

---

## 一、核心指标

| 指标 | 数值 |
|------|------|
| GAP 总数 | **149** |
| Action 总数 | **1133** |
| Action 未关闭 | **80** · KBank 60 · HSG 20 · N/A 0 |
| Action 关闭率 | 92.9% (1053/1133) |
| Firebase 最近数据刷新 | 2026-12-23T09:43:29.000Z |

## 二、GAP 模块分布

| 模块 | GAP 数 |
|------|-------:|
| Treasury&MM | 48 |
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
| 待分析 | 49 |
| 方案已内部确认 | 26 |
| 待行方确认方案 | 19 |
| 无需改造 | 18 |
| 需与行方沟通需求细节 | 15 |
| 重复需求 | 11 |
| 待内部进行方案评审 | 6 |
| 待行方提供材料 | 3 |
| 需求设计中 | 2 |

## 四、Open Action 按模块拆分

| 模块 | Open 数 |
|------|-------:|
| Treasury&MM | 26 |
| Deposit | 10 |
| FX Report | 9 |
| Payment | 9 |
| Trade Finance | 6 |
| CIF | 5 |
| Credit &Collateral | 5 |
| Common | 5 |
| FX | 2 |
| General Ledger | 2 |
| Bond | 1 |

## 五、Action Owner 分布（含 Open/Closed）

| Owner | 总数 | Open | Closed |
|-------|-----:|-----:|-------:|
| KBank | 172 | 60 | 112 |
| HSG | 89 | 20 | 69 |
| N/A | 872 | 0 | 872 |

## 六、Git 仓库状态

| 项 | 值 |
|----|----|
| 当前分支 | `` |
| Remote | https://github.com/DanaFeng3012/HSG-K-bank.git |
| 最新提交 | `bc0b2f5 📊 Daily progress update (2026-12-22)` |
| 与 origin/main 差 | ahead 0 / behind 0 |

**最近 10 次提交：**

- `bc0b2f5 📊 Daily progress update (2026-12-22)`
- `e666a41 📊 Daily progress update (2026-12-21)`
- `0ca6a3f fix(ci): workflow 加 contents:write 权限，修复 git push 403 导致的每日失败通知`
- `22b0f3e fix(modal): select 统一样式 appearance:none + 自定义箭头，消除跨浏览器与 input 的错位`
- `3b1418c 📊 数据更新(1218): GAP 149 / Action 1043, 新增 Treasury&MM 模块`
- `f61b132 📊 Progress update: Action 748, Open 43 (KBank 42/HSG 1), 新增 Bond 模块`
- `75a61d5 chore: PROGRESS.md 进度日报 + GitHub Actions 每天 18:00 云端自动更新`
- `040f806 fix: render() 函数中 dashboard view 现在会正确调用 renderDashboard()（之前只走 else 分支永远不执行）`
- `48ce4a5 feat: 大盘新增 Open Action × 模块 × Owner 卡片（可点击跳转筛选）`
- `687ad6a feat(list): GAP 清单与 Action item 列表检索栏上方新增数据统计卡片`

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

### 2026-12-23 · Daily Snapshot

- GAP 149 · Action 1133 · Open 80 (KBank 60 / HSG 20)
- Action 关闭率 92.9%
- 最新 commit: `bc0b2f5 📊 Daily progress update (2026-12-22)`
