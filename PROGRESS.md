# K Bank 需求追踪看板 · 项目进度日报

> 自动生成于 **2026-12-11 14:21:15**
> 数据源：Firebase Realtime Database（实时拉取）+ git 本地仓库
> 部署地址：https://danafeng3012.github.io/HSG-K-bank/index.html

---

## 一、核心指标

| 指标 | 数值 |
|------|------|
| GAP 总数 | **101** |
| Action 总数 | **747** |
| Action 未关闭 | **48** · KBank 45 · HSG 3 · N/A 0 |
| Action 关闭率 | 93.6% (699/747) |
| Firebase 最近数据刷新 | 2026-12-10T09:22:03.000Z |

## 二、GAP 模块分布

| 模块 | GAP 数 |
|------|-------:|
| FX | 23 |
| General Ledger | 22 |
| Credit &Collateral | 19 |
| Deposit | 14 |
| FX Report | 10 |
| CIF | 7 |
| Common | 3 |
| Payment | 2 |
| API | 1 |

## 三、GAP 状态分布

| 状态 | 数量 |
|------|-----:|
| 方案已内部确认 | 35 |
| 待行方确认方案 | 18 |
| 需与行方沟通需求细节 | 15 |
| 待分析 | 11 |
| 无需改造 | 9 |
| 待行方提供材料 | 4 |
| 需求设计中 | 4 |
| 重复需求 | 3 |
| 经与行方沟通确认取消 | 1 |
| 待内部进行方案评审 | 1 |

## 四、Open Action 按模块拆分

| 模块 | Open 数 |
|------|-------:|
| Operational & HQ Reports | 11 |
| Payment | 10 |
| FX Report | 8 |
| General Ledger | 6 |
| CIF | 5 |
| API | 3 |
| Deposit | 2 |
| Credit &Collateral | 2 |
| FX | 1 |

## 五、Action Owner 分布（含 Open/Closed）

| Owner | 总数 | Open | Closed |
|-------|-----:|-----:|-------:|
| KBank | 156 | 45 | 111 |
| HSG | 70 | 3 | 67 |
| N/A | 521 | 0 | 521 |

## 六、Git 仓库状态

| 项 | 值 |
|----|----|
| 当前分支 | `main` |
| Remote | https://github.com/DanaFeng3012/HSG-K-bank.git |
| 最新提交 | `040f806 fix: render() 函数中 dashboard view 现在会正确调用 renderDashboard()（之前只走 else 分支永远不执行）` |
| 与 origin/main 差 | ahead 0 / behind 0 |

**最近 10 次提交：**

- `040f806 fix: render() 函数中 dashboard view 现在会正确调用 renderDashboard()（之前只走 else 分支永远不执行）`
- `48ce4a5 feat: 大盘新增 Open Action × 模块 × Owner 卡片（可点击跳转筛选）`
- `687ad6a feat(list): GAP 清单与 Action item 列表检索栏上方新增数据统计卡片`
- `b7bddbe feat(dashboard): Action Owner 卡片可点击，跳转 Action item 清单并按 HSG/KBank/其他 筛选`
- `9e6f9cd style(dashboard): GAP 阶段按模块分布由堆叠条改为数字表格（含阶段底色深浅），更易比较`
- `ae41052 feat(dashboard): 新增各模块 GAP 占比饼图，GAP 分布区块移到左侧首列`
- `f5089fa style(dashboard): Action 未关闭卡片中 KBank 绿色、HSG 蓝色并加粗放大`
- `5cd4b4a fix(dashboard): 修复 gAP 卡片模板字符串提前闭合导致的语法错误`
- `5681fb5 feat(dashboard): GAP 模块卡片可点击，跳转 GAP 清单并按该模块筛选（全部模块卡清空筛选）`
- `9d74e43 feat(dashboard): Action 未关闭 KPI 卡补充 KBank / HSG 各自数量`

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

### 2026-12-11 · Daily Snapshot

- GAP 101 · Action 747 · Open 48 (KBank 45 / HSG 3)
- Action 关闭率 93.6%
- 最新 commit: `040f806 fix: render() 函数中 dashboard view 现在会正确调用 renderDashboard()（之前只`
