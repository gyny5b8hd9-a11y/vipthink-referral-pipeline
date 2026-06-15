# 目标池转介绍执行分析 — 自动化管道

VIPTHINK 港澳/海外 LP 团队转介绍执行分析全自动流水线。每日从 SmartBI 导出目标池数据，四维打分分析，输出飞书文档/表格+钉钉双群推送。

## 项目结构

```
.
├── scripts/
│   ├── pipeline_zhuanjieshao.py   # 主流水线（6步全自动）
│   ├── analyze_target_pool.py     # 四维打分核心逻辑（独立运行）
│   └── upload_sheet_final.py      # 飞书表格写入工具
├── docs/
│   └── data_logic_explanation.md  # 数据逻辑全解（打分规则/公式/去重逻辑）
└── README.md
```

## 流水线架构

```
Step 1: SmartBI 导出
         Playwright 浏览器 → 表单 POST 下载 Excel
         ↓
Step 2: 四维打分 + 用户去重
         D1(50%) + D2(20%) + D3(20%) + D4(10%) = 综合得分
         ↓
Step 3: 输出 Excel
         双Sheet: 分组汇总 + 学员清单
         ↓
Step 4: 飞书文档（日报简报）
         lark-cli docs +create → 自动设为互联网公开
         ↓
Step 5: 飞书表格（学员清单）
         lark-cli api values_append → ~22,500行
         ↓
Step 6: 钉钉双群推送
         webhook markdown → 群1 + 群2
```

## 四维打分模型

| 维度 | 权重 | 满分 | 核心逻辑 |
|------|:---:|:---:|------|
| D1 转介绍执行 | 50% | 100 | `是否转介绍沟通=1` → 100，=0 → 0 |
| D2 跟进触达 | 20% | 100 | 综合有效跟进40 + 外呼25 + 微信20 + 企微15 |
| D3 沟通投入 | 20% | 100 | 外呼次数 + 沟通时长 + 微信外呼 + 例子数 |
| D4 渠道覆盖 | 10% | 100 | 三渠100 / 两渠60 / 单渠30 / 无0 |

**分级**: ≥70强执行 / 40~69弱执行 / 10~39浅执行 / <10未执行

详见 [docs/data_logic_explanation.md](docs/data_logic_explanation.md)

## 快速开始

### 一键执行

```bash
cd scripts
python pipeline_zhuanjieshao.py
```

### 常用参数

```bash
python pipeline_zhuanjieshao.py --test              # 仅分析不推送
python pipeline_zhuanjieshao.py --skip-export        # 跳过 SmartBI 导出
python pipeline_zhuanjieshao.py --start 2026-06-01 --end 2026-06-14  # 指定日期
```

### 依赖

- Python 3.12+ (pandas, openpyxl, numpy, requests)
- lark-cli (飞书 CLI, `npm install -g @larksuite/cli`)
- Playwright (SmartBI 浏览器导出)
- Chrome (Playwright channel)

## 自动化任务

已配置为 WorkBuddy 每日定时任务，自动执行全流程。

## 输出物

| 产出 | 平台 | 内容 |
|------|------|------|
| Excel 报告 | 本地 `LP转介绍监控/` | 分组汇总 + 学员清单 |
| 飞书文档 | Feishu Doc | 日报简报（互联网公开） |
| 飞书表格 | Feishu Sheet | 22,500+ 学员明细 |
| 钉钉推送 | 钉钉群 ×2 | Markdown 简报 |
