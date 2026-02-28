# survey-analysis
一个 AI Agent Skill，让 AI 扮演资深用户研究员，将 Excel 问卷数据转化为可落地的业务洞察报告。
## 功能
- 自动识别单选、多选、评分、开放等题型
- 三阶段可控工作流，每阶段用户确认后再推进
- 统计方法：频率分布、卡方检验、均值/标准差、Top2Box、主题聚类
- 输出完整 Markdown 分析报告（含执行摘要、核心发现、交叉分析、行动建议）
## 文件结构

```
survey-analysis/
├── SKILL.md                    # Skill 主文件（AI 行为指令）
├── scripts/
│   └── survey_loader.py        # 数据预处理脚本
└── references/
    ├── question-types.md       # 各题型统计方法参考
    └── insight-writing.md      # 洞察撰写规范
```
## 安装
1. 将本仓库克隆或下载到你的 Agent Skills 目录（参考所用 AI 平台的 skill 加载方式）。
2. 安装 Python 依赖：

```bash
pip install pandas numpy openpyxl
```
## 使用方法
在支持skill的 AI 对话中，直接描述你的需求，例如：
- "帮我分析这份问卷"（附上 .xlsx 文件）
- "看看这个调研结果，给我出一份报告"
- "分析一下用户满意度调研数据"
Skill 会自动触发，按三个阶段推进：
| 阶段 | 内容 | 用户操作 |
|------|------|----------|
| 阶段一 | 数据预处理，核对题型与样本量 | 确认或修正题型标注 |
| 阶段二 | 推断调研目标，制定分析大纲 | 确认或调整分析方向 |
| 阶段三 | 执行统计分析，输出洞察报告 | 获取最终报告 |
每阶段 AI 会暂停等待你确认，确保分析方向符合预期。
## 输出
分析完成后，在问卷文件同目录下生成 YYYYMMDD_survey_analysis/ 工作目录，包含：
- data_cleaned.xlsx — 清洗后的数据
- metadata.json — 题型元数据
- analysis_report.md — 完整分析报告
## 支持的输入格式
- Excel 文件（.xlsx、.xls）