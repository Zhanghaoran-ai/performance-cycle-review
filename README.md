# 绩效周期复盘 Skill

> 标准化、自动化的绩效周期复盘工具，帮助 HR 从业者快速产出专业、可信、可落地的周期复盘报告。

## 功能特性

- **三种数据获取模式**：数据目录扫描、逐文件上传、飞书绩效 OpenAPI 自动拉取
- **六大类指标计算**：绩效分布、流程完成率、覆盖率、敬业度、交叉分析、环比分析
- **标准化报告结构**：固定 8 章节框架，确保输出稳定性
- **强制溯源体系**：所有外部信息标注来源，区分事实/数据/观点三类信息
- **数据质量校验**：完整性、格式、异常值三级校验报告
- **行业趋势参考**：6 大趋势框架 + 9 家标杆企业案例库

## 目录结构

```
performance-cycle-review/
├── SKILL.md                        # 技能入口与工作流
├── scripts/
│   ├── calc_metrics.py             # 指标计算
│   ├── scan_data_dir.py            # 数据目录扫描
│   ├── validate_data.py            # 数据校验
│   └── fetch_performance_data.py   # 飞书绩效API数据获取
├── assets/templates/
│   ├── performance-template.xlsx   # 绩效结果模板
│   ├── survey-template.xlsx        # 敬业度调研模板
│   ├── scheme-changes-template.md  # 方案变更说明模板
│   └── config-template.json        # 配置文件模板
└── references/
    ├── report-structure.md         # 报告结构与输出规范
    ├── metrics-calculation.md      # 指标计算公式说明
    ├── feedback-analysis.md        # 敬业度分析框架
    ├── data-directory-guide.md     # 数据目录规范
    └── industry-trends-guide.md    # 行业趋势与案例库
```

## 快速开始

### 环境依赖

- Python 3.8+
- 依赖库：pandas、numpy、openpyxl、requests

```bash
pip install pandas numpy openpyxl requests
```

### 方式一：数据目录模式

```bash
# 1. 扫描数据目录
python scripts/scan_data_dir.py --dir /path/to/2025-H2 --output scan_result.json

# 2. 校验数据
python scripts/validate_data.py --results /path/to/performance.xlsx --output validate_result.json

# 3. 计算指标
python scripts/calc_metrics.py --results /path/to/performance.xlsx --survey /path/to/survey.xlsx --output metrics.json
```

### 方式二：飞书绩效 API 模式

```bash
# 列出所有周期
python scripts/fetch_performance_data.py \
  --app-id your_app_id \
  --app-secret your_app_secret \
  --list-semesters \
  --output ./output

# 拉取指定周期数据
python scripts/fetch_performance_data.py \
  --app-id your_app_id \
  --app-secret your_app_secret \
  --semester-id 7399897559718674435 \
  --output ./output
```

## 核心指标

| 指标类别 | 核心指标 |
|---------|---------|
| 绩效分布 | 各等级占比、分布偏离度、部门间差异系数 |
| 流程效率 | 五环节完成率漏斗、转化率、卡点识别 |
| 覆盖率 | 参评率、部门覆盖率 |
| 敬业度 | 六维度得分、高/低敬业占比 |
| 交叉分析 | 绩效-敬业相关系数、四象限人群 |
| 环比分析 | 上下周期分布对比、变化趋势 |

## 版本历史

- **v3.2** (2026-08-11)：新增 API 数据获取模式，支持飞书绩效 OpenAPI 自动拉数
- **v3.1** (2026-08)：溯源体系 + 输出稳定性六维保障
- **v3.0** (2026-08)：落地 P0/P1 迭代，补全核心脚本和模板
- **v2.0**：基础框架，四大模块、七步工作流

## 许可证

MIT License
