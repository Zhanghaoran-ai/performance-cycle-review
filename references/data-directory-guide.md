# 数据目录模式规范

本文档定义了 `performance-cycle-review` 技能的数据目录模式规范，包括目录结构、文件格式、命名规则、校验标准等。

---

## 一、设计理念

数据目录模式的核心目标是：
- **降低使用门槛**：绩效负责人只需维护文件夹，无需了解技能内部逻辑
- **数据与逻辑解耦**：数据维护和报告生成分离，职责清晰
- **可追溯**：按周期归档，历史数据完整保留，支持趋势对比
- **标准化**：统一的文件格式和命名规范，减少沟通成本

---

## 二、目录结构规范

### 2.1 根目录结构

```
绩效数据仓库/
├── 2025-H1/              # 历史周期目录（按时间排序）
├── 2025-H2/              # 上一周期目录
├── 2026-H1/              # 当前周期目录
├── 2026-H2/              # 下一周期目录（可提前创建模板）
└── templates/            # 数据模板目录
```

### 2.2 周期目录结构

每个周期目录下包含以下子目录和文件：

```
2026-H1/
├── 01-绩效结果/
│   └── performance-results.xlsx      # 必填：绩效结果明细
├── 02-敬业度调研/
│   └── engagement-survey.xlsx        # 可选：敬业度问卷数据
├── 03-方案变更/
│   └── scheme-changes.md             # 可选：方案变更说明
├── 04-补充材料/                      # 可选：其他补充资料
│   ├── 校准会议纪要.docx
│   └── 管理者反馈汇总.xlsx
└── config.json                       # 可选：周期配置
```

### 2.3 目录命名规则

| 层级 | 命名规则 | 示例 | 说明 |
|------|---------|------|------|
| 周期目录 | `年份-H1/H2` 或 `年份-Q1/Q2/Q3/Q4` | `2026-H1`、`2026-Q3` | 统一使用半年度或季度命名，保持一致 |
| 子目录 | `序号-中文名称` | `01-绩效结果` | 用数字前缀保证排序，中文名称清晰可读 |
| 数据文件 | 英文小写，连字符分隔 | `performance-results.xlsx` | 统一英文命名，避免编码问题 |

---

## 三、各数据文件规范

### 3.1 绩效结果数据（必填）

**文件名**：`performance-results.xlsx`

**Sheet 1：绩效结果明细**

| 字段名 | 类型 | 必填 | 说明 |
|--------|------|------|------|
| employee_id | 文本 | 是 | 员工唯一标识 |
| employee_name | 文本 | 否 | 员工姓名（用于展示，脱敏时可省略） |
| department | 文本 | 是 | 所属部门 |
| level | 文本 | 否 | 职级/层级 |
| performance_grade | 文本 | 是 | 绩效等级（S/A/B/C/D 或自定义） |
| performance_score | 数字 | 否 | 绩效评分（如有） |
| target_complete_date | 日期 | 否 | 目标设定完成日期 |
| self_eval_complete_date | 日期 | 否 | 自评完成日期 |
| manager_eval_complete_date | 日期 | 否 | 上级评价完成日期 |
| calibration_complete_date | 日期 | 否 | 校准完成日期 |
| feedback_complete_date | 日期 | 否 | 绩效沟通完成日期 |

**Sheet 2：部门目标分布（可选）**

| 字段名 | 类型 | 必填 | 说明 |
|--------|------|------|------|
| department | 文本 | 是 | 部门名称 |
| s_target | 数字 | 否 | S 级目标比例（%） |
| a_target | 数字 | 否 | A 级目标比例（%） |
| b_target | 数字 | 否 | B 级目标比例（%） |
| c_target | 数字 | 否 | C 级目标比例（%） |
| d_target | 数字 | 否 | D 级目标比例（%） |

### 3.2 敬业度调研数据（可选）

**文件名**：`engagement-survey.xlsx`

**Sheet 1：定量数据**

| 字段名 | 类型 | 必填 | 说明 |
|--------|------|------|------|
| employee_id | 文本 | 否 | 员工标识（用于交叉分析，可匿名） |
| department | 文本 | 否 | 部门 |
| team_work | 数字 | 是 | 团队协作得分（1-5） |
| work_itself | 数字 | 是 | 工作本身得分（1-5） |
| leadership | 数字 | 是 | 领导管理得分（1-5） |
| career_dev | 数字 | 是 | 职业发展得分（1-5） |
| compensation | 数字 | 是 | 薪酬福利得分（1-5） |
| performance_mgmt | 数字 | 是 | 绩效管理得分（1-5） |
| overall | 数字 | 是 | 整体敬业度得分（1-5） |

**Sheet 2：绩效管理细分（可选）**

| 字段名 | 类型 | 必填 | 说明 |
|--------|------|------|------|
| employee_id | 文本 | 否 | 员工标识 |
| goal_clarity | 数字 | 否 | 目标清晰度 |
| feedback_timeliness | 数字 | 否 | 反馈及时性 |
| feedback_quality | 数字 | 否 | 反馈质量 |
| procedural_fairness | 数字 | 否 | 程序公平 |
| distributive_fairness | 数字 | 否 | 分配公平 |
| dev_alignment | 数字 | 否 | 发展关联 |

**Sheet 3：定性反馈（可选）**

| 字段名 | 类型 | 必填 | 说明 |
|--------|------|------|------|
| employee_id | 文本 | 否 | 员工标识 |
| question | 文本 | 是 | 问题描述 |
| answer | 文本 | 是 | 回答内容 |

### 3.3 方案变更说明（可选）

**文件名**：`scheme-changes.md`

**模板格式：**

```markdown
# 2026-H1 绩效方案变更说明

## 一、变更背景
（简述本周期为什么要做方案调整）

## 二、变更清单

### 1. 反馈频率
- **上周期**：仅半年度沟通
- **本周期**：新增季度 check-in
- **预期目标**：提升反馈及时性
- **负责人**：HRBP 团队

### 2. [其他变更项...]

## 三、实施计划
（变更的实施时间、培训安排、推进步骤等）

## 四、预期效果
（希望达成的目标和衡量指标）
```

### 3.4 周期配置（可选）

**文件名**：`config.json`

**配置项说明：**

```json
{
  "cycle_name": "2026年上半年",
  "cycle_start": "2026-01-01",
  "cycle_end": "2026-06-30",
  "company_name": "示例公司",
  "industry": "互联网",
  "company_stage": "成长期",
  "total_should_participate": 0,
  "grade_system": {
    "grades": ["S", "A", "B", "C", "D"],
    "target_distribution": {
      "S": 10,
      "A": 40,
      "B": 40,
      "C": 8,
      "D": 2
    }
  },
  "departments": [
    "产品部",
    "研发部",
    "市场部",
    "销售部",
    "运营部",
    "人事部",
    "财务部",
    "行政部"
  ],
  "field_mapping": {
    "performance_grade": ["绩效等级", "等级", "final_grade", "评级"],
    "department": ["部门", "所属部门", "团队"],
    "employee_id": ["员工ID", "工号", "员工编号"]
  },
  "report_audience": "管理层",
  "report_format": "飞书文档"
}
```

---

## 四、模板目录

`templates/` 目录存放空白数据模板，绩效负责人新建周期时复制模板即可：

```
templates/
├── performance-template.xlsx       # 绩效结果数据模板
├── survey-template.xlsx            # 敬业度调研模板
├── scheme-changes-template.md      # 方案变更说明模板
├── config-template.json            # 周期配置模板
└── README.md                       # 模板使用说明
```

---

## 五、自动扫描与校验（脚本实现）

数据目录模式的扫描、校验、指标计算均通过 `scripts/` 下的可执行脚本完成，AI 直接调用脚本即可，无需手动解析文件。

### 5.1 目录扫描脚本：`scan_data_dir.py`

**调用命令**：
```bash
python3 scripts/scan_data_dir.py --dir <周期目录路径> --output scan_result.json
```

**扫描逻辑**（按优先级识别文件）：
1. **精确匹配**：文件名完全匹配规范名称（优先级最高）
2. **文件名关键词匹配**：文件名包含关键词（如包含"绩效结果"的 xlsx 文件）
3. **目录关键词匹配**：子目录名包含关键词，取目录下符合扩展名的文件

**输出内容**：
- 各类文件是否找到、文件路径、文件大小
- 缺失的必填文件和可选文件清单
- 数据完整性评分（0-100）
- 自动识别的上一周期目录（用于环比）
- 退出码：缺少必填文件时返回 1

### 5.2 数据校验脚本：`validate_data.py`

**调用命令**：
```bash
python3 scripts/validate_data.py \
  --results <绩效结果xlsx路径> \
  [--survey <敬业度xlsx路径>] \
  [--config <config.json路径>] \
  --output validate_result.json
```

**校验项**：

| 校验项 | 校验规则 | 级别 |
|--------|---------|------|
| 必填字段 | employee_id、department、performance_grade 是否存在 | error |
| employee_id 唯一性 | 是否有重复或空值 | warning |
| 绩效等级合法性 | 等级值是否在 config 定义的等级体系内 | warning |
| 部门空值与小团队 | 部门是否有空值；人数 <5 的部门提示脱敏 | info |
| 日期格式 | 各流程完成日期是否可解析 | warning |
| 绩效评分异常值 | IQR 方法检测统计异常值 | info |
| 流程逻辑一致性 | 后续环节完成但前置未完成 | warning |
| 敬业度数值范围 | 数值列是否在 1-5 分制内 | warning |
| 样本量 | <30 警告，<100 提示 | warning/info |

**输出**：errors / warnings / info 三级报告，有 error 时退出码=1。

### 5.3 指标计算脚本：`calc_metrics.py`

**调用命令**：
```bash
python3 scripts/calc_metrics.py \
  --results <绩效结果xlsx路径> \
  [--survey <敬业度xlsx路径>] \
  [--config <config.json路径>] \
  [--prev-results <上周期绩效结果路径>] \
  --output metrics.json
```

**计算模块**：
- `performance_distribution`：各等级人数占比、分布偏离度、部门间差异系数
- `process_completion`：五环节完成率漏斗、转化率、卡点识别
- `coverage`：整体及分部门覆盖率（需 config 中 `total_should_participate`）
- `engagement`：六维度得分、整体得分、高/低敬业占比、绩效管理细分维度
- `cross_analysis`：绩效-敬业度相关系数、四象限分析、高绩效低敬业占比
- `period_over_period`：与上周期分布环比、人数变化

**输出**：结构化 JSON，直接用于报告各章节撰写。

### 5.4 历史周期自动识别

`scan_data_dir.py` 会自动：
- 识别数据仓库中的所有周期目录（格式：`YYYY-H1/H2` 或 `YYYY-Q1~Q4`）
- 按名称排序，自动找到上一周期
- 在输出中返回上一周期路径，供 `calc_metrics.py --prev-results` 使用
- 用户也可手动指定对比周期

---

## 六、使用流程

### 6.1 首次使用（初始化）

1. 创建"绩效数据仓库"根目录
2. 复制 `templates/` 中的模板到新周期目录
3. 按模板格式填充数据
4. 调用技能生成报告

### 6.2 日常维护

1. 每个周期开始前，新建周期目录
2. 绩效过程中随时更新数据文件
3. 周期结束后，数据齐全即可一键生成报告
4. 报告生成后，周期目录归档保存

### 6.3 AI 操作步骤（数据目录模式）

当用户指定周期目录时，AI 按以下顺序执行：

```
步骤1：扫描目录
  python3 scripts/scan_data_dir.py --dir /path/to/2026-H1 --output scan_result.json
  → 读取 scan_result.json，确认绩效结果是否存在，记录各文件路径

步骤2：校验数据
  python3 scripts/validate_data.py \
    --results <scan_result中绩效结果路径> \
    --survey <scan_result中敬业度路径，如有> \
    --config <scan_result中config路径，如有> \
    --output validate_result.json
  → 读取 validate_result.json
  → 有 error：提示用户修正数据后重试
  → 有 warning：记录并在报告中注明数据局限性

步骤3：计算指标
  python3 scripts/calc_metrics.py \
    --results <绩效结果路径> \
    --survey <敬业度路径，如有> \
    --config <config路径，如有> \
    --prev-results <上周期绩效结果路径，scan_result中previous_cycle> \
    --output metrics.json
  → 读取 metrics.json，所有核心指标已就绪

步骤4：生成报告
  → 基于 metrics.json 的数据，按 report-structure.md 结构撰写
  → 用 doubao-visualization 生成关键图表
  → 用 lark-doc 创建飞书文档交付
```

**缺失数据处理**：
- 缺少敬业度数据：跳过敬业度分析和交叉分析章节，或用定性反馈替代
- 缺少方案变更：跳过方案落地评估章节，在执行摘要中说明
- 缺少上周期数据：跳过环比分析，仅做本周期横切分析

---

## 七、最佳实践

### ✅ 推荐做法
- **数据及时更新**：绩效过程中就逐步更新数据，不要等最后一次性补
- **保持命名一致**：所有周期使用相同的命名规范和文件结构
- **配置文件先行**：先填好 config.json，后续分析更准确
- **定期备份**：重要数据定期备份，防止误删

### ❌ 避免做法
- 随意修改文件名导致识别失败
- 不同周期使用不同的字段名
- 把多个周期的数据混在一个文件里
- 在数据文件中插入大量说明文字（应放在 README 中）

---

## 八、常见问题

**Q：数据文件格式和模板不一样怎么办？**
A：技能会做模糊匹配和智能识别，只要核心字段存在就能解析。如果字段名差异较大，可以在 config.json 中配置字段映射。

**Q：可以放多个绩效结果文件吗？**
A：可以，技能会自动合并。建议按部门拆分文件时，放在 `01-绩效结果/` 目录下，技能会自动识别并合并。

**Q：历史数据只有汇总没有明细怎么办？**
A：可以的，技能支持从汇总数据生成报告，只是部分细分分析（如四象限分析）无法做。建议尽量保留明细数据。

**Q：数据目录可以放在飞书云空间吗？**
A：可以，支持飞书云空间文件夹，只需提供文件夹 token 或链接，技能通过飞书 API 读取。
