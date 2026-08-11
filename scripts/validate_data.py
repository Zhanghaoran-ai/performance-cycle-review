#!/usr/bin/env python3
"""
绩效周期复盘 - 数据校验脚本

校验绩效结果和敬业度数据的格式、字段完整性、数据质量。

用法:
    python3 validate_data.py --results <绩效结果xlsx> [--survey <敬业度xlsx>] [--config <config.json>] [--output <输出json>]

输出: JSON 校验报告，包含错误、警告、建议。
"""

import argparse
import json
import os
import sys
from datetime import datetime

import pandas as pd
import numpy as np


FIELD_ALIASES = {
    "employee_id": ["employee_id", "员工ID", "工号", "id", "员工编号"],
    "department": ["department", "部门", "所属部门", "dept", "团队"],
    "performance_grade": ["performance_grade", "绩效等级", "等级", "final_grade", "最终等级", "评级"],
    "performance_score": ["performance_score", "绩效评分", "评分", "score"],
    "target_complete_date": ["target_complete_date", "目标设定完成日期"],
    "self_eval_complete_date": ["self_eval_complete_date", "自评完成日期"],
    "manager_eval_complete_date": ["manager_eval_complete_date", "上级评价完成日期"],
    "calibration_complete_date": ["calibration_complete_date", "校准完成日期"],
    "feedback_complete_date": ["feedback_complete_date", "绩效沟通完成日期"],
}

REQUIRED_FIELDS = ["employee_id", "department", "performance_grade"]


def normalize_columns(df):
    col_map = {}
    for std, aliases in FIELD_ALIASES.items():
        for alias in aliases:
            if alias in df.columns and std not in col_map.values():
                col_map[alias] = std
                break
    return df.rename(columns=col_map)


def validate_results(filepath, config=None):
    """校验绩效结果数据。"""
    report = {"file": filepath, "errors": [], "warnings": [], "info": []}

    if not os.path.exists(filepath):
        report["errors"].append(f"文件不存在: {filepath}")
        return report

    try:
        df = normalize_columns(pd.read_excel(filepath, sheet_name=0))
    except Exception as e:
        report["errors"].append(f"读取失败: {e}")
        return report

    report["row_count"] = len(df)
    report["columns"] = list(df.columns)

    if len(df) == 0:
        report["errors"].append("数据为空（0 行）")
        return report

    # 1. 必填字段检查
    missing = [f for f in REQUIRED_FIELDS if f not in df.columns]
    if missing:
        report["errors"].append(f"缺少必填字段: {', '.join(missing)}")
    else:
        report["info"].append("所有必填字段齐全")

    # 2. employee_id 唯一性
    if "employee_id" in df.columns:
        dup_count = df["employee_id"].duplicated().sum()
        if dup_count > 0:
            report["warnings"].append(f"employee_id 存在 {dup_count} 条重复记录")
        null_count = df["employee_id"].isna().sum()
        if null_count > 0:
            report["warnings"].append(f"employee_id 有 {null_count} 条空值")

    # 3. 绩效等级合法性
    if "performance_grade" in df.columns:
        grades_order = config.get("grade_system", {}).get("grades", ["S", "A", "B", "C", "D"]) if config else ["S", "A", "B", "C", "D"]
        valid_grades = set(grades_order)
        actual_grades = set(df["performance_grade"].dropna().unique())
        invalid = actual_grades - valid_grades
        if invalid:
            report["warnings"].append(f"发现未在等级体系中的值: {invalid}（预期: {grades_order}）")
        null_grades = df["performance_grade"].isna().sum()
        if null_grades > 0:
            report["warnings"].append(f"绩效等级有 {null_grades} 条空值")

    # 4. 部门空值
    if "department" in df.columns:
        null_dept = df["department"].isna().sum()
        if null_dept > 0:
            report["warnings"].append(f"部门字段有 {null_dept} 条空值")
        # 小团队提示
        dept_counts = df["department"].value_counts()
        small_depts = dept_counts[dept_counts < 5]
        if len(small_depts) > 0:
            report["info"].append(f"存在 {len(small_depts)} 个人数 <5 的部门，报告中需注意脱敏: {list(small_depts.index)}")

    # 5. 日期字段格式检查
    date_fields = ["target_complete_date", "self_eval_complete_date",
                   "manager_eval_complete_date", "calibration_complete_date",
                   "feedback_complete_date"]
    for f in date_fields:
        if f in df.columns:
            non_null = df[f].dropna()
            if len(non_null) > 0:
                try:
                    pd.to_datetime(non_null, errors="raise")
                except Exception:
                    report["warnings"].append(f"{f} 存在无法解析为日期的值")

    # 6. 绩效评分异常值
    if "performance_score" in df.columns:
        scores = pd.to_numeric(df["performance_score"], errors="coerce").dropna()
        if len(scores) > 0:
            q1, q3 = scores.quantile(0.25), scores.quantile(0.75)
            iqr = q3 - q1
            outliers = scores[(scores < q1 - 1.5 * iqr) | (scores > q3 + 1.5 * iqr)]
            if len(outliers) > 0:
                report["info"].append(f"绩效评分存在 {len(outliers)} 个统计异常值（IQR 方法），建议人工复核")

    # 7. 流程逻辑检查：后续环节完成但前置环节未完成
    stage_pairs = [
        ("self_eval_complete_date", "target_complete_date"),
        ("manager_eval_complete_date", "self_eval_complete_date"),
        ("calibration_complete_date", "manager_eval_complete_date"),
        ("feedback_complete_date", "calibration_complete_date"),
    ]
    for later, earlier in stage_pairs:
        if later in df.columns and earlier in df.columns:
            anomaly = df[df[later].notna() & df[earlier].isna()]
            if len(anomaly) > 0:
                report["warnings"].append(
                    f"有 {len(anomaly)} 条记录在 {later} 已完成但 {earlier} 未完成，流程逻辑可能异常"
                )

    return report


def validate_survey(filepath):
    """校验敬业度调研数据。"""
    report = {"file": filepath, "errors": [], "warnings": [], "info": []}

    if not os.path.exists(filepath):
        report["errors"].append(f"文件不存在: {filepath}")
        return report

    try:
        xls = pd.ExcelFile(filepath)
        report["sheet_names"] = xls.sheet_names
        df = pd.read_excel(filepath, sheet_name=0)
    except Exception as e:
        report["errors"].append(f"读取失败: {e}")
        return report

    report["row_count"] = len(df)
    report["columns"] = list(df.columns)

    if len(df) == 0:
        report["errors"].append("调研数据为空")
        return report

    # 检查数值列范围
    numeric_cols = df.select_dtypes(include=[np.number]).columns
    for col in numeric_cols:
        vals = df[col].dropna()
        if len(vals) > 0:
            if vals.min() < 1 or vals.max() > 5:
                report["warnings"].append(f"列 '{col}' 数值超出 1-5 分制范围（min={vals.min()}, max={vals.max()}）")

    # 样本量提示
    if len(df) < 30:
        report["warnings"].append(f"有效样本仅 {len(df)} 条（<30），统计结论需谨慎")
    elif len(df) < 100:
        report["info"].append(f"样本量 {len(df)} 条，部分细分维度分析可能样本不足")

    return report


def main():
    parser = argparse.ArgumentParser(description="绩效周期数据校验")
    parser.add_argument("--results", required=True, help="绩效结果 Excel 路径")
    parser.add_argument("--survey", help="敬业度调研 Excel 路径")
    parser.add_argument("--config", help="周期配置 config.json 路径")
    parser.add_argument("--output", help="输出 JSON 文件路径")
    args = parser.parse_args()

    config = {}
    if args.config and os.path.exists(args.config):
        with open(args.config, "r", encoding="utf-8") as f:
            config = json.load(f)

    output = {
        "meta": {"validated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")},
        "results_validation": validate_results(args.results, config),
    }

    if args.survey:
        output["survey_validation"] = validate_survey(args.survey)

    # 汇总
    total_errors = len(output["results_validation"]["errors"])
    total_warnings = len(output["results_validation"]["warnings"])
    if "survey_validation" in output:
        total_errors += len(output["survey_validation"]["errors"])
        total_warnings += len(output["survey_validation"]["warnings"])

    output["summary"] = {
        "total_errors": total_errors,
        "total_warnings": total_warnings,
        "passed": total_errors == 0,
    }

    json_str = json.dumps(output, ensure_ascii=False, indent=2)

    if args.output:
        with open(args.output, "w", encoding="utf-8") as f:
            f.write(json_str)
        print(f"校验完成，结果已写入: {args.output}")
    else:
        print(json_str)

    sys.exit(1 if total_errors > 0 else 0)


if __name__ == "__main__":
    main()
