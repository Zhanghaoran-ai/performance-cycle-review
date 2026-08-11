#!/usr/bin/env python3
"""
绩效周期复盘 - 核心指标计算脚本

用法:
    python3 calc_metrics.py --results <绩效结果xlsx> [--survey <敬业度xlsx>] [--config <config.json>] [--prev-results <上周期xlsx>] [--output <输出json>]

输出: 结构化 JSON，包含所有绩效复盘核心指标。
"""

import argparse
import json
import math
import os
import sys
from collections import Counter
from datetime import datetime

import pandas as pd
import numpy as np


# ── 字段名映射（支持中英文常见列名）──────────────────────────────────────
FIELD_ALIASES = {
    "employee_id": ["employee_id", "员工ID", "工号", "id", "员工编号"],
    "employee_name": ["employee_name", "姓名", "员工姓名", "name"],
    "department": ["department", "部门", "所属部门", "dept", "团队"],
    "level": ["level", "职级", "层级", "岗位级别"],
    "performance_grade": ["performance_grade", "绩效等级", "等级", "final_grade", "最终等级", "评级"],
    "performance_score": ["performance_score", "绩效评分", "评分", "score", "绩效分"],
    "target_complete_date": ["target_complete_date", "目标设定完成日期", "目标完成日"],
    "self_eval_complete_date": ["self_eval_complete_date", "自评完成日期", "自评完成日"],
    "manager_eval_complete_date": ["manager_eval_complete_date", "上级评价完成日期", "上级评完成日"],
    "calibration_complete_date": ["calibration_complete_date", "校准完成日期", "校准完成日"],
    "feedback_complete_date": ["feedback_complete_date", "绩效沟通完成日期", "沟通完成日", "反馈完成日"],
    # 敬业度
    "overall": ["overall", "整体敬业度", "整体得分", "敬业度总分"],
    "team_work": ["team_work", "团队协作", "团队协作得分"],
    "work_itself": ["work_itself", "工作本身", "工作本身得分"],
    "leadership": ["leadership", "领导管理", "领导管理得分"],
    "career_dev": ["career_dev", "职业发展", "职业发展得分"],
    "compensation": ["compensation", "薪酬福利", "薪酬福利得分"],
    "performance_mgmt": ["performance_mgmt", "绩效管理", "绩效管理得分"],
    "goal_clarity": ["goal_clarity", "目标清晰度"],
    "feedback_timeliness": ["feedback_timeliness", "反馈及时性"],
    "feedback_quality": ["feedback_quality", "反馈质量"],
    "procedural_fairness": ["procedural_fairness", "程序公平"],
    "distributive_fairness": ["distributive_fairness", "分配公平"],
    "dev_alignment": ["dev_alignment", "发展关联"],
}

PROCESS_STAGES = [
    ("target_complete_date", "目标设定"),
    ("self_eval_complete_date", "自评"),
    ("manager_eval_complete_date", "上级评价"),
    ("calibration_complete_date", "校准"),
    ("feedback_complete_date", "绩效沟通"),
]


def normalize_columns(df):
    """将 DataFrame 列名按别名映射为标准字段名。"""
    col_map = {}
    for std, aliases in FIELD_ALIASES.items():
        for alias in aliases:
            if alias in df.columns and std not in col_map.values():
                col_map[alias] = std
                break
    return df.rename(columns=col_map)


def safe_div(a, b):
    return round(a / b * 100, 1) if b else 0.0


def pearson_corr(x, y):
    """计算 Pearson 相关系数，处理缺失值。"""
    df = pd.DataFrame({"x": x, "y": y}).dropna()
    if len(df) < 3:
        return None
    return round(df["x"].corr(df["y"]), 3)


# ── 一、绩效分布类指标 ──────────────────────────────────────────────────
def calc_distribution(df, grades_order, target_dist=None):
    result = {}
    total = len(df)
    grade_counts = df["performance_grade"].value_counts()

    # 各等级人数与占比
    dist_table = []
    for g in grades_order:
        cnt = int(grade_counts.get(g, 0))
        dist_table.append({
            "grade": g,
            "count": cnt,
            "ratio": safe_div(cnt, total),
        })
    # 未在预定义等级中的
    other = total - sum(r["count"] for r in dist_table)
    if other > 0:
        dist_table.append({"grade": "其他/未评级", "count": other, "ratio": safe_div(other, total)})

    result["total_evaluated"] = total
    result["distribution"] = dist_table

    # 分布偏离度
    if target_dist:
        actual = {r["grade"]: r["ratio"] for r in dist_table}
        deviation = sum(abs(actual.get(g, 0) - target_dist.get(g, 0)) for g in grades_order) / 2
        result["distribution_deviation"] = round(deviation, 1)
        if deviation < 5:
            result["deviation_level"] = "基本符合"
        elif deviation < 10:
            result["deviation_level"] = "有一定偏差，需关注"
        else:
            result["deviation_level"] = "偏差较大，需深入分析"

    # 部门间分布差异系数（用 A 级及以上占比）
    if "department" in df.columns:
        dept_stats = []
        for dept, group in df.groupby("department"):
            if len(group) < 3:
                continue
            high_grades = set(grades_order[:max(1, len(grades_order) // 3)])
            above_a = group["performance_grade"].isin(high_grades).mean() * 100
            dept_stats.append({"department": dept, "high_grade_ratio": round(above_a, 1), "headcount": len(group)})
        if len(dept_stats) >= 2:
            ratios = [d["high_grade_ratio"] for d in dept_stats]
            mean_r = np.mean(ratios)
            cv = round(np.std(ratios) / mean_r * 100, 1) if mean_r else 0
            result["dept_distribution_cv"] = cv
            result["dept_high_grade_ratios"] = sorted(dept_stats, key=lambda x: -x["high_grade_ratio"])
            if cv < 10:
                result["dept_cv_level"] = "部门间评级标准较一致"
            elif cv < 20:
                result["dept_cv_level"] = "有一定差异，需校准"
            else:
                result["dept_cv_level"] = "差异较大，校准机制可能失效"

    return result


# ── 二、流程完成率类指标 ────────────────────────────────────────────────
def calc_process(df):
    result = {}
    total = len(df)
    stages_result = []
    prev_count = total

    for field, label in PROCESS_STAGES:
        if field not in df.columns:
            continue
        completed = df[field].notna().sum()
        rate = safe_div(completed, total)
        conv_from_prev = safe_div(completed, prev_count) if prev_count else 0
        stages_result.append({
            "stage": label,
            "should_complete": total,
            "completed": int(completed),
            "completion_rate": rate,
            "conversion_from_prev": conv_from_prev,
        })
        prev_count = completed

        # 平均耗时（如果有开始时间——这里用相邻环节差值近似）
        # 耗时需要更细的时间数据，这里只做基础统计

    result["stages"] = stages_result
    if stages_result:
        result["overall_conversion_rate"] = stages_result[-1]["completion_rate"]
        # 识别卡点
        bottleneck = min(stages_result, key=lambda s: s["conversion_from_prev"])
        result["bottleneck"] = {
            "stage": bottleneck["stage"],
            "conversion_rate": bottleneck["conversion_from_prev"],
        }
    return result


# ── 三、覆盖率与参与率 ──────────────────────────────────────────────────
def calc_coverage(df, total_should=None):
    result = {}
    actual = len(df)
    if total_should and total_should > 0:
        result["coverage_rate"] = safe_div(actual, total_should)
        result["should_participate"] = total_should
        result["actual_participate"] = actual
        result["not_participated"] = total_should - actual
    else:
        result["coverage_rate"] = "需提供应参评总人数"
        result["actual_participate"] = actual

    # 按部门覆盖率
    if "department" in df.columns:
        dept_counts = df["department"].value_counts().to_dict()
        result["by_department"] = [{"department": k, "count": v} for k, v in sorted(dept_counts.items(), key=lambda x: -x[1])]

    return result


# ── 四、敬业度调研类指标 ────────────────────────────────────────────────
def calc_engagement(survey_df, detail_df=None):
    result = {}
    if survey_df is None or survey_df.empty:
        return {"available": False, "message": "未提供敬业度调研数据"}

    result["available"] = True
    result["valid_responses"] = len(survey_df)

    dims = ["team_work", "work_itself", "leadership", "career_dev", "compensation", "performance_mgmt"]
    dim_labels = {
        "team_work": "团队协作", "work_itself": "工作本身", "leadership": "领导管理",
        "career_dev": "职业发展", "compensation": "薪酬福利", "performance_mgmt": "绩效管理",
    }

    dim_scores = []
    for d in dims:
        if d in survey_df.columns:
            avg = round(pd.to_numeric(survey_df[d], errors="coerce").mean(), 2)
            dim_scores.append({"dimension": dim_labels.get(d, d), "score": avg})
    result["dimension_scores"] = dim_scores

    if "overall" in survey_df.columns:
        overall = pd.to_numeric(survey_df["overall"], errors="coerce")
        result["overall_score"] = round(overall.mean(), 2)
        result["overall_score_100"] = round((overall.mean() - 1) / 4 * 100, 1)
        # 敬业度分布
        result["high_engagement_ratio"] = safe_div((overall >= 4.5).sum(), len(overall.dropna()))
        result["low_engagement_ratio"] = safe_div((overall < 3.0).sum(), len(overall.dropna()))

    # 绩效管理细分维度
    if detail_df is not None and not detail_df.empty:
        detail_dims = ["goal_clarity", "feedback_timeliness", "feedback_quality",
                       "procedural_fairness", "distributive_fairness", "dev_alignment"]
        detail_labels = {
            "goal_clarity": "目标清晰度", "feedback_timeliness": "反馈及时性",
            "feedback_quality": "反馈质量", "procedural_fairness": "程序公平",
            "distributive_fairness": "分配公平", "dev_alignment": "发展关联",
        }
        detail_scores = []
        for d in detail_dims:
            if d in detail_df.columns:
                avg = round(pd.to_numeric(detail_df[d], errors="coerce").mean(), 2)
                detail_scores.append({"dimension": detail_labels.get(d, d), "score": avg})
        result["performance_detail_scores"] = detail_scores

    return result


# ── 五、交叉分析类指标 ──────────────────────────────────────────────────
def calc_cross_analysis(results_df, survey_df, grades_order):
    result = {}
    if results_df is None or survey_df is None:
        return {"available": False, "message": "绩效结果或敬业度数据缺失，无法交叉分析"}

    # 合并数据
    if "employee_id" in results_df.columns and "employee_id" in survey_df.columns:
        merged = results_df.merge(survey_df[["employee_id", "overall"]], on="employee_id", how="inner")
    elif "department" in results_df.columns and "department" in survey_df.columns:
        # 按部门聚合后关联（粒度不同，仅做参考）
        merged = None
    else:
        return {"available": False, "message": "无法关联绩效与敬业度数据（缺少 employee_id）"}

    if merged is None or merged.empty or "overall" not in merged.columns:
        return {"available": False, "message": "关联后无有效数据"}

    merged["overall"] = pd.to_numeric(merged["overall"], errors="coerce")
    merged = merged.dropna(subset=["overall", "performance_grade"])

    if len(merged) < 5:
        return {"available": False, "message": f"有效交叉样本仅 {len(merged)} 条，结论需谨慎"}

    # 绩效等级 → 数值
    grade_map = {g: len(grades_order) - i for i, g in enumerate(grades_order)}
    merged["grade_num"] = merged["performance_grade"].map(grade_map)

    # 相关系数
    corr = pearson_corr(merged["grade_num"], merged["overall"])
    if corr is not None:
        result["performance_engagement_correlation"] = corr
        if corr > 0.7:
            result["correlation_interpretation"] = "高度正相关，需注意是否存在晕轮效应"
        elif corr > 0.5:
            result["correlation_interpretation"] = "中度正相关，绩效与敬业度关联较强"
        elif corr > 0.3:
            result["correlation_interpretation"] = "低度正相关，基本合理"
        elif corr >= 0:
            result["correlation_interpretation"] = "相关性弱，绩效管理可能未有效驱动敬业度"
        else:
            result["correlation_interpretation"] = "负相关，异常，需深入分析"

    # 各等级敬业度均值
    grade_engagement = []
    for g in grades_order:
        sub = merged[merged["performance_grade"] == g]
        if len(sub) > 0:
            grade_engagement.append({
                "grade": g,
                "count": len(sub),
                "avg_engagement": round(sub["overall"].mean(), 2),
            })
    result["grade_engagement"] = grade_engagement

    # 四象限分析
    high_grades = set(grades_order[:max(1, len(grades_order) // 3)])
    low_grades = set(grades_order[-(max(1, len(grades_order) // 3)):])
    high_engage_th = 4.0
    low_engage_th = 3.5

    total = len(merged)
    star = merged[(merged["performance_grade"].isin(high_grades)) & (merged["overall"] >= high_engage_th)]
    risk = merged[(merged["performance_grade"].isin(high_grades)) & (merged["overall"] < low_engage_th)]
    potential = merged[(merged["performance_grade"].isin(low_grades)) & (merged["overall"] >= high_engage_th)]
    problem = merged[(merged["performance_grade"].isin(low_grades)) & (merged["overall"] < low_engage_th)]

    result["four_quadrants"] = {
        "star_high_perf_high_engage": {"count": len(star), "ratio": safe_div(len(star), total)},
        "risk_high_perf_low_engage": {"count": len(risk), "ratio": safe_div(len(risk), total)},
        "potential_low_perf_high_engage": {"count": len(potential), "ratio": safe_div(len(potential), total)},
        "problem_low_perf_low_engage": {"count": len(problem), "ratio": safe_div(len(problem), total)},
    }

    # 高绩效低敬业占比（人才流失风险预警）
    high_perf_total = merged[merged["performance_grade"].isin(high_grades)]
    if len(high_perf_total) > 0:
        result["high_perf_low_engage_ratio"] = safe_div(len(risk), len(high_perf_total))

    result["available"] = True
    return result


# ── 六、环比对比 ────────────────────────────────────────────────────────
def calc_period_over_period(current_df, prev_df, grades_order):
    if prev_df is None or prev_df.empty:
        return {"available": False, "message": "未提供上周期数据"}

    result = {"available": True}
    cur_dist = current_df["performance_grade"].value_counts(normalize=True) * 100
    prev_dist = prev_df["performance_grade"].value_counts(normalize=True) * 100

    comparison = []
    for g in grades_order:
        c = round(cur_dist.get(g, 0), 1)
        p = round(prev_dist.get(g, 0), 1)
        comparison.append({
            "grade": g,
            "current_ratio": c,
            "previous_ratio": p,
            "change": round(c - p, 1),
        })
    result["distribution_comparison"] = comparison
    result["current_total"] = len(current_df)
    result["previous_total"] = len(prev_df)
    result["headcount_change"] = len(current_df) - len(prev_df)
    return result


# ── 主流程 ──────────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(description="绩效周期复盘核心指标计算")
    parser.add_argument("--results", required=True, help="绩效结果 Excel 路径")
    parser.add_argument("--survey", help="敬业度调研 Excel 路径")
    parser.add_argument("--config", help="周期配置 config.json 路径")
    parser.add_argument("--prev-results", help="上周期绩效结果 Excel 路径（用于环比）")
    parser.add_argument("--output", help="输出 JSON 文件路径（默认打印到 stdout）")
    args = parser.parse_args()

    # 读取配置
    config = {}
    if args.config and os.path.exists(args.config):
        with open(args.config, "r", encoding="utf-8") as f:
            config = json.load(f)

    grades_order = config.get("grade_system", {}).get("grades", ["S", "A", "B", "C", "D"])
    target_dist = config.get("grade_system", {}).get("target_distribution")
    total_should = config.get("total_should_participate")

    # 读取绩效结果
    if not os.path.exists(args.results):
        print(json.dumps({"error": f"绩效结果文件不存在: {args.results}"}, ensure_ascii=False))
        sys.exit(1)

    results_df = normalize_columns(pd.read_excel(args.results, sheet_name=0))

    # 读取敬业度
    survey_df = None
    detail_df = None
    if args.survey and os.path.exists(args.survey):
        xls = pd.ExcelFile(args.survey)
        if len(xls.sheet_names) > 0:
            survey_df = normalize_columns(pd.read_excel(args.survey, sheet_name=0))
        if len(xls.sheet_names) > 1:
            detail_df = normalize_columns(pd.read_excel(args.survey, sheet_name=1))

    # 读取上周期
    prev_df = None
    if args.prev_results and os.path.exists(args.prev_results):
        prev_df = normalize_columns(pd.read_excel(args.prev_results, sheet_name=0))

    output = {
        "meta": {
            "generated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "cycle_name": config.get("cycle_name", "未指定"),
            "grades_order": grades_order,
            "target_distribution": target_dist,
        },
        "performance_distribution": calc_distribution(results_df, grades_order, target_dist),
        "process_completion": calc_process(results_df),
        "coverage": calc_coverage(results_df, total_should),
        "engagement": calc_engagement(survey_df, detail_df),
        "cross_analysis": calc_cross_analysis(results_df, survey_df, grades_order),
        "period_over_period": calc_period_over_period(results_df, prev_df, grades_order) if prev_df is not None else {"available": False, "message": "未提供上周期数据"},
    }

    json_str = json.dumps(output, ensure_ascii=False, indent=2)

    if args.output:
        with open(args.output, "w", encoding="utf-8") as f:
            f.write(json_str)
        print(f"指标计算完成，结果已写入: {args.output}")
    else:
        print(json_str)


if __name__ == "__main__":
    main()
