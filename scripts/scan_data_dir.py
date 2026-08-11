#!/usr/bin/env python3
"""
绩效周期复盘 - 数据目录扫描脚本

扫描指定周期目录，自动识别数据文件，输出数据完整性报告。

用法:
    python3 scan_data_dir.py --dir <周期目录路径> [--output <输出json>]

输出: JSON，包含发现的文件、数据完整性、上周期识别等信息。
"""

import argparse
import json
import os
import re
import sys
from datetime import datetime


# 预期文件规范
EXPECTED_FILES = {
    "performance_results": {
        "dir_keywords": ["绩效结果", "01-绩效结果", "performance"],
        "file_keywords": ["performance-results", "绩效结果", "绩效明细", "performance_results"],
        "extensions": [".xlsx", ".xls", ".csv"],
        "required": True,
        "label": "绩效结果数据",
    },
    "engagement_survey": {
        "dir_keywords": ["敬业度", "02-敬业度", "engagement", "调研"],
        "file_keywords": ["engagement-survey", "敬业度", "调研", "engagement_survey", "survey"],
        "extensions": [".xlsx", ".xls", ".csv"],
        "required": False,
        "label": "敬业度调研数据",
    },
    "scheme_changes": {
        "dir_keywords": ["方案变更", "03-方案变更", "scheme", "变更"],
        "file_keywords": ["scheme-changes", "方案变更", "变更说明", "scheme_changes"],
        "extensions": [".md", ".docx", ".txt"],
        "required": False,
        "label": "方案变更说明",
    },
    "config": {
        "dir_keywords": [],
        "file_keywords": ["config"],
        "extensions": [".json"],
        "required": False,
        "label": "周期配置",
    },
    "supplementary": {
        "dir_keywords": ["补充材料", "04-补充", "supplementary", "补充"],
        "file_keywords": [],
        "extensions": [".xlsx", ".xls", ".csv", ".docx", ".md", ".pdf"],
        "required": False,
        "label": "补充材料",
    },
}


def find_files_by_keywords(root_dir, dir_keywords, file_keywords, extensions):
    """在目录中按关键词查找文件。优先级：精确文件名 > 目录关键词 > 文件关键词。"""
    results = []

    if not os.path.isdir(root_dir):
        return results

    # 遍历所有文件
    for dirpath, dirnames, filenames in os.walk(root_dir):
        rel_dir = os.path.relpath(dirpath, root_dir)

        # 检查目录是否匹配关键词
        dir_match = any(kw.lower() in rel_dir.lower() for kw in dir_keywords) if dir_keywords else False

        for fname in filenames:
            fpath = os.path.join(dirpath, fname)
            name_lower = fname.lower()
            ext = os.path.splitext(fname)[1].lower()

            if ext not in extensions:
                continue

            # 精确匹配文件名关键词
            file_match = any(kw.lower() in name_lower for kw in file_keywords) if file_keywords else False

            if file_match or (dir_match and not file_keywords):
                results.append({
                    "path": fpath,
                    "filename": fname,
                    "size": os.path.getsize(fpath),
                    "match_type": "filename" if file_match else "directory",
                })

    return results


def detect_cycle_dirs(root_dir):
    """识别数据仓库中的所有周期目录，按名称排序。"""
    if not os.path.isdir(root_dir):
        return []

    cycle_pattern = re.compile(r"^\d{4}[-_]?(H[12]|Q[1-4])$", re.IGNORECASE)
    cycles = []

    for entry in os.listdir(root_dir):
        full = os.path.join(root_dir, entry)
        if os.path.isdir(full) and cycle_pattern.match(entry):
            cycles.append(entry)

    return sorted(cycles)


def find_previous_cycle(root_dir, current_cycle):
    """找到上一周期目录。"""
    cycles = detect_cycle_dirs(root_dir)
    if current_cycle in cycles:
        idx = cycles.index(current_cycle)
        if idx > 0:
            return cycles[idx - 1]
    return None


def scan_cycle_dir(cycle_dir):
    """扫描单个周期目录。"""
    result = {
        "cycle_dir": cycle_dir,
        "exists": os.path.isdir(cycle_dir),
        "files_found": {},
        "missing_required": [],
        "missing_optional": [],
        "all_files": [],
    }

    if not os.path.isdir(cycle_dir):
        result["error"] = f"目录不存在: {cycle_dir}"
        return result

    # 列出所有文件
    for dirpath, _, filenames in os.walk(cycle_dir):
        for fname in filenames:
            if fname.startswith(".") or fname.startswith("~$"):
                continue
            fpath = os.path.join(dirpath, fname)
            result["all_files"].append({
                "path": fpath,
                "filename": fname,
                "size": os.path.getsize(fpath),
            })

    # 按规范识别文件
    for key, spec in EXPECTED_FILES.items():
        found = find_files_by_keywords(
            cycle_dir,
            spec["dir_keywords"],
            spec["file_keywords"],
            spec["extensions"],
        )
        result["files_found"][key] = {
            "label": spec["label"],
            "required": spec["required"],
            "found": len(found) > 0,
            "files": found,
        }
        if not found:
            if spec["required"]:
                result["missing_required"].append(spec["label"])
            else:
                result["missing_optional"].append(spec["label"])

    # 完整性评分
    total = len(EXPECTED_FILES)
    found_count = sum(1 for v in result["files_found"].values() if v["found"])
    result["completeness_score"] = round(found_count / total * 100, 1)

    return result


def main():
    parser = argparse.ArgumentParser(description="绩效周期数据目录扫描")
    parser.add_argument("--dir", required=True, help="周期目录路径（如 .../绩效数据仓库/2026-H1）")
    parser.add_argument("--output", help="输出 JSON 文件路径")
    args = parser.parse_args()

    cycle_dir = os.path.abspath(args.dir)
    result = scan_cycle_dir(cycle_dir)

    # 尝试识别数据仓库根目录和上一周期
    parent_dir = os.path.dirname(cycle_dir)
    cycle_name = os.path.basename(cycle_dir)
    prev_cycle = find_previous_cycle(parent_dir, cycle_name)
    if prev_cycle:
        prev_dir = os.path.join(parent_dir, prev_cycle)
        result["previous_cycle"] = {
            "name": prev_cycle,
            "dir": prev_dir,
            "exists": os.path.isdir(prev_dir),
        }

    result["meta"] = {
        "scanned_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "cycle_name": cycle_name,
    }

    json_str = json.dumps(result, ensure_ascii=False, indent=2)

    if args.output:
        with open(args.output, "w", encoding="utf-8") as f:
            f.write(json_str)
        print(f"扫描完成，结果已写入: {args.output}")
    else:
        print(json_str)

    # 退出码：缺少必填文件时返回 1
    sys.exit(1 if result["missing_required"] else 0)


if __name__ == "__main__":
    main()
