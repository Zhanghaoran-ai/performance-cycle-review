#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
飞书绩效 API 数据获取脚本
通过飞书绩效 OpenAPI 自动拉取周期数据，转换为 calc_metrics.py 可处理的统一格式。

用法:
    python3 fetch_performance_data.py --app-id <APP_ID> --app-secret <APP_SECRET> \
        [--semester-id <SEMESTER_ID>] [--semester-name <NAME>] \
        --output <OUTPUT_DIR>

环境变量:
    FEISHU_APP_ID      应用 ID（可替代 --app-id）
    FEISHU_APP_SECRET  应用密钥（可替代 --app-secret）

输出:
    <OUTPUT_DIR>/performance-results.xlsx  绩效结果明细（与模板格式对齐）
    <OUTPUT_DIR>/raw_data.json             原始 API 返回数据（调试用）
    <OUTPUT_DIR>/fetch_summary.json        数据获取摘要
"""

import argparse
import json
import os
import sys
import time
from datetime import datetime
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import unquote

import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

# ============================================================
# 常量
# ============================================================
FEISHU_BASE = "https://open.feishu.cn/open-apis"
TOKEN_URL = f"{FEISHU_BASE}/auth/v3/tenant_access_token/internal"

# API 路径
API_SEMESTERS = f"{FEISHU_BASE}/performance/v1/semesters"
API_REVIEWEES = f"{FEISHU_BASE}/performance/v2/reviewees/query"
API_REVIEW_DATAS = f"{FEISHU_BASE}/performance/v2/review_datas/query"
API_METRIC_DETAILS = f"{FEISHU_BASE}/performance/v2/metric_details/query"

# 环节类型映射（API stage_type -> 中文环节名）
STAGE_TYPE_MAP = {
    "summarize_key_outputs": "工作总结",
    "review": "评估",
    "communication_and_open_result": "结果沟通",
    "view_result": "结果查看",
    "reconsideration": "结果复议",
    "leader_review": "终评",
}

# 环节状态映射（progress -> 中文）
# 通用环节：0未开始 1待完成 2已截止 3已完成
# 查看结果：0已开通 1待确认 2已截止 3已确认 4已复议
PROGRESS_MAP = {
    0: "未开始",
    1: "待完成",
    2: "已截止",
    3: "已完成",
    4: "已复议",
}

# 标准绩效等级（用于映射和校验）
STANDARD_GRADES = ["S", "A", "B", "C", "D"]

# 频率限制：各 API 20次/分钟，调用间隔至少 3 秒
API_CALL_INTERVAL = 3.1


# ============================================================
# 工具函数
# ============================================================
def log(msg: str):
    """带时间戳的日志输出"""
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}", flush=True)


def safe_get(d: dict, *keys, default=None):
    """安全获取嵌套字典值"""
    cur = d
    for k in keys:
        if not isinstance(cur, dict):
            return default
        cur = cur.get(k)
        if cur is None:
            return default
    return cur


def rate_limit(last_call: float) -> float:
    """简单的频率限制，确保两次调用间隔 >= API_CALL_INTERVAL 秒"""
    elapsed = time.time() - last_call
    if elapsed < API_CALL_INTERVAL:
        time.sleep(API_CALL_INTERVAL - elapsed)
    return time.time()


# ============================================================
# 认证
# ============================================================
def get_tenant_access_token(app_id: str, app_secret: str) -> str:
    """获取 tenant_access_token"""
    resp = requests.post(
        TOKEN_URL,
        json={"app_id": app_id, "app_secret": app_secret},
        timeout=30,
    )
    resp.raise_for_status()
    data = resp.json()
    if data.get("code") != 0:
        raise RuntimeError(f"获取 token 失败: code={data.get('code')}, msg={data.get('msg')}")
    token = data.get("tenant_access_token")
    if not token:
        raise RuntimeError("响应中未找到 tenant_access_token")
    log(f"获取 tenant_access_token 成功（有效期 {data.get('expire', '?')} 秒）")
    return token


def auth_headers(token: str) -> dict:
    """构造认证请求头"""
    return {
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json; charset=utf-8",
    }


# ============================================================
# API 调用封装
# ============================================================
def api_request(method: str, url: str, token: str, last_call: float,
                params: dict = None, json_body: dict = None) -> Tuple[dict, float]:
    """通用 API 请求，返回 (响应JSON, 调用时间戳)"""
    last_call = rate_limit(last_call)
    resp = requests.request(
        method, url,
        headers=auth_headers(token),
        params=params,
        json=json_body,
        timeout=60,
    )
    if resp.status_code != 200:
        # 打印错误响应内容便于调试
        log(f"  API HTTP 错误: {resp.status_code}")
        log(f"  响应内容: {resp.text[:500]}")
    resp.raise_for_status()
    data = resp.json()
    if data.get("code") != 0:
        err_code = data.get("code")
        err_msg = data.get("msg")
        # 常见错误码提示
        if err_code == 1580901:
            raise RuntimeError(f"API 错误: 租户无绩效席位（1580901），请联系管理员开通")
        elif err_code == 1580105:
            raise RuntimeError(f"API 错误: 周期 ID 不存在（1580105）")
        elif err_code == 1580102:
            raise RuntimeError(f"API 错误: 请求参数无效（1580102）: {err_msg}")
        else:
            raise RuntimeError(f"API 错误: code={err_code}, msg={err_msg}")
    return data, last_call


def fetch_semesters(token: str, last_call: float) -> Tuple[List[dict], float]:
    """获取周期列表"""
    log("获取周期列表...")
    data, last_call = api_request("GET", API_SEMESTERS, token, last_call,
                                  params={"page_size": 50})
    items = safe_get(data, "data", "items", default=[])
    log(f"  共获取 {len(items)} 个周期")
    return items, last_call


def fetch_reviewees(token: str, last_call: float, semester_id: str,
                    user_id_type: str = "open_id") -> Tuple[List[dict], float]:
    """获取被评估人列表（自动分页）"""
    log(f"获取周期 {semester_id} 的被评估人列表...")
    all_reviewees = []
    page_token = None
    page = 1

    while True:
        params = {"user_id_type": user_id_type, "page_size": 50}
        if page_token:
            params["page_token"] = page_token

        body = {"semester_id": semester_id}
        data, last_call = api_request("POST", API_REVIEWEES, token, last_call,
                                      params=params, json_body=body)

        reviewees = safe_get(data, "data", "reviewees", default=[])
        all_reviewees.extend(reviewees)
        log(f"  第 {page} 页: {len(reviewees)} 人，累计 {len(all_reviewees)} 人")

        has_more = safe_get(data, "data", "has_more", default=False)
        page_token = safe_get(data, "data", "page_token")
        # page_token 可能已被 URL 编码，先解码避免 requests 双重编码
        if page_token:
            page_token = unquote(page_token)
        if not has_more or not page_token:
            break
        page += 1

    log(f"  被评估人总数: {len(all_reviewees)}")
    return all_reviewees, last_call


def fetch_review_datas(token: str, last_call: float, semester_id: str,
                       reviewee_user_ids: List[str],
                       user_id_type: str = "open_id") -> Tuple[List[dict], float]:
    """
    获取绩效详情数据（分批，每批最多 10 人）
    返回所有被评估人的 review_profile 列表
    """
    log(f"获取绩效详情数据，共 {len(reviewee_user_ids)} 人，分批查询...")
    all_datas = []
    batch_size = 10  # API 限制 reviewee_user_ids 长度 0~10

    for i in range(0, len(reviewee_user_ids), batch_size):
        batch = reviewee_user_ids[i:i + batch_size]
        batch_num = i // batch_size + 1
        log(f"  第 {batch_num} 批: {len(batch)} 人（{i+1}-{i+len(batch)}）")

        body = {
            "semester_ids": [semester_id],
            "reviewee_user_ids": batch,
            "stage_types": ["leader_review", "communication_and_open_result",
                            "summarize_key_outputs", "review", "view_result"],
        }
        params = {"user_id_type": user_id_type}

        data, last_call = api_request("POST", API_REVIEW_DATAS, token, last_call,
                                      params=params, json_body=body)

        datas = safe_get(data, "data", "datas", default=[])
        all_datas.extend(datas)

    log(f"  共获取 {len(all_datas)} 人的绩效详情数据")
    return all_datas, last_call


def fetch_metric_details(token: str, last_call: float, semester_id: str,
                         reviewee_user_ids: List[str],
                         user_id_type: str = "open_id") -> Tuple[List[dict], float]:
    """
    获取关键指标明细（分批，每批最多 50 人）
    """
    log(f"获取关键指标明细，共 {len(reviewee_user_ids)} 人...")
    all_metrics = []
    batch_size = 50

    for i in range(0, len(reviewee_user_ids), batch_size):
        batch = reviewee_user_ids[i:i + batch_size]
        body = {
            "semester_id": semester_id,
            "reviewee_user_ids": batch,
        }
        params = {"user_id_type": user_id_type}

        data, last_call = api_request("POST", API_METRIC_DETAILS, token, last_call,
                                      params=params, json_body=body)

        metrics = safe_get(data, "data", "reviewee_metrics", default=[])
        if isinstance(metrics, dict):
            # 某些版本返回 dict 格式
            metrics = list(metrics.values()) if isinstance(metrics, dict) else []
        all_metrics.extend(metrics)

    log(f"  共获取 {len(all_metrics)} 人的关键指标数据")
    return all_metrics, last_call


# ============================================================
# 数据解析与转换
# ============================================================
def extract_grade_option_map(review_datas: List[dict]) -> Dict[str, str]:
    """
    从绩效详情数据中提取 option_id -> 等级标签 的映射。
    尝试从返回数据的 indicators / templates 等字段中查找。
    """
    option_map = {}

    # 尝试从 data 顶层的 indicators 提取（v1 格式）
    for rd in review_datas:
        # 某些响应可能在顶层包含 indicators
        indicators = rd.get("indicators") or []
        for ind in indicators:
            for opt in ind.get("options", []):
                opt_id = opt.get("id")
                label = opt.get("label")
                if opt_id and label:
                    option_map[opt_id] = label

    # 如果没找到，尝试从 stages -> records -> units 中推断
    # （这里只能收集 option_id，无法知道 label，留空后续处理）
    return option_map


def extract_user_grade(review_profile: dict, option_map: Dict[str, str]) -> Tuple[Optional[str], Optional[float]]:
    """
    从单个被评估人的绩效详情中提取最终绩效等级和评分。
    优先从 leader_review（终评）环节提取。
    返回 (grade_label, score)
    """
    stages = review_profile.get("stages", [])

    for stage in stages:
        if stage.get("stage_type") != "leader_review":
            continue

        records = stage.get("records", [])
        for record in records:
            units = record.get("units", [])
            for unit in units:
                details = unit.get("data", [])
                for d in details:
                    # 优先取有 option_id 的（等级评估项）
                    option_id = d.get("option_id")
                    score = d.get("score")
                    if option_id:
                        grade = option_map.get(option_id, option_id)
                        return grade, float(score) if score else None
                    # 如果没有 option_id 但有 score，也返回
                    if score and not option_id:
                        return None, float(score)

    return None, None


def extract_stage_completion(review_profile: dict) -> Dict[str, dict]:
    """
    提取各环节的完成状态。
    返回 {stage_type: {"progress": int, "status": str, "submit_time": str}}
    """
    result = {}
    stages = review_profile.get("stages", [])

    for stage in stages:
        stage_type = stage.get("stage_type")
        if not stage_type:
            continue

        # progress 可能在 stage 顶层，也可能在 record 里
        progress = stage.get("progress")
        submit_time = None
        records = stage.get("records", [])
        for record in records:
            if progress is None:
                progress = record.get("progress")
            units = record.get("units", [])
            for unit in units:
                details = unit.get("data", [])
                for d in details:
                    st = d.get("submit_time")
                    if st:
                        st_int = int(st) if str(st).isdigit() else 0
                        if st_int > 0:
                            submit_time = datetime.fromtimestamp(st_int / 1000).strftime("%Y-%m-%d")

        result[stage_type] = {
            "progress": progress,
            "status": PROGRESS_MAP.get(progress, "未知"),
            "submit_time": submit_time,
        }

    return result


def build_performance_results(reviewees: List[dict], review_datas: List[dict],
                              option_map: Dict[str, str],
                              user_id_type: str = "open_id") -> List[dict]:
    """
    构建绩效结果明细列表，每条记录对应一个被评估人。
    输出字段与 performance-template.xlsx 对齐。
    """
    # 建立 user_id -> review_profile 的映射
    review_map = {}
    for rd in review_datas:
        uid = safe_get(rd, "user_id", user_id_type)
        if uid:
            review_map[uid] = rd

    results = []
    for reviewee in reviewees:
        uid = safe_get(reviewee, "reviewee_user_id", user_id_type)
        if not uid:
            continue

        profile = review_map.get(uid, {})
        grade, score = extract_user_grade(profile, option_map)
        stages = extract_stage_completion(profile)

        # 各环节完成日期
        summary_date = stages.get("summarize_key_outputs", {}).get("submit_time", "")
        review_date = stages.get("review", {}).get("submit_time", "")
        leader_review_date = stages.get("leader_review", {}).get("submit_time", "")
        calibration_date = ""  # API 不包含校准环节
        communication_date = stages.get("communication_and_open_result", {}).get("submit_time", "")

        # 各环节完成状态（1=完成，0=未完成）
        def is_done(stage_type):
            p = stages.get(stage_type, {}).get("progress")
            return 1 if p == 3 else 0

        record = {
            "employee_id": uid,
            "name": "",  # API 不返回姓名，需通讯录补充
            "department": "",  # API 不返回部门，需通讯录补充
            "performance_grade": grade or "",
            "performance_score": score if score is not None else "",
            "goal_setting_complete": 1,  # 目标设定默认完成（被圈定即算）
            "self_review_complete": is_done("summarize_key_outputs"),
            "leader_review_complete": is_done("leader_review"),
            "calibration_complete": 0,  # 校准环节 API 不包含
            "communication_complete": is_done("communication_and_open_result"),
            "goal_setting_date": "",
            "self_review_date": summary_date,
            "leader_review_date": leader_review_date,
            "calibration_date": calibration_date,
            "communication_date": communication_date,
        }
        results.append(record)

    return results


# ============================================================
# Excel 输出
# ============================================================
def write_performance_excel(results: List[dict], output_path: str):
    """将绩效结果写入 Excel，格式与 performance-template.xlsx 对齐"""
    wb = openpyxl.Workbook()

    # Sheet1: 绩效结果
    ws1 = wb.active
    ws1.title = "绩效结果"

    headers = [
        "employee_id", "name", "department",
        "performance_grade", "performance_score",
        "goal_setting_complete", "self_review_complete",
        "leader_review_complete", "calibration_complete", "communication_complete",
        "goal_setting_date", "self_review_date",
        "leader_review_date", "calibration_date", "communication_date",
    ]

    # 表头样式
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center")

    for col, h in enumerate(headers, 1):
        cell = ws1.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    # 数据行
    for row_idx, record in enumerate(results, 2):
        for col_idx, h in enumerate(headers, 1):
            ws1.cell(row=row_idx, column=col_idx, value=record.get(h, ""))

    # 自动列宽
    for col in ws1.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws1.column_dimensions[col_letter].width = min(max_len + 2, 30)

    wb.save(output_path)
    log(f"绩效结果已写入: {output_path}（{len(results)} 条记录）")


# ============================================================
# 主流程
# ============================================================
def main():
    parser = argparse.ArgumentParser(description="飞书绩效 API 数据获取脚本")
    parser.add_argument("--app-id", default=os.environ.get("FEISHU_APP_ID"),
                        help="飞书应用 ID（或设置 FEISHU_APP_ID 环境变量）")
    parser.add_argument("--app-secret", default=os.environ.get("FEISHU_APP_SECRET"),
                        help="飞书应用密钥（或设置 FEISHU_APP_SECRET 环境变量）")
    parser.add_argument("--semester-id", help="绩效周期 ID（不填则列出所有周期）")
    parser.add_argument("--semester-name", help="按周期名称匹配（支持模糊匹配）")
    parser.add_argument("--output", required=True, help="输出目录")
    parser.add_argument("--user-id-type", default="open_id",
                        choices=["open_id", "union_id", "user_id"],
                        help="用户 ID 类型（默认 open_id）")
    parser.add_argument("--skip-metrics", action="store_true",
                        help="跳过关键指标明细获取（可选）")
    parser.add_argument("--list-semesters", action="store_true",
                        help="仅列出周期列表，不获取数据")

    args = parser.parse_args()

    # 校验参数
    if not args.app_id or not args.app_secret:
        print("错误: 必须提供 --app-id 和 --app-secret（或设置环境变量）", file=sys.stderr)
        sys.exit(1)

    # 创建输出目录
    os.makedirs(args.output, exist_ok=True)

    last_call = time.time()

    # Step 1: 获取 token
    token = get_tenant_access_token(args.app_id, args.app_secret)

    # Step 2: 获取周期列表
    semesters, last_call = fetch_semesters(token, last_call)

    if not semesters:
        print("错误: 未找到任何绩效周期，请确认租户已开通绩效模块", file=sys.stderr)
        sys.exit(1)

    # 仅列出周期
    if args.list_semesters:
        print("\n=== 可用绩效周期 ===")
        for s in semesters:
            name = safe_get(s, "name", "zh-CN", default=s.get("name", {}).get("en-US", "未知"))
            start = datetime.fromtimestamp(int(s["start_time"]) / 1000).strftime("%Y-%m-%d") if s.get("start_time") else "?"
            end = datetime.fromtimestamp(int(s["end_time"]) / 1000).strftime("%Y-%m-%d") if s.get("end_time") else "?"
            print(f"  ID: {s['id']}")
            print(f"  名称: {name}")
            print(f"  类型: {s.get('type_group', '?')} / {s.get('type', '?')}")
            print(f"  状态: {s.get('progress', '?')}")
            print(f"  时间: {start} ~ {end}")
            print()
        return

    # Step 3: 确定目标周期
    semester_id = args.semester_id
    semester_name = args.semester_name

    if not semester_id and not semester_name:
        # 默认取最新的已启动周期
        enabled = [s for s in semesters if s.get("progress") == "enabled"]
        if enabled:
            target = max(enabled, key=lambda s: int(s.get("start_time", "0")))
            semester_id = target["id"]
            name = safe_get(target, "name", "zh-CN", default="未命名")
            log(f"未指定周期，自动选择最新已启动周期: {name} (ID: {semester_id})")
        else:
            print("错误: 未找到已启动的绩效周期，请用 --semester-id 指定", file=sys.stderr)
            sys.exit(1)
    elif semester_name and not semester_id:
        # 按名称模糊匹配
        matched = [s for s in semesters
                   if semester_name in safe_get(s, "name", "zh-CN", default="")
                   or semester_name in safe_get(s, "name", "en-US", default="")]
        if not matched:
            print(f"错误: 未找到名称包含 '{semester_name}' 的周期", file=sys.stderr)
            sys.exit(1)
        if len(matched) > 1:
            print(f"警告: 找到 {len(matched)} 个匹配周期，使用第一个", file=sys.stderr)
        semester_id = matched[0]["id"]
        log(f"按名称匹配到周期: {semester_id}")

    # 找到目标周期的详细信息
    target_semester = next((s for s in semesters if s["id"] == semester_id), None)
    if not target_semester:
        print(f"错误: 周期 ID {semester_id} 不存在", file=sys.stderr)
        sys.exit(1)

    semester_name_cn = safe_get(target_semester, "name", "zh-CN", default="未命名")
    log(f"目标周期: {semester_name_cn} (ID: {semester_id})")

    # Step 4: 获取被评估人列表
    reviewees, last_call = fetch_reviewees(token, last_call, semester_id, args.user_id_type)

    if not reviewees:
        print("错误: 该周期下没有被评估人", file=sys.stderr)
        sys.exit(1)

    # 提取 user_id 列表
    user_ids = []
    for r in reviewees:
        uid = safe_get(r, "reviewee_user_id", args.user_id_type)
        if uid:
            user_ids.append(uid)

    log(f"有效被评估人 ID 数量: {len(user_ids)}")

    # Step 5: 获取绩效详情数据
    review_datas, last_call = fetch_review_datas(token, last_call, semester_id, user_ids, args.user_id_type)

    # Step 6: （可选）获取关键指标明细
    metric_details = []
    if not args.skip_metrics:
        try:
            metric_details, last_call = fetch_metric_details(token, last_call, semester_id, user_ids, args.user_id_type)
        except Exception as e:
            log(f"警告: 获取关键指标明细失败（不影响主流程）: {e}")

    # Step 7: 解析等级映射
    option_map = extract_grade_option_map(review_datas)
    if option_map:
        log(f"提取到 {len(option_map)} 个等级选项映射")
    else:
        log("警告: 未能从响应中提取等级选项映射，绩效等级将显示为 option_id")

    # Step 8: 构建绩效结果
    results = build_performance_results(reviewees, review_datas, option_map, args.user_id_type)

    # 统计
    grade_count = sum(1 for r in results if r["performance_grade"])
    log(f"绩效结果统计: 共 {len(results)} 人，其中 {grade_count} 人有绩效等级")

    # Step 9: 输出文件
    excel_path = os.path.join(args.output, "performance-results.xlsx")
    write_performance_excel(results, excel_path)

    # 原始数据
    raw_path = os.path.join(args.output, "raw_data.json")
    with open(raw_path, "w", encoding="utf-8") as f:
        json.dump({
            "semester": target_semester,
            "reviewees": reviewees,
            "review_datas": review_datas,
            "metric_details": metric_details,
            "option_map": option_map,
        }, f, ensure_ascii=False, indent=2)
    log(f"原始数据已写入: {raw_path}")

    # 摘要
    summary = {
        "semester_id": semester_id,
        "semester_name": semester_name_cn,
        "total_reviewees": len(reviewees),
        "with_grade": grade_count,
        "without_grade": len(results) - grade_count,
        "output_files": {
            "performance_results": excel_path,
            "raw_data": raw_path,
        },
        "fetch_time": datetime.now().isoformat(),
        "notes": [
            "name 和 department 字段为空，需通过通讯录 API 补充",
            "calibration（校准）环节数据飞书绩效 API 不提供",
            "如绩效等级显示为 option_id，请检查应用是否有获取评估项配置的权限",
        ],
    }
    summary_path = os.path.join(args.output, "fetch_summary.json")
    with open(summary_path, "w", encoding="utf-8") as f:
        json.dump(summary, f, ensure_ascii=False, indent=2)
    log(f"摘要已写入: {summary_path}")

    log("=== 数据获取完成 ===")
    print(f"\n输出目录: {args.output}")
    print(f"  - performance-results.xlsx: 绩效结果明细（可直接用于 calc_metrics.py）")
    print(f"  - raw_data.json: 原始 API 返回数据")
    print(f"  - fetch_summary.json: 数据获取摘要")


if __name__ == "__main__":
    main()
