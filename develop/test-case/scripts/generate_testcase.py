#!/usr/bin/env python3
"""test-case skill 辅助脚本：将结构化测试用例生成为 testcase.xlsx。

用法：
  # 1) 从 JSON 文件生成
  python generate_testcase.py --input testcases.json --output docs/testcase.xlsx

  # 2) 直接传入 JSON 字符串
  python generate_testcase.py --json '<json字符串>' --output docs/testcase.xlsx

  # 3) 生成模板 JSON（写入 testcase_template.json）
  python generate_testcase.py --template

依赖：pip install openpyxl
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Set

try:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.worksheet import Worksheet
except ImportError:  # pragma: no cover
    print("[test-case] 缺少 openpyxl，请先安装：pip install openpyxl", file=sys.stderr)
    sys.exit(2)

# ---------------------------------------------------------------------------
# 各测试类型的默认列定义（与 SKILL.md 规范保持一致）
# ---------------------------------------------------------------------------
DEFAULT_COLUMNS: Dict[str, List[str]] = {
    "functional": [
        "用例编号", "测试模块", "测试子模块", "用例标题", "前置条件",
        "测试数据", "测试步骤", "预期结果", "优先级", "测试类型", "关联需求",
    ],
    "performance": [
        "用例编号", "测试场景", "性能指标", "负载配置", "监控指标",
        "通过标准", "测试数据", "优先级", "关联需求",
    ],
    "security": [
        "用例编号", "测试场景", "安全风险类型", "测试方法",
        "测试数据", "预期结果", "优先级", "关联需求",
    ],
    "api": [
        "用例编号", "API接口", "请求方法", "请求参数", "请求Body",
        "预期状态码", "预期响应", "验证点", "优先级", "关联需求",
    ],
    "database": [
        "用例编号", "测试场景", "涉及的数据库对象", "测试SQL/操作",
        "预期结果", "验证点", "优先级", "关联需求",
    ],
    "integration": [
        "用例编号", "测试场景", "涉及系统/服务", "测试步骤",
        "预期结果", "优先级", "关联需求",
    ],
    "compatibility": [
        "用例编号", "测试场景", "兼容性维度", "测试方法",
        "测试数据", "预期结果", "优先级", "关联需求",
    ],
    "usability": [
        "用例编号", "测试场景", "易用性维度", "测试方法",
        "测试数据", "预期结果", "优先级", "关联需求",
    ],
    "statistics": [
        "测试类型", "用例总数", "P0", "P1", "P2", "P3", "覆盖需求数",
    ],
}

SHEET_TYPE_TO_NAME: Dict[str, str] = {
    "functional": "功能测试",
    "performance": "性能测试",
    "security": "安全测试",
    "api": "API测试",
    "database": "数据库测试",
    "integration": "集成测试",
    "compatibility": "兼容性测试",
    "usability": "易用性测试",
    "statistics": "测试统计",
}

# 测试类型 sheet 顺序
SHEET_ORDER = [
    "functional", "performance", "security",
    "api", "database", "integration",
    "compatibility", "usability", "statistics",
]

# 优先级配色
PRIORITY_FILL: Dict[str, str] = {
    "P0": "FFC7CE",  # 红
    "P1": "FFD8B1",  # 橙
    "P2": "FFF2CC",  # 黄
    "P3": "E2EFDA",  # 绿
}

HEADER_FILL = "4472C4"
HEADER_FONT = "FFFFFF"
THIN_BORDER = Side(style="thin", color="B0B0B0")


# ---------------------------------------------------------------------------
# 样式辅助
# ---------------------------------------------------------------------------
def _apply_header(ws: Worksheet, ncols: int) -> None:
    fill = PatternFill(start_color=HEADER_FILL, end_color=HEADER_FILL, fill_type="solid")
    font = Font(bold=True, color=HEADER_FONT, size=11)
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    border = Border(left=THIN_BORDER, right=THIN_BORDER, top=THIN_BORDER, bottom=THIN_BORDER)
    for col in range(1, ncols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = fill
        cell.font = font
        cell.alignment = align
        cell.border = border
    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"


def _apply_cell(cell: Any, value: Any, priority: bool = False) -> None:
    cell.border = Border(left=THIN_BORDER, right=THIN_BORDER, top=THIN_BORDER, bottom=THIN_BORDER)
    cell.alignment = Alignment(vertical="top", wrap_text=True)
    if priority:
        text = str(value or "").strip()
        fill_color = PRIORITY_FILL.get(text)
        if fill_color:
            cell.fill = PatternFill(start_color=fill_color, end_color=fill_color, fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="top")
            cell.font = Font(bold=True)


def _auto_width(ws: Worksheet, columns: List[str]) -> None:
    # 每列取最大内容宽度（中文按 2 个字符计），并限制范围
    for idx, name in enumerate(columns, start=1):
        max_len = len(name) * 2
        for row in ws.iter_rows(min_col=idx, max_col=idx, min_row=2):
            for cell in row:
                val = "" if cell.value is None else str(cell.value)
                # 按显示行计算宽度，取最长一行
                lines = val.split("\n")
                line_len = max((sum(2 if ord(ch) > 127 else 1 for ch in line) for line in lines), default=0)
                max_len = max(max_len, line_len)
        ws.column_dimensions[get_column_letter(idx)].width = min(max(max_len + 2, 10), 60)


def _normalize_sheet(raw: Dict[str, Any], index: int) -> Dict[str, Any]:
    """将 JSON 中的一个 sheet 归一化为 {name, columns, rows}。"""
    sheet_type = str(raw.get("type", "")).strip()
    name = raw.get("name") or SHEET_TYPE_TO_NAME.get(sheet_type) or f"Sheet{index}"
    columns = raw.get("columns") or DEFAULT_COLUMNS.get(sheet_type)
    if not columns:
        # 未识别类型且未提供列时，从 rows 推断
        if raw.get("rows"):
            columns = [f"列{i + 1}" for i in range(len(raw["rows"][0]))]
        else:
            columns = []
    rows = raw.get("rows", [])
    return {"name": str(name), "columns": [str(c) for c in columns], "rows": rows}


REQ_PATTERN = re.compile(r"[A-Za-z][A-Za-z0-9]{0,9}\s*-\s*\d+")


def _extract_req_ids(value: Any) -> Set[str]:
    """从「关联需求」字段提取去重后的需求编号（如 FR-001, NFR-001）。"""
    if value is None:
        return set()
    text = str(value).strip()
    if not text:
        return set()
    ids = {m.group(0).replace(" ", "").upper() for m in REQ_PATTERN.finditer(text)}
    if ids:
        return ids
    # 回退：按常见分隔符拆分
    parts = re.split(r"[,，;；、\s]+", text)
    return {p.strip() for p in parts if p.strip()}


def _format_req_count(ids: Set[str]) -> str:
    """将需求编号集合格式化为「数量（编号1, 编号2, ...）」。"""
    if not ids:
        return "0"
    sorted_ids = sorted(ids)
    return f"{len(sorted_ids)}（{', '.join(sorted_ids)}）"


def _build_statistics(sheets: List[Dict[str, Any]]) -> List[List[Any]]:
    """根据各测试 sheet 自动统计优先级分布与覆盖需求数（含编号清单）。"""
    stats: List[List[Any]] = []
    total = 0
    totals_by_priority: Dict[str, int] = {}
    all_req_ids: Set[str] = set()
    for sheet in sheets:
        priority_idx = None
        req_idx = None
        for i, col in enumerate(sheet["columns"]):
            if col == "优先级":
                priority_idx = i
            elif col == "关联需求":
                req_idx = i
        rows = sheet["rows"]
        counts: Dict[str, int] = {}
        sheet_req_ids: Set[str] = set()
        for row in rows:
            if priority_idx is not None and priority_idx < len(row):
                p = str(row[priority_idx] or "").strip().upper()
                counts[p] = counts.get(p, 0) + 1
                totals_by_priority[p] = totals_by_priority.get(p, 0) + 1
            if req_idx is not None and req_idx < len(row):
                sheet_req_ids |= _extract_req_ids(row[req_idx])
        all_req_ids |= sheet_req_ids
        stats.append([
            sheet["name"], len(rows),
            counts.get("P0", 0), counts.get("P1", 0),
            counts.get("P2", 0), counts.get("P3", 0),
            _format_req_count(sheet_req_ids),
        ])
        total += len(rows)
    stats.append([
        "合计", total,
        totals_by_priority.get("P0", 0), totals_by_priority.get("P1", 0),
        totals_by_priority.get("P2", 0), totals_by_priority.get("P3", 0),
        _format_req_count(all_req_ids),
    ])
    return stats


def _write_sheet(ws: Worksheet, name: str, columns: List[str], rows: List[List[Any]]) -> None:
    ws.title = name
    for col, value in enumerate(columns, start=1):
        ws.cell(row=1, column=col, value=value)
    _apply_header(ws, len(columns))

    priority_idx = None
    for i, col in enumerate(columns):
        if col == "优先级":
            priority_idx = i
            break

    for r, row in enumerate(rows, start=2):
        for c in range(len(columns)):
            value = row[c] if c < len(row) else ""
            cell = ws.cell(row=r, column=c + 1, value=value)
            _apply_cell(cell, value, priority=(priority_idx is not None and c == priority_idx))
    _auto_width(ws, columns)


def generate(data: Dict[str, Any], output_path: str) -> Path:
    """根据 JSON 数据生成 xlsx 文件，返回输出路径。"""
    wb = Workbook()
    default_sheet = wb.active
    wb.remove(default_sheet)

    raw_sheets = data.get("sheets", [])
    normalized = [_normalize_sheet(s, i) for i, s in enumerate(raw_sheets, start=1)]

    # 标题/元信息写入首个 sheet 顶部之外的方式：在第一个 sheet 前插入一个"概览"
    title = data.get("title") or "测试用例"
    meta_sheet = wb.create_sheet("概览")
    meta_sheet["A1"] = "项目/功能"
    meta_sheet["B1"] = title
    meta_sheet["A2"] = "生成时间"
    meta_sheet["B2"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    context = data.get("context") or data.get("application_context") or ""
    if context:
        meta_sheet["A3"] = "背景说明"
        meta_sheet["B3"] = context
    meta_sheet["A1"].font = Font(bold=True)
    meta_sheet["A2"].font = Font(bold=True)
    meta_sheet["A3"].font = Font(bold=True)
    meta_sheet.column_dimensions["A"].width = 14
    meta_sheet.column_dimensions["B"].width = 80
    meta_sheet["B3"].alignment = Alignment(vertical="top", wrap_text=True)

    # 为每个归一化 sheet 关联原始 type（用于排序）
    typed: List[Dict[str, Any]] = []
    for s, raw in zip(normalized, raw_sheets):
        s = dict(s)
        s["_type"] = raw.get("type") if isinstance(raw, dict) else ""
        typed.append(s)

    # 按标准顺序写入各类型 sheet；未知类型追加在末尾
    ordered_sheets: List[Dict[str, Any]] = []
    seen_names: set = set()
    for sheet_type in SHEET_ORDER:
        for s in typed:
            if s["_type"] == sheet_type and s["name"] not in seen_names:
                ordered_sheets.append(s)
                seen_names.add(s["name"])
    for s in typed:
        if s["name"] not in seen_names:
            ordered_sheets.append(s)
            seen_names.add(s["name"])

    test_sheets = [s for s in ordered_sheets if s["name"] not in ("测试统计", "统计")]
    has_statistics = any(
        isinstance(r, dict) and (r.get("type") == "statistics" or r.get("name") in ("测试统计", "统计"))
        for r in raw_sheets
    )

    for s in ordered_sheets:
        if s["name"] in ("测试统计", "统计"):
            continue  # 统计 sheet 最后统一处理
        _write_sheet(wb.create_sheet(), s["name"], s["columns"], s["rows"])

    # 统计 sheet
    if has_statistics:
        for s in ordered_sheets:
            if s["name"] in ("测试统计", "统计"):
                _write_sheet(wb.create_sheet(), "测试统计", s["columns"], s["rows"])
                break
    else:
        stats_rows = _build_statistics(test_sheets)
        _write_sheet(wb.create_sheet(), "测试统计", DEFAULT_COLUMNS["statistics"], stats_rows)

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out


# ---------------------------------------------------------------------------
# 模板
# ---------------------------------------------------------------------------
TEMPLATE = {
    "title": "测试用例 - 示例功能",
    "context": "填写项目背景、业务场景、系统架构等说明",
    "sheets": [
        {
            "type": "functional",
            "name": "功能测试",
            "rows": [
                ["TC-FUNC-0001", "登录模块", "账号登录", "验证正确账号密码登录成功",
                 "已注册用户且系统正常", "用户名:admin / 密码:Admin@123",
                 "1. 打开登录页\n2. 输入正确账号密码\n3. 点击登录",
                 "登录成功并跳转首页", "P0", "功能测试", "FR-001"],
            ],
        },
        {
            "type": "performance",
            "name": "性能测试",
            "rows": [
                ["TC-PERF-0001", "登录接口并发", "响应时间", "500并发/持续5分钟",
                 "CPU、内存、平均响应时间、95分位", "P95 < 500ms，错误率 < 0.1%",
                 "压测工具脚本", "P1", "NFR-001"],
            ],
        },
        {
            "type": "security",
            "name": "安全测试",
            "rows": [
                ["TC-SEC-0001", "登录接口SQL注入", "注入攻击", "对用户名参数注入 payload",
                 "' or '1'='1", "系统拒绝并返回通用错误，无数据泄露", "P0", "SEC-001"],
            ],
        },
        {
            "type": "api",
            "name": "API测试",
            "rows": [
                ["TC-API-0001", "POST /api/login", "POST",
                 "username,password", '{"username":"admin","password":"Admin@123"}',
                 "200", "返回 token 与用户信息", "token 非空且格式正确", "P0", "FR-001"],
            ],
        },
    ],
}


def _dump_template(path: Path) -> Path:
    path.write_text(json.dumps(TEMPLATE, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(description="生成 testcase.xlsx 测试用例文件")
    parser.add_argument("--input", "-i", help="输入 JSON 文件路径")
    parser.add_argument("--json", help="直接传入 JSON 字符串")
    parser.add_argument("--output", "-o", default="docs/testcase.xlsx", help="输出 xlsx 路径（默认 docs/testcase.xlsx）")
    parser.add_argument("--template", action="store_true", help="生成模板 JSON 文件")
    args = parser.parse_args(argv)

    if args.template:
        p = _dump_template(Path("testcase_template.json"))
        print(f"[test-case] 模板已生成：{p}")
        return 0

    if args.input:
        data = json.loads(Path(args.input).read_text(encoding="utf-8"))
    elif args.json:
        data = json.loads(args.json)
    else:
        print("[test-case] 需要 --input 或 --json 或 --template", file=sys.stderr)
        return 1

    out = generate(data, args.output)
    print(f"[test-case] 测试用例已生成：{out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
