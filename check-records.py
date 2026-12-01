#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
研发部体系文件（记录文件）齐全性核查

一个入口文件，六个可独立测试的职责函数：
  load_checklist   清单 XLSX -> 程序/作业/记录索引
  resolve_targets  查询范围 + 清单索引 -> 明确对象编号
  scan_disk        实盘根目录 -> 文件/目录索引
  validate_scope   清单索引 + 实盘索引 -> 通过 / 阻断原因
  compare          清单 + 实盘 + 查询范围 -> 问题列表与计数
  write_report     同一份比对结果 -> 标色 XLSX + Markdown + JSON

函数速查（每个函数均有 docstring 说明「作用 / 输入 / 输出」）：
  通用工具：cell_text、normalize_code、parse_canonical_code、extract_code_info、
            normalize_name、is_body_file、ignored_reason、to_posix、join_rel、
            is_under_relative_path、format_timestamp、format_display_date、
            make_issue_id、sort_by_row_key、sort_targets_key、md_cell、anomaly_kind_label
  1 读清单：load_checklist（内部 push_warning）
  2 定范围：make_program_target、make_job_target、target_key、split_query_terms、
            clean_query_term、type_hint_from_term、candidate_summary、_sorted_targets、
            resolve_targets（内部 add_target、fail_ambiguous）
  3 扫磁盘：scan_disk（内部 read_dir、scan_program_folder、walk）
  4 校验口径：validate_scope（内部 add_check）
  5 定差异：empty_target_result、_add_anomaly、_make_path_list、_make_program_label、
            _make_job_label、compare（内部 add_row_mark、job_label_for_code、job_for_file、
            evaluate_record、evaluate_body、classify_extra、update_target_status）
  6 出报告：_make_fill、_set_cell_fill、_set_cell_font、_set_cell_align、_set_cell_border、
            _apply_row_marks、_merge_and_set、_fill_row、_append_report_section、
            _build_markdown、_resolve_output_paths、write_report
  命令行：_usage、_print_resolve_failure、_print_passed_validation、_print_short_summary、main
"""

from __future__ import annotations

import datetime as _dt
import json
import os
import re
import sys
import unicodedata
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

# ----------------------------------------------------------------------------
# 配置
# ----------------------------------------------------------------------------

DEFAULT_XLSX = os.path.join(
    os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
    "assets", "体系文件结构-2026-11-20更新.xlsx",
)

# 底表约定：工作表名、表头行、数据起始行、要读的列（B～Q）、标色与正文后缀、忽略文件规则。
# 改底表结构时只需要改这里；anomaly kind 仅用于标签文案，不参与判定。
CONFIG = {
    # 技术输入保护，不是业务编号位数规则；各编号入口采用同一限制。
    "max_code_number_digits": 128,
    "sheet_name": "研发部",
    "header_row": 4,
    "data_start_row": 5,
    "columns": ["B","C","D","E","F","G","H","I","J","K","L","M","N","O","P","Q"],
    "colors": {
        "red": "FFFFC7CE", "yellow": "FFFFEB9C", "blue": "FFBDD7EE",
        "title": "FF1F4E79", "header": "FF2F75B5", "label": "FFD9E1F2",
        "border": "FFB2B2B2",
    },
    "body_extensions": re.compile(r"\.(docx?|pdf)$", re.IGNORECASE),
    "ignore_file": [
        ("Office 临时锁文件", re.compile(r"^~\$")),
        ("系统缩略图缓存", re.compile(r"^Thumbs\.db$", re.IGNORECASE)),
        ("系统配置缓存", re.compile(r"^desktop\.ini$", re.IGNORECASE)),
        ("备份文件", re.compile(r"\.bak(?:\.|$)", re.IGNORECASE)),
    ],
}

ANOMALY_KIND_LABELS = {
    "program_doc_missing": "程序正文缺失",
    "job_doc_missing": "作业正文缺失",
    "program_doc_duplicate": "程序正文重复",
    "job_doc_duplicate": "作业正文重复",
    "program_doc_misplaced": "程序正文位置异常",
    "job_doc_misplaced": "作业正文位置异常",
    "record_duplicate": "记录重复",
    "record_misplaced": "记录位置异常",
    "job_folder_missing": "作业目录缺失",
    "job_folder_duplicate": "作业目录重复",
    "program_folder_missing": "程序目录缺失",
    "program_folder_duplicate": "程序目录重复",
    "program_not_in_checklist": "未登记程序",
    "job_not_in_checklist": "未登记作业",
    "unregistered_job_dir": "未登记作业目录",
}

# ============================================================================
# 通用工具
# ============================================================================

def cell_text(cell):
    """作用：把单元格的值安全地转成去空白文本，供后续解析。

    输入：cell —— openpyxl 单元格对象，可为 None。
    输出：str —— None → ""；数字/布尔 → str(v)；datetime → ISO 字符串；其余 → str(v)，均去首尾空白。
    """
    if cell is None: return ""
    v = cell.value
    if v is None: return ""
    if isinstance(v, str): return v.strip()
    if isinstance(v, (int, float, bool)): return str(v).strip()
    if isinstance(v, _dt.datetime): return v.isoformat()
    return str(v).strip()

def _normalize_code_text(value):
    """共享字符归一化：保留名称和空格，只统一全角字符与横线。"""
    text = unicodedata.normalize("NFKC", str(value or ""))
    return re.sub(r"[‐‑‒–—－]", "-", text)


def normalize_code(value):
    """作用：把编号统一到一种规范写法，避免全角/空格/破折号差异导致比对失败。

    输入：value —— 任意来源的编号文本（单元格、文件名、查询串）。
    输出：str —— NFKC 归一化 → 转大写 → 去掉 &／＆／空白／《》 → 统一破折号为 "-"；
                   能匹配 Q-MH-B-RD数字(-C数字)(-D数字) 时去前导 0，不截断四位及以上编号，
                   匹配不上则返回清洗后的原文。
    """
    if value is None: return ""
    text = _normalize_code_text(value).upper()
    text = text.replace("&","").replace("＆","")
    text = re.sub(r"[\s\u00A0]+", "", text)
    text = text.replace("《","").replace("》","")
    m = re.fullmatch(r"Q-MH-B-RD(\d+)(?:-C(\d+))?(?:-D(\d+))?", text)
    if not m: return text
    if any(len(group)>CONFIG["max_code_number_digits"] for group in m.groups() if group):
        return text
    try:
        r = f"Q-MH-B-RD{int(m.group(1))}"
        if m.group(2) is not None: r += f"-C{int(m.group(2))}"
        if m.group(3) is not None: r += f"-D{int(m.group(3))}"
    except ValueError:
        # 极长数字保持原文，由 parse_canonical_code 安全拒绝，不能截断。
        return text
    return r

def parse_canonical_code(value):
    """作用：把编号解析成结构化字段，并据此判定它是程序／作业／记录。

    输入：value —— 任意编号文本（内部先经 normalize_code 归一）。
    输出：dict | None —— 成功时含：
            canonical 规范编号、kind（"program"|"job"|"record"）、
            programNumber/programCode、jobNumber/jobCode、recordNumber/recordCode；
            （带 -D 即 record，带 -C 即 job，否则 program）。
            格式不符合规范编号时返回 None。
    """
    canonical = normalize_code(value)
    m = re.match(r"^Q-MH-B-RD(\d+)(?:-(C)(\d+))?(?:-(D)(\d+))?$", canonical)
    if not m: return None
    if any(len(m.group(group))>CONFIG["max_code_number_digits"] for group in (1,3,5) if m.group(group) is not None):
        return None
    try:
        pn = int(m.group(1))
        jn = int(m.group(3)) if m.group(3) is not None else None
        rn = int(m.group(5)) if m.group(5) is not None else None
    except ValueError:
        return None
    kind = "record" if rn is not None else ("job" if jn is not None else "program")
    return {
        "canonical": canonical, "kind": kind, "programNumber": pn,
        "programCode": f"Q-MH-B-RD{pn}",
        "jobNumber": jn,
        "jobCode": f"Q-MH-B-RD{pn}-C{jn}" if jn is not None else None,
        "recordNumber": rn,
        "recordCode": canonical if rn is not None else None,
    }

def extract_code_info(value):
    """作用：从自由文本（多为文件名/文件夹名）中抽取编号信息。

    输入：value —— 文件名或目录名，如 "Q-MH-B-RD3-C2-D5 首件检验记录.docx"。
    输出：dict | None —— parse_canonical_code 的结果，额外加 rawCode（原文中抽到的编号串）；
            文本内找不到编号时返回 None。
    """
    if value is None: return None
    text = _normalize_code_text(value)
    # 不能从 RD1000 截取 RD100，也不能从 RD3-C / RD3-C1X 回退成上级编号。
    m = re.search(
        r"(?<![A-Z\d])Q-MH-B\s*-\s*R\s*[&＆]?\s*D\s*\d+"
        r"(?:\s*-\s*C\s*\d+)?(?:\s*-\s*D\s*\d+)?"
        r"(?![A-Z\d]|\s*-\s*[CD])",
        text, re.IGNORECASE,
    )
    if not m: return None
    raw = re.sub(r"\s+", "", m.group(0))
    parsed = parse_canonical_code(raw)
    if not parsed: return None
    return {**parsed, "rawCode": raw}

def normalize_name(value):
    """作用：名称归一化，用于「按名称查」的精确/包含匹配。

    输入：value —— 名称文本（可为 None）。
    输出：str —— NFKC → 去掉引号/书名号/括号/常见标点/空白 → 转大写。
    """
    text = unicodedata.normalize("NFKC", str(value or ""))
    text = re.sub(r"[《》〈〉“”‘’\"'`]", "", text)
    text = re.sub(r"[（）()、,，。.;；:：\-_/\\&＆·]", "", text)
    text = re.sub(r"\s+", "", text)
    return text.upper()

def is_body_file(name):
    """作用：判断一个文件名是否为文件正文（.doc/.docx/.pdf）。

    输入：name —— 文件名（str）。
    输出：bool —— 命中 CONFIG["body_extensions"] 为 True。
    """
    return bool(CONFIG["body_extensions"].search(str(name or "")))

def ignored_reason(name):
    """作用：判断文件是否属于可忽略的噪声文件（Office 锁文件、缩略图、desktop.ini、.bak）。

    输入：name —— 文件名（str）。
    输出：str | None —— 命中时返回忽略原因文本（如 "Office 临时锁文件"），未命中返回 None。
    """
    for reason, pattern in CONFIG["ignore_file"]:
        if pattern.search(name): return reason
    return None

def to_posix(value):
    """作用：把路径分隔符统一成 "/"，保证报告里的相对路径跨平台一致。

    输入：value —— 路径或路径片段（可为 None）。
    输出：str —— 反斜杠替换为正斜杠后的字符串。
    """
    return str(value or "").replace("\\", "/")

def join_rel(*parts):
    """作用：拼接相对路径片段（自动忽略空片段、统一分隔符）。

    输入：*parts —— 若干路径片段。
    输出：str —— 用 "/" 连接的相对路径。
    """
    pp = [to_posix(p) for p in parts if p]
    return "/".join(pp)

def is_under_relative_path(file_rel, dir_rel):
    """作用：判断文件相对路径是否位于某个目录之下（含目录本身）。

    输入：file_rel —— 文件相对路径；dir_rel —— 目录相对路径。
    输出：bool —— 相等或以 "dir/" 开头为 True。
    """
    f = to_posix(file_rel)
    d = to_posix(dir_rel).rstrip("/")
    return f == d or f.startswith(d + "/")

def format_timestamp(dt=None):
    """作用：生成文件名用的时间戳。

    输入：dt —— datetime，缺省取当前时间。
    输出：str —— "YYYYmmdd-HHMMSS"。
    """
    if dt is None: dt = _dt.datetime.now()
    return dt.strftime("%Y%m%d-%H%M%S")

def format_display_date(value=None):
    """作用：把时间格式化为报告里展示的样式。

    输入：value —— ISO 字符串或 datetime，可为空。
    输出：str —— "YYYY/MM/DD HH:MM:SS"；空值返回 ""；无法解析时原样返回。
    """
    if not value: return ""
    if isinstance(value, str):
        try: value = _dt.datetime.fromisoformat(value)
        except Exception: return str(value)
    if isinstance(value, _dt.datetime):
        return value.strftime("%Y/%m/%d %H:%M:%S")
    return str(value)

def make_issue_id(prefix, index):
    """作用：生成连续编号（如 M001），用于标记项编号。

    输入：prefix —— 前缀；index —— 序号（从 1 开始）。
    输出：str —— f"{prefix}{index:03d}"。
    """
    return f"{prefix}{index:03d}"

def sort_by_row_key(x):
    """作用：排序 key —— 按清单行号升序（无行号的按 0 处理）。

    输入：x —— 含 "row" 的 dict。
    输出：int —— 排序用行号。
    """
    return x.get("row") or 0

def sort_targets_key(t):
    """作用：排序 key —— 按「程序序号 → 作业序号 → 编号」对查询对象排序。

    输入：t —— 查询对象 dict（含 programNumber/jobNumber/canonicalCode）。
    输出：tuple —— 可直接交给 sorted() 的排序键。
    """
    return (t.get("programNumber") or 0, t.get("jobNumber") if t.get("jobNumber") is not None else -1, t.get("canonicalCode") or t.get("code",""))

def md_cell(value):
    """作用：转义 Markdown 表格单元格内容，避免换行和竖线破坏表格。

    输入：value —— 任意值（None 视为空）。
    输出：str —— 换行转 <br>、"|" 转 "\\|"。
    """
    return str(value if value is not None else "").replace("\r\n","<br>").replace("\n","<br>").replace("|","\\|")

def anomaly_kind_label(kind):
    """作用：把异常类型代码翻译成中文标签。

    输入：kind —— 异常类型代码，如 "record_duplicate"。
    输出：str —— 中文标签（查 ANOMALY_KIND_LABELS），查不到时返回代码本身或 "异常"。
    """
    return ANOMALY_KIND_LABELS.get(kind, str(kind or "异常"))

# ============================================================================
# 1. load_checklist
# ============================================================================

def load_checklist(xlsx_path, options=None):
    """作用：读取「研发部」工作表 B～Q 列，建立程序/作业/记录三层索引。

    输入：xlsx_path —— 清单 xlsx 路径。
          options —— dict，可含 "sheetName"（默认 CONFIG["sheet_name"]）。
    输出：dict —— 清单快照：
          programs/jobs/records（平铺列表，每条带 row、rawCode、code、名称、版本等）；
          programByCode/jobByCode/recordByCode（按规范编号索引）；
          programByName/jobByName/recordByName（按归一化名称索引，value 为列表）；
          warnings（error/warning 级结构问题）、header（表头快照）、
          counts（三层数量）、sourcePath/sheetName/lastDataRow 等元信息。
          文件不存在抛 FileNotFoundError，工作表不存在抛 ValueError。
    """
    options = options or {}
    absolute_path = os.path.abspath(xlsx_path)
    if not os.path.isfile(absolute_path):
        raise FileNotFoundError(f"清单文件不存在：{absolute_path}")

    sheet_name = options.get("sheetName", CONFIG["sheet_name"])
    workbook = openpyxl.load_workbook(absolute_path, read_only=False, data_only=True)
    if sheet_name not in workbook.sheetnames:
        raise ValueError(f"清单中未找到「{sheet_name}」工作表：{absolute_path}")
    ws = workbook[sheet_name]

    warnings_list = []
    programs, jobs, records = [], [], []
    program_by_code, job_by_code, record_by_code = {}, {}, {}

    def push_warning(severity, wtype, message, **extra):
        """作用：向清单 warnings 列表追加一条结构问题。

        输入：severity —— "error"/"warning"；wtype —— 问题类型代码（如 invalid_job_code）；
              message —— 中文描述；**extra —— 附加字段（如 row、code）。
        输出：None —— 直接追加到 warnings_list。
        """
        w = {"severity": severity, "type": wtype, "message": message}
        w.update(extra)
        warnings_list.append(w)

    header = {}
    for cl in CONFIG["columns"]:
        header[cl] = cell_text(ws[f"{cl}{CONFIG['header_row']}"])
    if not header.get("E") and not header.get("F"):
        push_warning("warning", "header", f"第 {CONFIG['header_row']} 行未读到预期的程序文件表头，请核对底表版本。")

    for row in range(CONFIG["data_start_row"], ws.max_row + 1):
        values = {cl: cell_text(ws[f"{cl}{row}"]) for cl in CONFIG["columns"]}

        pc_raw = values.get("F", "")
        pn = values.get("E", "")
        if pc_raw:
            parsed = parse_canonical_code(pc_raw)
            if not parsed or parsed["kind"] != "program":
                push_warning("error", "invalid_program_code", f"第 {row} 行 F 列程序文件编号无法识别：{pc_raw}", row=row)
            elif parsed["canonical"] in program_by_code:
                push_warning("error", "duplicate_program_code", f"程序文件编号重复：{pc_raw}（第 {row} 行）", row=row, code=pc_raw)
            else:
                program = {
                    "type":"program","row":row,"rawCode":pc_raw,"code":parsed["canonical"],
                    "programNumber":parsed["programNumber"],"name":pn,
                    "processCode":values.get("B",""),"processName":values.get("C",""),
                    "dept":values.get("G",""),"version":values.get("H",""),
                    "directRecordCodes":[],"jobCodes":[],
                }
                programs.append(program)
                program_by_code[program["code"]] = program

        jc_raw = values.get("K", "")
        jn = values.get("J", "")
        if jc_raw:
            parsed = parse_canonical_code(jc_raw)
            if not parsed or parsed["kind"] != "job":
                push_warning("error", "invalid_job_code", f"第 {row} 行 K 列作业文件编号无法识别：{jc_raw}", row=row)
            elif parsed["canonical"] in job_by_code:
                push_warning("error", "duplicate_job_code", f"作业文件编号重复：{jc_raw}（第 {row} 行）", row=row, code=jc_raw)
            else:
                job = {
                    "type":"job","row":row,"rawCode":jc_raw,"code":parsed["canonical"],
                    "programNumber":parsed["programNumber"],"programCode":parsed["programCode"],
                    "jobNumber":parsed["jobNumber"],"name":jn,
                    "dept":values.get("L",""),"version":values.get("M",""),"recordCodes":[],
                }
                jobs.append(job)
                job_by_code[job["code"]] = job

        rc_raw = values.get("P", "")
        rn = values.get("O", "")
        if rc_raw:
            parsed = parse_canonical_code(rc_raw)
            if not parsed or parsed["kind"] != "record":
                push_warning("error", "invalid_record_code", f"第 {row} 行 P 列记录编号无法识别：{rc_raw}", row=row)
            elif parsed["canonical"] in record_by_code:
                push_warning("error", "duplicate_record_code", f"记录编号重复：{rc_raw}（第 {row} 行）", row=row, code=rc_raw)
            else:
                owner_type = "job" if parsed["jobCode"] else "program"
                record = {
                    "type":"record","row":row,"rawCode":rc_raw,"code":parsed["canonical"],
                    "programNumber":parsed["programNumber"],"programCode":parsed["programCode"],
                    "jobCode":parsed["jobCode"],"ownerType":owner_type,
                    "ownerCode":parsed["jobCode"] or parsed["programCode"],
                    "name":rn,"version":values.get("Q",""),
                }
                records.append(record)
                record_by_code[record["code"]] = record

    # 关联层级
    for job in jobs:
        prog = program_by_code.get(job["programCode"])
        if not prog:
            push_warning("error","orphan_job",f"作业文件 {job['rawCode']}（第 {job['row']} 行）找不到所属程序文件 {job['programCode']}。",row=job["row"],code=job["rawCode"])
            job["programName"] = ""
            continue
        job["programName"] = prog["name"]
        prog["jobCodes"].append(job["code"])

    for record in records:
        if record["ownerType"] == "job":
            job = job_by_code.get(record["jobCode"])
            if not job:
                push_warning("error","orphan_record_job",f"记录 {record['rawCode']}（第 {record['row']} 行）找不到所属作业文件 {record['jobCode']}。",row=record["row"],code=record["rawCode"])
            else:
                record["jobName"] = job["name"]
                job["recordCodes"].append(record["code"])
            prog = program_by_code.get(record["programCode"])
            if not prog:
                push_warning("error","orphan_record_program",f"记录 {record['rawCode']}（第 {record['row']} 行）找不到所属程序文件 {record['programCode']}。",row=record["row"],code=record["rawCode"])
            else:
                record["programName"] = prog["name"]
        else:
            prog = program_by_code.get(record["programCode"])
            if not prog:
                push_warning("error","orphan_record_program",f"记录 {record['rawCode']}（第 {record['row']} 行）找不到所属程序文件 {record['programCode']}。",row=record["row"],code=record["rawCode"])
            else:
                record["programName"] = prog["name"]
                prog["directRecordCodes"].append(record["code"])

    # 构建名称查找表（key 为归一化名称，value 为列表，因为名称可能重复）
    program_by_name = {}
    for p in programs:
        program_by_name.setdefault(normalize_name(p["name"]), []).append(p)
    job_by_name = {}
    for j in jobs:
        job_by_name.setdefault(normalize_name(j["name"]), []).append(j)
    record_by_name = {}
    for r in records:
        record_by_name.setdefault(normalize_name(r["name"]), []).append(r)

    all_rows = [CONFIG["header_row"]] + [p["row"] for p in programs] + [j["row"] for j in jobs] + [r["row"] for r in records]
    max_row = max(all_rows) if all_rows else CONFIG["header_row"]

    programs.sort(key=lambda p: p["programNumber"])
    jobs.sort(key=lambda j: (j["programNumber"], j["jobNumber"] if j["jobNumber"] is not None else -1, j["code"]))
    records.sort(key=lambda r: r["row"])

    return {
        "sourcePath": absolute_path, "sheetName": sheet_name,
        "readAt": _dt.datetime.now().isoformat(), "columnsRead": "B～Q",
        "programs": programs, "jobs": jobs, "records": records,
        "programByCode": program_by_code, "jobByCode": job_by_code, "recordByCode": record_by_code,
        "programByName": program_by_name, "jobByName": job_by_name, "recordByName": record_by_name,
        "warnings": warnings_list, "header": header, "lastDataRow": max_row,
        "counts": {"programs": len(programs), "jobs": len(jobs), "records": len(records)},
    }

# ============================================================================
# 2. resolve_targets
# ============================================================================

def make_program_target(program):
    """作用：把清单里的程序文件条目包装成统一的「查询对象 target」。

    输入：program —— checklist["programs"] 中的一条。
    输出：dict —— target：type="program"、code(原始编号)/canonicalCode(规范编号)、
            name/row/programNumber、programCode、jobCode=None、label、source="checklist"。
    """
    return {
        "type":"program","code":program["rawCode"],"canonicalCode":program["code"],
        "name":program["name"],"row":program["row"],"programNumber":program["programNumber"],
        "programCode":program["rawCode"],"programCanonicalCode":program["code"],
        "programName":program["name"],"jobCode":None,"jobCanonicalCode":None,
        "jobName":"","jobNumber":None,
        "label":f"{program['rawCode']} {program['name']}".strip(),"source":"checklist",
    }

def make_job_target(job, checklist):
    """作用：把清单里的作业文件条目包装成统一的 target，并回填所属程序信息。

    输入：job —— checklist["jobs"] 中的一条；checklist —— 清单快照（用于查所属程序）。
    输出：dict —— target：type="job"、code/canonicalCode、name/row、programNumber、
            programCode（所属程序原始编号）、programCanonicalCode、programName、
            jobCode/jobCanonicalCode/jobNumber、label。
    """
    prog = checklist["programByCode"].get(job["programCode"])
    return {
        "type":"job","code":job["rawCode"],"canonicalCode":job["code"],
        "name":job["name"],"row":job["row"],"programNumber":job["programNumber"],
        "programCode":prog["rawCode"] if prog else job["programCode"],
        "programCanonicalCode":job["programCode"],
        "programName":prog["name"] if prog else "",
        "jobCode":job["rawCode"],"jobCanonicalCode":job["code"],
        "jobName":job["name"],"jobNumber":job["jobNumber"],
        "label":f"{job['rawCode']} {job['name']}".strip(),"source":"checklist",
    }

def target_key(t):
    """作用：生成 target 的去重键，用于「同一对象只加一次」。

    输入：t —— target dict。
    输出：str —— f"{type}:{canonicalCode}"。
    """
    return f"{t['type']}:{t['canonicalCode']}"

def split_query_terms(query):
    """作用：把用户查询串拆成多个查询词。

    输入：query —— 字符串或列表（中文逗号/顿号/分号/换行分隔）。
    输出：list[str] —— 拆分后的非空词列表；输入为空返回 []。
    """
    if isinstance(query, list): return [str(i) for i in query]
    raw = str(query or "").strip()
    if not raw: return []
    return [t.strip() for t in re.split(r"[，,、;；\n]+", raw) if t.strip()]

def clean_query_term(term):
    """作用：清洗单个查询词，去掉口语和意图词（"帮我查一下研发部的…是否齐全"）。

    输入：term —— 原始查询词。
    输出：str —— 去掉引号、请/查/核对等动词、"研发部/研发结构科"、
            "齐全/缺失/多余"等意图词后的主体词（可能是空串）。
    """
    text = unicodedata.normalize("NFKC", str(term or "")).strip()
    text = re.sub(r"^[「『'\"]+|[\"」』'\"]?$", "", text)
    text = re.sub(r"^(?:请|麻烦|帮我|帮忙|我要|想)\s*(?:查|检查|核对|查询|排查|统计)(?:一下|下)?\s*", "", text)
    text = re.sub(r"^(?:查|检查|核对|查询|排查|统计)(?:一下|下)?\s*", "", text)
    text = re.sub(r"^(?:研发部|研发结构科)(?:的)?", "", text)
    text = re.sub(r"(?:的)?(?:记录文件?|记录表单?|记录)?(?:是否|有无)?(?:齐全|完整|缺失|多余)(?:性)?(?:检查|查询|情况)?$", "", text)
    text = re.sub(r"的记录(?:文件)?$", "", text)
    return text.strip()

def type_hint_from_term(term):
    """作用：从「XXX程序文件 / XXX作业文件」里抽出类型线索并去掉类型词。

    输入：term —— 查询词。
    输出：tuple (hint, text) —— hint 为 "program"/"job"/None；text 为去掉类型词后的剩余部分。
    """
    text = str(term or "")
    hint = None
    if re.search(r"作业文件|作业指导书", text):
        hint = "job"
        text = re.sub(r"作业文件|作业指导书", "", text)
    elif re.search(r"作业$", text):
        hint = "job"
        text = re.sub(r"作业$", "", text)
    if re.search(r"程序文件", text):
        hint = hint or "program"
        text = re.sub(r"程序文件", "", text)
    elif re.search(r"程序$", text):
        hint = hint or "program"
        text = re.sub(r"程序$", "", text)
    text = re.sub(r"^(?:全部|所有|相关的?|有关的?)\s*", "", text)
    text = re.sub(r"(?:相关|相关的|有关的?|所有|全部)\s*$", "", text).strip()
    return hint, text

def candidate_summary(t):
    """作用：把 target 压缩成报告/提示用的精简候选信息。

    输入：t —— target dict（可为 None）。
    输出：dict —— type/code/name/row/programCode/programName/jobCode/jobName；
            （调用方需自行处理 None）。
    """
    return {
        "type":t["type"],"code":t["code"],"name":t["name"],"row":t["row"],
        "programCode":t["programCode"],"programName":t.get("programName",""),
        "jobCode":t.get("jobCode") or None,"jobName":t.get("jobName") or "",
    }

def _sorted_targets(targets):
    """作用：对 target 列表按程序/作业序号统一排序。

    输入：targets —— target 列表。
    输出：list[dict] —— 排序后的新列表。
    """
    return sorted(targets, key=sort_targets_key)

def resolve_targets(checklist, query, options=None):
    """作用：把用户查询（编号/简称/名称/口语描述）解析为明确的查询对象列表。

    输入：checklist —— load_checklist 的返回。
          query —— 查询串或列表，如 "R&D03"、"R&D03-C02"、"产品设计 程序文件"；
                   空值/"全部程序文件" 视为全部程序文件。
          options —— dict，可含 "allowMultiple"（同名多命中时全部返回而不是报歧义）。
    输出：dict ——
          ok (bool) 是否解析成功；
          reason —— "resolved"|"default_all_programs"|"all_programs"|"all_jobs"|
                    "ambiguous"|"zero"|"record_not_allowed"；
          query/terms（原始查询与拆分后词条）；
          targets（target 列表，后续 compare 的输入）；
          candidates（歧义候选）、unresolved（零命中词条、原因与提示）、
          recordSuggestions（误用记录编号时建议改查的上级对象）。
          记录编号不作为查询入口，会返回建议而非直接查。
    """
    options = options or {}
    raw_query = "、".join(str(q) for q in query) if isinstance(query, list) else str(query or "").strip()
    base = {
        "ok":True,"reason":"resolved","query":raw_query,"terms":[],"targets":[],
        "candidates":[],"unresolved":[],"recordSuggestions":[],"pluralIntent":False,
    }
    all_progs = lambda: [make_program_target(p) for p in checklist["programs"]]
    all_jobs = lambda: [make_job_target(j, checklist) for j in checklist["jobs"]]

    if not raw_query:
        return {**base, "reason":"default_all_programs", "targets":all_progs()}

    compact = unicodedata.normalize("NFKC", raw_query).replace(" ","")
    compact = re.sub(r"研发部|研发结构科", "", compact)
    compact_clean = re.sub(r"研发部|研发结构科", "", clean_query_term(raw_query).replace(" ",""))
    all_texts = [compact, compact_clean]
    if any(t=="" or re.match(r"^(全部|所有|全量)$",t) or re.match(r"^(全部|所有)?程序文件$",t) or re.match(r"^(全部|所有)?程序$",t) for t in all_texts):
        return {**base, "reason":"all_programs", "targets":all_progs()}
    if any(re.match(r"^(全部|所有)?作业文件$",t) or re.match(r"^(全部|所有)?作业$",t) for t in all_texts):
        return {**base, "reason":"all_jobs", "targets":all_jobs()}

    terms = [clean_query_term(t) for t in split_query_terms(query) if clean_query_term(t)]
    base["terms"] = terms
    base["pluralIntent"] = (
        len(terms) > 1
        or bool(re.search(r"[，,、;；\n]", raw_query))
        or bool(re.search(r"全部|所有|全量|相关|各个|多个|批量|分别|同时|以及", raw_query))
    )

    targets, candidates, unresolved, record_suggestions = [], [], [], []

    def add_target(t):
        """作用：把命中对象加入结果，并保证同一对象不重复。

        输入：t —— target dict。
        输出：None —— 直接修改 targets。
        """
        if not any(target_key(i)==target_key(t) for i in targets):
            targets.append(t)

    def fail_ambiguous(term, hits):
        """作用：把歧义命中的多个候选全部写入 candidates（不自动选定）。

        输入：term —— 原查询词；hits —— 命中的 target 列表。
        输出：None —— 直接修改 candidates。
        """
        for h in hits:
            candidates.append({**candidate_summary(h), "term":term, "reason":"ambiguous"})

    for orig in terms:
        hint_type, hint_text = type_hint_from_term(orig)
        term = _normalize_code_text(clean_query_term(hint_text))
        if not term:
            if hint_type == "job":
                for t in all_jobs(): add_target(t)
            elif hint_type == "program" or re.search(r"全部|所有|全量", orig):
                for t in all_progs(): add_target(t)
            else:
                unresolved.append({"term":orig,"reason":"empty","message":"查询条件为空或只有类型词。"})
            continue

        info = extract_code_info(term)
        if info:
            target = None
            if info["kind"] == "program":
                p = checklist["programByCode"].get(info["canonical"])
                if p: target = make_program_target(p)
            elif info["kind"] == "job":
                j = checklist["jobByCode"].get(info["canonical"])
                if j: target = make_job_target(j, checklist)
            else:
                record = checklist["recordByCode"].get(info["canonical"])
                if record and record["jobCode"]:
                    sug = checklist["jobByCode"].get(record["jobCode"])
                elif record:
                    sug = checklist["programByCode"].get(record["programCode"])
                else:
                    sug = checklist["jobByCode"].get(info["jobCode"]) or checklist["programByCode"].get(info["programCode"])
                sug_t = None
                if sug:
                    sug_t = make_job_target(sug, checklist) if sug["type"]=="job" else make_program_target(sug)
                record_suggestions.append({"term":orig,"code":info["rawCode"],"message":"记录文件不作为查询入口，请查询其所属程序文件或作业文件。","suggestion":candidate_summary(sug_t) if sug_t else None})
                continue
            if not target:
                unresolved.append({"term":orig,"code":info["rawCode"],"reason":"zero","message":"编号在清单中不存在。"})
                continue
            if hint_type and target["type"] != hint_type:
                unresolved.append({"term":orig,"code":info["rawCode"],"reason":"type_mismatch","message":f"编号属于{'程序文件' if target['type']=='program' else '作业文件'}，与查询条件中的类型不符。"})
                continue
            add_target(target)
            continue

        record_short = re.match(r"^(?:Q-MH-B[-\s]*)?R[&＆]?D\s*(\d+)(?:\s*-\s*C\s*(\d+))?\s*-\s*D\s*(\d+)$", term, re.IGNORECASE)
        if record_short:
            canonical = normalize_code(f"Q-MH-B-RD{record_short.group(1)}" + (f"-C{record_short.group(2)}" if record_short.group(2) else "") + f"-D{record_short.group(3)}")
            if parse_canonical_code(canonical) is None:
                unresolved.append({"term":orig,"reason":"zero","message":"编号格式无法识别或数字过长。"})
                continue
            record = checklist["recordByCode"].get(canonical)
            if record and record["jobCode"]:
                sug = checklist["jobByCode"].get(record["jobCode"])
            elif record:
                sug = checklist["programByCode"].get(record["programCode"])
            elif record_short.group(2):
                sug = checklist["jobByCode"].get(f"Q-MH-B-RD{int(record_short.group(1))}-C{int(record_short.group(2))}")
            else:
                sug = checklist["programByCode"].get(f"Q-MH-B-RD{int(record_short.group(1))}")
            sug_t = None
            if sug:
                sug_t = make_job_target(sug, checklist) if sug["type"]=="job" else make_program_target(sug)
            record_suggestions.append({"term":orig,"code":term,"message":"记录文件不作为查询入口，请查询其所属程序文件或作业文件。","suggestion":candidate_summary(sug_t) if sug_t else None})
            continue

        short_match = re.match(r"^(?:Q-MH-B[-\s]*)?R[&＆]?D\s*(\d+)(?:\s*-\s*C\s*(\d+))?$", term, re.IGNORECASE)
        if short_match:
            canonical = normalize_code(f"Q-MH-B-RD{short_match.group(1)}" + (f"-C{short_match.group(2)}" if short_match.group(2) else ""))
            p = checklist["programByCode"].get(canonical)
            j = checklist["jobByCode"].get(canonical)
            target = make_program_target(p) if p else (make_job_target(j, checklist) if j else None)
            if not target:
                unresolved.append({"term":orig,"code":term,"reason":"zero","message":"简称编号在清单中不存在。"})
                continue
            if hint_type and target["type"] != hint_type:
                unresolved.append({"term":orig,"code":term,"reason":"type_mismatch","message":f"编号属于{'程序文件' if target['type']=='program' else '作业文件'}，与查询条件中的类型不符。"})
                continue
            add_target(target)
            continue

        c_only = re.match(r"^C\s*(\d+)$", term, re.IGNORECASE)
        if c_only:
            try:
                if len(c_only.group(1))>CONFIG["max_code_number_digits"]:
                    raise ValueError("数字过长")
                jn = int(c_only.group(1))
            except ValueError:
                unresolved.append({"term":orig,"reason":"zero","message":"作业编号数字过长。"})
                continue
            hits = [make_job_target(j, checklist) for j in checklist["jobs"] if j["jobNumber"] == jn]
            if not hits:
                unresolved.append({"term":orig,"code":term,"reason":"zero","message":"作业编号在清单中不存在。"})
            elif len(hits) == 1:
                add_target(hits[0])
            else:
                fail_ambiguous(orig, hits)
            continue

        code_like = bool(re.match(r"^(?:Q-?MH|R[&＆]?D|C\s*\d|D\s*\d)", term, re.IGNORECASE)) or bool(re.search(r"Q-MH-B", term, re.IGNORECASE))
        if code_like:
            unresolved.append({"term":orig,"code":term,"reason":"zero","message":"编号格式无法识别或清单中不存在。"})
            continue

        name_key = normalize_name(term)
        if not name_key:
            unresolved.append({"term":orig,"reason":"empty","message":"名称关键词为空。"})
            continue

        pool = []
        if hint_type != "job": pool.extend(make_program_target(p) for p in checklist["programs"])
        if hint_type != "program": pool.extend(make_job_target(j, checklist) for j in checklist["jobs"])
        hits = [t for t in pool if normalize_name(t["name"]) == name_key]
        if not hits:
            hits = [t for t in pool if name_key in normalize_name(t["name"])]
        if not hits:
            unresolved.append({"term":orig,"reason":"zero","message":"名称关键词未命中任何程序文件或作业文件。"})
        elif len(hits) == 1:
            add_target(hits[0])
        elif base["pluralIntent"] or options.get("allowMultiple"):
            for t in hits: add_target(t)
        else:
            fail_ambiguous(orig, hits)

    if record_suggestions:
        return {**base, "ok":False, "reason":"record_not_allowed", "targets":_sorted_targets(targets), "candidates":candidates, "unresolved":unresolved, "recordSuggestions":record_suggestions}
    if candidates:
        return {**base, "ok":False, "reason":"ambiguous", "targets":_sorted_targets(targets), "candidates":candidates, "unresolved":unresolved}
    if unresolved or not targets:
        return {**base, "ok":False, "reason":"zero", "targets":_sorted_targets(targets), "candidates":[], "unresolved":unresolved}
    return {**base, "reason":"resolved", "targets":_sorted_targets(targets)}

# ============================================================================
# 3. scan_disk
# ============================================================================

def scan_disk(root, scope=None, options=None):
    """作用：扫描实盘根目录，建立「程序文件夹 → 文件/子目录」完整索引，并识别噪声文件。

    输入：root —— 实盘根目录（应直接存放 Q-MH-B-RDxxx 程序文件夹）。
          scope —— resolve_targets 的返回，仅用于把查询对象标签写进结果（可为 None）。
          options —— 预留选项 dict。
    输出：dict —— rootExists/rootIsDirectory/rootReadable（根目录状态）；
          rootFiles/rootOtherDirs/wrapperHints（根目录下非程序目录及选错层级的提示）；
          programFolders（每个程序目录：files/dirs/directFiles/directDirs/ignored）；
          programFoldersByCode（编号 → 目录列表，便于查重）；
          allFiles/allDirs（全局平铺清单，每条带 relativePath、parentRelativePath、codeInfo）；
          ignored/skippedSymlinks/readErrors；stats（各类计数）；scannedAt。
          根目录不存在/不可读时不抛异常，通过状态字段与 readErrors 返回，由 validate_scope 判阻断。
    """
    options = options or {}
    absolute_root = os.path.abspath(root)
    result = {
        "root":absolute_root,"rootExists":False,"rootIsDirectory":False,"rootReadable":False,
        "rootEntries":[],"rootFiles":[],"rootOtherDirs":[],"wrapperHints":[],
        "programFolders":[],"programFoldersByCode":{},
        "allFiles":[],"allDirs":[],"ignored":[],"skippedSymlinks":[],"readErrors":[],
        "scannedAt":_dt.datetime.now().isoformat(),
        "stats":{"programFolders":0,"directories":0,"files":0,"ignoredFiles":0,"rootFiles":0,"readErrors":0},
        "scopeTargets":[t["label"] for t in scope["targets"]] if scope else None,
    }

    try:
        os.stat(absolute_root)
        result["rootExists"] = True
        result["rootIsDirectory"] = os.path.isdir(absolute_root)
    except OSError as e:
        result["rootExists"] = False
        result["readErrors"].append({"path":absolute_root,"message":str(e)})

    if result["rootExists"] and result["rootIsDirectory"]:
        try:
            os.listdir(absolute_root)
            result["rootReadable"] = True
        except OSError as e:
            result["rootReadable"] = False
            result["readErrors"].append({"path":absolute_root,"message":f"目录不可读：{e}"})

    if not result["rootExists"] or not result["rootIsDirectory"] or not result["rootReadable"]:
        result["stats"]["readErrors"] = len(result["readErrors"])
        return result

    try:
        root_entries = list(os.scandir(absolute_root))
    except OSError as e:
        result["readErrors"].append({"path":absolute_root,"message":f"读取根目录失败：{e}"})
        result["stats"]["readErrors"] = len(result["readErrors"])
        return result

    def entry_kind(entry, rel_path):
        """安全读取目录项属性，权限变化等错误也必须阻断不完整扫描。"""
        try:
            if entry.is_dir(follow_symlinks=False): return "dir"
            if entry.is_file(follow_symlinks=False): return "file"
            if entry.is_symlink():
                result["skippedSymlinks"].append({"name":entry.name,"relativePath":to_posix(rel_path),
                    "absPath":os.path.join(absolute_root, rel_path),"reason":"符号链接未跟随"})
                return "symlink"
            return "other"
        except OSError as e:
            result["readErrors"].append({"path":os.path.join(absolute_root, rel_path),
                "relativePath":to_posix(rel_path),"message":f"读取目录项属性失败：{e}"})
            return "unreadable"

    root_entries.sort(key=lambda entry: (entry.name.casefold(), entry.name))
    classified_root = [(entry, entry_kind(entry, entry.name)) for entry in root_entries]
    result["rootEntries"] = [{"name":entry.name,"kind":kind} for entry, kind in classified_root]

    def read_dir(abs_dir, rel_dir="."):
        """作用：安全读目录，失败时记录 readErrors 而不中断扫描。

        输入：abs_dir —— 绝对路径；rel_dir —— 用于报错的相对路径。
        输出：list[os.DirEntry] —— 目录项列表，读取失败返回空列表。
        """
        try: return sorted(os.scandir(abs_dir), key=lambda entry: (entry.name.casefold(), entry.name))
        except OSError as e:
            result["readErrors"].append({"path":abs_dir,"relativePath":to_posix(rel_dir),"message":str(e)})
            return []

    def scan_program_folder(dir_entry):
        """作用：递归扫描单个程序文件夹，填充该文件夹的文件/子目录索引与忽略项。

        输入：dir_entry —— 根目录下代表程序编号的 DirEntry。
        输出：None —— 结果直接追加到 result["programFolders"] / allFiles / allDirs / stats。
        """
        folder_rel = dir_entry.name
        folder_abs = os.path.join(absolute_root, folder_rel)
        ci = extract_code_info(dir_entry.name)
        folder = {
            "name":dir_entry.name,"relPath":to_posix(folder_rel),"absPath":folder_abs,
            "codeInfo":ci,"code":ci["canonical"] if ci else "","rawCode":ci["rawCode"] if ci else "",
            "files":[],"dirs":[],"directFiles":[],"directDirs":[],"ignored":[],
        }

        # 显式栈代替函数递归，避免层级过深导致 RecursionError。
        pending = [(folder_abs, "", 0)]
        while pending:
            dir_abs, rel_from_prog, depth = pending.pop()
            entries = read_dir(dir_abs, join_rel(folder_rel, rel_from_prog))
            child_dirs = []
            for entry in entries:
                entry_abs = os.path.join(dir_abs, entry.name)
                entry_from_prog = join_rel(rel_from_prog, entry.name) if rel_from_prog else entry.name
                entry_rel = join_rel(folder_rel, entry_from_prog)
                kind = entry_kind(entry, entry_rel)
                if kind == "file":
                    ign = ignored_reason(entry.name)
                    if ign:
                        ig = {"name":entry.name,"relativePath":entry_rel,"absPath":entry_abs,"programRelPath":folder["relPath"],"reason":ign}
                        folder["ignored"].append(ig)
                        result["ignored"].append(ig)
                        result["stats"]["ignoredFiles"] += 1
                        continue
                    f = {
                        "name":entry.name,"relativePath":entry_rel,"absPath":entry_abs,
                        "programRelPath":folder["relPath"],"programRelativePath":entry_from_prog,
                        "parentRelativePath":join_rel(folder_rel, rel_from_prog) if rel_from_prog else folder_rel,
                        "depth":depth+1,"codeInfo":extract_code_info(entry.name),
                    }
                    folder["files"].append(f)
                    if depth == 0: folder["directFiles"].append(f)
                    result["allFiles"].append(f)
                    result["stats"]["files"] += 1
                elif kind == "dir":
                    dir_rel = join_rel(folder_rel, rel_from_prog) if rel_from_prog else folder_rel
                    d = {
                        "name":entry.name,"relativePath":entry_rel,"absPath":entry_abs,
                        "programRelPath":folder["relPath"],"programRelativePath":entry_from_prog,
                        "parentRelativePath":dir_rel,
                        "depth":depth+1,"codeInfo":extract_code_info(entry.name),
                    }
                    folder["dirs"].append(d)
                    if depth == 0: folder["directDirs"].append(d)
                    result["allDirs"].append(d)
                    result["stats"]["directories"] += 1
                    child_dirs.append((entry_abs, entry_from_prog, depth+1))
            pending.extend(reversed(child_dirs))

        result["programFolders"].append(folder)
        result["stats"]["programFolders"] += 1
        result["programFoldersByCode"].setdefault(folder["code"], []).append(folder)

    for entry, kind in classified_root:
        entry_abs = os.path.join(absolute_root, entry.name)
        if kind == "file":
            result["rootFiles"].append({"name":entry.name,"relativePath":entry.name,"absPath":entry_abs,"ignoredReason":ignored_reason(entry.name)})
            result["stats"]["rootFiles"] += 1
            continue
        if kind != "dir": continue
        ci = extract_code_info(entry.name)
        if ci and ci["kind"] == "program":
            scan_program_folder(entry)
        else:
            result["rootOtherDirs"].append({"name":entry.name,"relativePath":entry.name,"absPath":entry_abs,"codeInfo":ci,"ignoredReason":ignored_reason(entry.name)})

    if not result["programFolders"] and result["rootOtherDirs"]:
        for od in result["rootOtherDirs"]:
            child_entries = read_dir(od["absPath"], od["relativePath"])
            prog_children = []
            for entry in child_entries:
                if entry_kind(entry, join_rel(od["relativePath"], entry.name)) != "dir": continue
                ci = extract_code_info(entry.name)
                if ci and ci["kind"] == "program":
                    prog_children.append({"name":entry.name,"codeInfo":ci})
            if prog_children:
                result["wrapperHints"].append({"candidateRoot":od["absPath"],"relativePath":od["relativePath"],"programCount":len(prog_children),"programNames":[c["name"] for c in prog_children]})

    result["stats"]["readErrors"] = len(result["readErrors"])
    return result


# ============================================================================
# 4. validate_scope
# ============================================================================

def validate_scope(checklist, disk, scope, options=None):
    """作用：在比对前做口径校验，决定能不能生成报告（防止错目录/错清单生成假结果）。

    输入：checklist —— load_checklist 的返回。
          disk —— scan_disk 的返回。
          scope —— resolve_targets 的返回。
          options —— dict，可含 "allowProgramSetMismatch"：程序编号集合不一致时只告警不阻断。
    输出：dict —— ok（True 才能继续）；
          blocking（阻断原因列表）；warnings（不阻断的告警）；
          checks（逐项检查结果 name/ok/detail）；
          programSet（清单与实盘程序编号集合差异：缺/多/重复）；
          diskStats/checklistStats。
          检查项：清单读取完整性、根目录存在/是目录/可读、扫描完整性、目录层级、
          程序编号集合一致性、查询范围非空且均在清单中。
    """
    options = options or {}
    blocking, warnings_list, checks = [], [], []
    def add_check(name, ok, detail):
        """作用：记录一项口径校验结果。

        输入：name —— 检查项名称；ok —— 是否通过；detail —— 说明。
        输出：None —— 直接追加到 checks。
        """
        checks.append({"name":name,"ok":ok,"detail":detail})

    error_warnings = [w for w in checklist.get("warnings",[]) if w["severity"]=="error"]
    if error_warnings:
        blocking.append(f"清单读取不完整：{'；'.join(w['message'] for w in error_warnings)}")
        add_check("清单读取完整性", False, f"{len(error_warnings)} 个错误级警告")
    else:
        add_check("清单读取完整性", True, f"程序 {checklist['counts']['programs']}、作业 {checklist['counts']['jobs']}、记录 {checklist['counts']['records']}")

    if not disk["rootExists"]:
        blocking.append(f"实盘根目录不存在：{disk['root']}")
        add_check("根目录存在", False, disk["root"])
        return {"ok":False,"blocking":blocking,"warnings":warnings_list,"checks":checks,"programSet":None,"diskStats":disk["stats"],"checklistStats":checklist["counts"]}
    if not disk["rootIsDirectory"]:
        blocking.append(f"实盘路径不是目录：{disk['root']}")
        add_check("根目录是目录", False, disk["root"])
    else:
        add_check("根目录是目录", True, disk["root"])
    if not disk["rootReadable"]:
        blocking.append(f"实盘根目录不可读：{disk['root']}")
        add_check("根目录可读", False, disk["root"])
    else:
        add_check("根目录可读", True, disk["root"])
    if disk["readErrors"]:
        blocking.append(f"实盘扫描读取不完整：{len(disk['readErrors'])} 个目录读取失败，请检查权限或路径。")
        add_check("实盘读取完整性", False, f"{len(disk['readErrors'])} 个读取错误")
    else:
        add_check("实盘读取完整性", True, "目录读取无错误")
    if not disk["programFolders"]:
        detail = "根目录下一层未发现程序文件编号文件夹。"
        if disk["wrapperHints"]:
            hint = "；".join(f"{h['relativePath']}（含 {h['programCount']} 个程序目录）" for h in disk["wrapperHints"])
            detail += f"可能选错层级，建议改用：{hint}。"
            blocking.append(f"实盘根目录选错：{detail}")
        else:
            blocking.append(detail)
        add_check("目录层级", False, detail)
    else:
        add_check("目录层级", True, f"{len(disk['programFolders'])} 个顶层程序目录")

    expected_programs = {p["code"]:p for p in checklist["programs"]}
    actual_folders = {}
    for folder in disk["programFolders"]:
        actual_folders.setdefault(folder["code"], []).append(folder)
    missing_pf = [p for code, p in expected_programs.items() if code not in actual_folders]
    extra_pf = []
    dup_pf = []
    for code, folders in actual_folders.items():
        if code not in expected_programs: extra_pf.extend(folders)
        if len(folders) > 1: dup_pf.append({"code":code,"folders":folders})

    program_set = {
        "expectedCount":len(expected_programs),"actualCount":len(actual_folders),
        "missingOnDisk":[{"code":p["rawCode"],"canonicalCode":p["code"],"name":p["name"],"row":p["row"]} for p in missing_pf],
        "extraOnDisk":[{"code":f["rawCode"] or f["code"],"canonicalCode":f["code"],"name":f["name"],"relativePath":f["relPath"]} for f in extra_pf],
        "duplicateOnDisk":[{"code":item["code"],"folders":[f["relPath"] for f in item["folders"]]} for item in dup_pf],
    }

    set_mismatch = bool(missing_pf) or bool(extra_pf)
    detail_parts = []
    if missing_pf: detail_parts.append(f"盘上缺：{'、'.join(p['rawCode'] for p in missing_pf)}")
    if extra_pf: detail_parts.append(f"盘上多：{'、'.join(f['rawCode'] or f['name'] for f in extra_pf)}")
    if dup_pf:
        dup_text = '；'.join(f"{item['code']}（{' / '.join(f['relPath'] for f in item['folders'])}）" for item in dup_pf)
        detail_parts.append(f"盘上重复：{dup_text}")

    allow_mismatch = bool(options.get("allowProgramSetMismatch"))
    if set_mismatch or dup_pf:
        message = f"程序编号集合与清单不一致：{'；'.join(detail_parts)}。"
        if allow_mismatch and not dup_pf:
            warnings_list.append(f"{message} 已按 --allow-scope-mismatch 继续，报告将按实际差异呈现。")
            add_check("程序编号集合", True, f"{message}（仅告警）")
        else:
            blocking.append(f"{message} 请确认实盘根目录是否选对、清单版本是否一致。")
            add_check("程序编号集合", False, message)
    else:
        add_check("程序编号集合", True, f"清单 {len(expected_programs)} 个、盘上 {len(actual_folders)} 个，编号逐项一致")

    if not scope.get("ok", True):
        blocking.append("查询范围解析未通过，不能使用部分命中的对象继续比对。")
        add_check("查询范围", False, scope.get("reason", "查询失败"))
    elif not scope["targets"]:
        blocking.append("查询范围为空，未找到明确对象。")
        add_check("查询范围", False, "0 个对象")
    else:
        invalid_targets = []
        for t in scope["targets"]:
            if t["type"] == "program":
                if t["canonicalCode"] not in checklist["programByCode"]:
                    invalid_targets.append(f"查询对象不在清单中：{t['code']}")
            elif t["canonicalCode"] not in checklist["jobByCode"]:
                invalid_targets.append(f"查询作业对象不在清单中：{t['code']}")
        blocking.extend(invalid_targets)
        detail = "；".join(invalid_targets) if invalid_targets else f"{len(scope['targets'])} 个对象"
        add_check("查询范围", not invalid_targets, detail)

    if disk["wrapperHints"] and disk["programFolders"]:
        warnings_list.append(f"根目录下还有候选程序层级：{'、'.join(h['relativePath'] for h in disk['wrapperHints'])}。")
    if disk["rootOtherDirs"]:
        warnings_list.append(f"根目录存在 {len(disk['rootOtherDirs'])} 个非程序编号文件夹：{'、'.join(d['name'] for d in disk['rootOtherDirs'])}（未计入程序集合校验）。")

    return {"ok":not blocking,"blocking":blocking,"warnings":warnings_list,"checks":checks,"programSet":program_set,"diskStats":disk["stats"],"checklistStats":checklist["counts"]}

# ============================================================================
# 5. compare
# ============================================================================

def empty_target_result(target):
    """作用：为一个查询对象创建空的比对结果骨架。

    输入：target —— resolve_targets 产出的 target。
    输出：dict —— 已填好对象身份信息，并带空的问题容器：
            missingRecords/extraFiles/anomalies/duplicates/unregisteredDirs，
            expected（预期记录/作业数）、目录存在标记、默认 status="complete"。
    """
    return {
        "type":target["type"],"code":target["code"],"canonicalCode":target["canonicalCode"],
        "name":target["name"],"row":target["row"],"label":target["label"],
        "programCode":target["programCode"],
        "programCanonicalCode":target.get("programCanonicalCode",target.get("programCode","")),
        "programName":target.get("programName",""),
        "jobCode":target.get("jobCode") or None,
        "jobCanonicalCode":target.get("jobCanonicalCode") or None,
        "jobName":target.get("jobName") or "",
        "hasProgramFolder":False,"hasJobFolder":False,
        "programFolderPath":None,"jobFolderPaths":[],
        "expected":{"directRecords":0,"jobRecords":0,"jobs":0},
        "missingRecords":[],"extraFiles":[],"anomalies":[],
        "duplicates":[],"unregisteredDirs":[],
        "status":"complete","statusText":"齐全","complete":True,
    }

def _add_anomaly(result, anomaly):
    """作用：向对象结果追加一条异常项（其余字段不改）。

    输入：result —— 对象比对结果 dict；anomaly —— 异常项 dict。
    输出：None —— 直接修改 result["anomalies"]。
    """
    result["anomalies"].append(anomaly)

def _make_path_list(files):
    """作用：从文件列表中抽出相对路径串，便于报告展示。

    输入：files —— 含 "relativePath" 的文件 dict 列表。
    输出：list[str] —— 相对路径列表。
    """
    return [f["relativePath"] for f in files]

def _make_program_label(target):
    """作用：生成「程序编号 + 程序名」的展示标签。

    输入：target —— 对象 dict（提供 programCode/programName）。
    输出：str —— 如 "Q-MH-B-RD3 产品设计"；无名称时只有编号。
    """
    return f"{target['programCode']} {target.get('programName','')}".strip()

def _make_job_label(target):
    """作用：生成「作业编号 + 作业名」的展示标签。

    输入：target —— 对象 dict（提供 jobCode/jobName）。
    输出：str —— 无 jobCode 时返回 ""。
    """
    return f"{target['jobCode']} {target.get('jobName','')}".strip() if target.get("jobCode") else ""

def compare(checklist, disk, scope, options=None):
    """作用：核心判定 —— 按清单预期与实盘实际逐对象比对，算出缺失/多余/异常/重复。

    输入：checklist —— load_checklist 的返回（预期记录、作业、目录层级）。
          disk —— scan_disk 的返回（盘上真实文件夹与文件）。
          scope —— resolve_targets 的返回（要查哪些对象）。
          options —— dict，可带 "validation"（口径校验结果，仅写入报告）。
    输出：dict ——
          meta（查询范围、清单/实盘路径、时间、统计口径）；
          summary（总数/齐全/缺失/多余/异常 + counts 明细计数）；
          perTarget（逐对象结果：预期 vs 实际、目录、各类问题列表、status/complete）；
          rowMarks（底表需要标色的行/列/颜色，另外加 id、reason）；
          missingRecords/extraFiles/anomalies/unregisteredDirs/duplicates（全局汇总，已排序）。
          判定口径：齐全 = 无缺失记录、无多余文件、无异常项。
    """
    options = options or {}
    generated_at = _dt.datetime.now().isoformat()
    per_target = []
    mark_map = {}

    def add_row_mark(row, columns, color, reason, target=None):
        """作用：登记底表需要标色的一行（同一行同列合并原因，不重复建标）。

        输入：row —— Excel 行号；columns —— 要标色的列（如 ["E","F"]）；
              color —— "red"/"yellow"/"blue"；reason —— 中文原因；target —— 所属对象（可 None）。
        输出：None —— 写入 mark_map（后续转为 rowMarks，带唯一 id）。
        """
        if not row: return
        key = f"{row}|{','.join(columns)}"
        existing = mark_map.get(key)
        if existing:
            if reason not in existing["reasons"]: existing["reasons"].append(reason)
            return
        mark_map[key] = {"row":row,"columns":list(columns),"color":color,"reasons":[reason],
            "targetCode":target["code"] if target else "","targetLabel":target["label"] if target else ""}

    def job_label_for_code(job_code, fallback_name=""):
        """作用：根据作业编号生成展示标签，优先用清单里的正式名称。

        输入：job_code —— 作业编号（可为 None）；fallback_name —— 清单里查不到时的备用名。
        输出：str —— "作业编号 名称"；无编号返回 ""。
        """
        if not job_code: return ""
        job = checklist["jobByCode"].get(normalize_code(job_code))
        if job: return f"{job['rawCode']} {job.get('name','')}".strip()
        return f"{job_code} {fallback_name}".strip()

    def job_for_file(file, program_folder):
        """作用：判断某个文件实际属于哪个作业目录（用于多余文件归属展示）。

        输入：file —— 文件 dict（含 relativePath）；program_folder —— scan_disk 的程序目录 dict。
        输出：dict —— {"jobCode", "jobName"}；不在任何作业目录下时返回空值。
        """
        for d in program_folder["directDirs"]:
            if d.get("codeInfo") and is_under_relative_path(file["relativePath"], d["relativePath"]) and d["codeInfo"]["kind"]=="job":
                job = checklist["jobByCode"].get(d["codeInfo"]["canonical"])
                return {"jobCode":job["rawCode"] if job else d["codeInfo"]["rawCode"],"jobName":job["name"] if job else ""}
        return {"jobCode":None,"jobName":""}

    def index_files_by_code(files):
        """按规范编号建立文件索引，避免每检查一条记录都遍历所有文件。"""
        indexed = {}
        for file in files:
            if file.get("codeInfo"):
                indexed.setdefault(file["codeInfo"]["canonical"], []).append(file)
        return indexed

    def evaluate_record(record, files_by_code, expected_parents, result):
        """作用：判定单条记录是否缺失、是否放错目录、是否重复。

        输入：record —— 清单里的一条记录；files_by_code —— 已排除未登记目录的文件编号索引；
              expected_parents —— 该记录应所在的目录相对路径列表；result —— 对象结果 dict。
        输出：None —— 写入 result["missingRecords"]/anomalies/duplicates，并登记底表标色。
        """
        found = files_by_code.get(record["code"], [])
        if not found:
            result["missingRecords"].append({
                "code":record["rawCode"],"canonicalCode":record["code"],"name":record["name"],
                "row":record["row"],"ownerType":record["ownerType"],
                "jobCode":record["jobCode"],"jobName":record.get("jobName",""),
                "programCode":record["programCode"],"programName":record.get("programName",result["programName"]),
                "statusText":"缺失","message":"清单有登记，盘上未找到对应文件。",
            })
            add_row_mark(record["row"],["O","P","Q"],"red","缺失记录",result)
            return
        ep_set = [p for p in expected_parents if p]
        in_expected = any(f["parentRelativePath"] in ep_set for f in found)
        if ep_set and not in_expected:
            _add_anomaly(result,{"kind":"record_misplaced","type":"anomaly",
                "code":record["rawCode"],"canonicalCode":record["code"],"name":record["name"],
                "row":record["row"],"ownerType":record["ownerType"],
                "programCode":result["programCode"],"programName":result["programName"],
                "jobCode":record["jobCode"],"jobName":record.get("jobName",""),
                "paths":_make_path_list(found),
                "message":f"记录存在于盘上，但不在清单对应的目录层级：{'；'.join(_make_path_list(found))}",
                "markColumns":["O","P","Q"],"markColor":"blue"})
            add_row_mark(record["row"],["O","P","Q"],"blue","记录层级异常",result)
        if len(found) > 1:
            result["duplicates"].append({"kind":"record_duplicate","code":record["rawCode"],"canonicalCode":record["code"],"name":record["name"],"row":record["row"],"paths":_make_path_list(found)})
            _add_anomaly(result,{"kind":"record_duplicate","type":"anomaly",
                "code":record["rawCode"],"canonicalCode":record["code"],"name":record["name"],
                "row":record["row"],"ownerType":record["ownerType"],
                "programCode":result["programCode"],"programName":result["programName"],
                "jobCode":record["jobCode"],"jobName":record.get("jobName",""),
                "paths":_make_path_list(found),
                "message":f"同一编号存在 {len(found)} 个正本文件。",
                "markColumns":["O","P","Q"],"markColor":"blue"})
            add_row_mark(record["row"],["O","P","Q"],"blue","重复正本",result)

    def evaluate_body(kind, item, files_by_code, folder_rel_paths, result):
        """作用：判定程序/作业正文（.doc/.docx/.pdf）是否缺失、放错目录、重复。

        输入：kind —— "program"/"job"；item —— 对应的程序或作业条目；
              files_by_code —— 参与比对的文件编号索引；folder_rel_paths —— 正文应所在的目录相对路径列表；
              result —— 对象结果 dict。
        输出：None —— 写入 result["anomalies"]/duplicates，并按 E/F 或 J/K 列登记标色。
        """
        body_files = [f for f in files_by_code.get(item["code"], []) if is_body_file(f["name"])]
        mc = ["E","F"] if kind=="program" else ["J","K"]
        if not body_files:
            _add_anomaly(result,{"kind":"program_doc_missing" if kind=="program" else "job_doc_missing","type":"anomaly",
                "code":item["rawCode"],"canonicalCode":item["code"],"name":item["name"],"row":item["row"],
                "programCode":result["programCode"],
                "programName":item["name"] if kind=="program" else result["programName"],
                "jobCode":item["rawCode"] if kind=="job" else None,
                "jobName":item["name"] if kind=="job" else "",
                "paths":[],
                "message":"程序文件正文缺失（.doc/.docx/.pdf）。" if kind=="program" else "作业文件正文缺失（.doc/.docx/.pdf）。",
                "markColumns":mc,"markColor":"blue"})
            add_row_mark(item["row"],mc,"blue","程序文件正文缺失" if kind=="program" else "作业文件正文缺失",result)
        else:
            if len(body_files) > 1:
                result["duplicates"].append({"kind":"program_doc_duplicate" if kind=="program" else "job_doc_duplicate","code":item["rawCode"],"canonicalCode":item["code"],"name":item["name"],"row":item["row"],"paths":_make_path_list(body_files)})
                _add_anomaly(result,{"kind":"program_doc_duplicate" if kind=="program" else "job_doc_duplicate","type":"anomaly",
                    "code":item["rawCode"],"canonicalCode":item["code"],"name":item["name"],"row":item["row"],
                    "programCode":result["programCode"],
                    "programName":item["name"] if kind=="program" else result["programName"],
                    "jobCode":item["rawCode"] if kind=="job" else None,
                    "jobName":item["name"] if kind=="job" else "",
                    "paths":_make_path_list(body_files),
                    "message":f"同一编号存在 {len(body_files)} 个正文正本。",
                    "markColumns":mc,"markColor":"blue"})
                add_row_mark(item["row"],mc,"blue","重复正文正本",result)
            ep = [p for p in folder_rel_paths if p]
            in_expected = any(f["parentRelativePath"] in ep for f in body_files)
            if ep and not in_expected:
                _add_anomaly(result,{"kind":"program_doc_misplaced" if kind=="program" else "job_doc_misplaced","type":"anomaly",
                    "code":item["rawCode"],"canonicalCode":item["code"],"name":item["name"],"row":item["row"],
                    "programCode":result["programCode"],
                    "programName":item["name"] if kind=="program" else result["programName"],
                    "jobCode":item["rawCode"] if kind=="job" else None,
                    "jobName":item["name"] if kind=="job" else "",
                    "paths":_make_path_list(body_files),
                    "message":f"正文存在于盘上，但不在清单对应的目录层级：{'；'.join(_make_path_list(body_files))}",
                    "markColumns":mc,"markColor":"blue"})
                add_row_mark(item["row"],mc,"blue","正文位置异常",result)

    def classify_extra(file, result, context):
        """作用：把「盘上有、清单未登记」的文件归类为多余项。

        输入：file —— 多余文件 dict；result —— 对象结果 dict；
              context —— 归属上下文 {ownerType, jobCode, jobName}。
        输出：None —— 向 result["extraFiles"] 追加一条，附带类别标签（多余记录/多余作业文件等）。
        """
        label = "多余附件"
        if file.get("codeInfo"):
            if file["codeInfo"]["kind"]=="record": label="多余记录"
            elif file["codeInfo"]["kind"]=="job": label="多余作业文件"
            else: label="多余文件"
        result["extraFiles"].append({
            "file":file["name"],"relativePath":file["relativePath"],
            "canonicalCode":file["codeInfo"]["canonical"] if file.get("codeInfo") else "",
            "rawCode":file["codeInfo"]["rawCode"] if file.get("codeInfo") else "",
            "kind":label,"parentRelativePath":file["parentRelativePath"],
            "ownerType":context["ownerType"],
            "programCode":result["programCode"],"programName":result["programName"],
            "jobCode":context.get("jobCode") or None,"jobName":context.get("jobName") or "",
            "message":"盘上存在、清单未登记。",
        })

    def update_target_status(result):
        """作用：根据问题容器汇总该对象的状态与是否齐全。

        输入：result —— 对象结果 dict（需已填 missingRecords/extraFiles/anomalies）。
        输出：None —— 写入 complete（bool）、status（complete|missing|extra|anomaly 组合）、statusText（中文）。
        """
        hm = len(result["missingRecords"])>0
        he = len(result["extraFiles"])>0
        ha = len(result["anomalies"])>0
        result["complete"] = not hm and not he and not ha
        parts = []
        if hm: parts.append("missing")
        if he: parts.append("extra")
        if ha: parts.append("anomaly")
        result["status"] = "complete" if result["complete"] else "|".join(parts)
        result["statusText"] = "齐全" if result["complete"] else " / ".join([p for p in ["缺失" if hm else "","多余" if he else "","异常" if ha else ""] if p])

    for target in scope["targets"]:
        result = empty_target_result(target)
        # 预期数量来自清单，在检查目录是否存在之前计算，缺失目录也要保留应有数量。
        if target["type"] == "program":
            expected_jobs = [j for j in checklist["jobs"] if j["programCode"]==target["canonicalCode"]]
            direct_records = [r for r in checklist["records"] if r["programCode"]==target["canonicalCode"] and r["ownerType"]=="program"]
            job_records = [r for r in checklist["records"] if r["programCode"]==target["canonicalCode"] and r["ownerType"]=="job"]
            result["expected"] = {"directRecords":len(direct_records), "jobRecords":len(job_records), "jobs":len(expected_jobs)}
        else:
            job_records = [r for r in checklist["records"] if r["jobCode"]==target["canonicalCode"]]
            result["expected"] = {"directRecords":0, "jobRecords":len(job_records), "jobs":1}
        prog_canon = target.get("programCanonicalCode", target.get("programCode",""))
        pf_entries = disk["programFoldersByCode"].get(prog_canon, [])
        program_folder = pf_entries[0] if pf_entries else None
        extra_pfs = pf_entries[1:]
        result["hasProgramFolder"] = bool(program_folder)
        result["programFolderPath"] = program_folder["relPath"] if program_folder else None

        if not program_folder:
            _add_anomaly(result,{"kind":"program_folder_missing","type":"anomaly",
                "code":target["programCode"],"name":target.get("programName",""),
                "row":target["row"] if target["type"]=="program" else None,
                "programCode":target["programCode"],"programName":target.get("programName",""),
                "jobCode":None,"jobName":"","paths":[],"message":"实盘未找到该程序文件文件夹。",
                "markColumns":["E","F"],"markColor":"blue"})
            if target["type"]=="program":
                add_row_mark(target["row"],["E","F"],"blue","程序文件夹缺失",target)
                tp = checklist["programByCode"].get(target["canonicalCode"])
                if tp:
                    for record in [r for r in checklist["records"] if r["programCode"]==tp["code"]]:
                        result["missingRecords"].append({
                            "code":record["rawCode"],"canonicalCode":record["code"],"name":record["name"],
                            "row":record["row"],"ownerType":record["ownerType"],
                            "jobCode":record["jobCode"],"jobName":record.get("jobName",""),
                            "programCode":record["programCode"],"programName":record.get("programName",result["programName"]),
                            "statusText":"缺失","message":"程序文件夹缺失，记录无法找到。",
                        })
                        add_row_mark(record["row"],["O","P","Q"],"red","缺失记录",result)
            else:
                job = checklist["jobByCode"].get(target["canonicalCode"])
                if job:
                    for record in [r for r in checklist["records"] if r["jobCode"]==job["code"]]:
                        result["missingRecords"].append({
                            "code":record["rawCode"],"canonicalCode":record["code"],"name":record["name"],
                            "row":record["row"],"ownerType":record["ownerType"],
                            "jobCode":record["jobCode"],"jobName":record.get("jobName",""),
                            "programCode":record["programCode"],"programName":record.get("programName",result["programName"]),
                            "statusText":"缺失","message":"程序文件夹缺失，记录无法找到。",
                        })
                        add_row_mark(record["row"],["O","P","Q"],"red","缺失记录",result)
            update_target_status(result)
            per_target.append(result)
            continue

        if extra_pfs:
            for ef in extra_pfs:
                _add_anomaly(result,{"kind":"program_folder_duplicate","type":"anomaly",
                    "code":target["programCode"],"name":target.get("programName",""),
                    "row":target["row"] if target["type"]=="program" else None,
                    "programCode":target["programCode"],"programName":target.get("programName",""),
                    "jobCode":None,"jobName":"","paths":[f["relPath"] for f in pf_entries],
                    "message":f"同一程序编号存在多个文件夹：{' / '.join(f['relPath'] for f in pf_entries)}",
                    "markColumns":["E","F"],"markColor":"blue"})
            add_row_mark(target["row"] if target["type"]=="program" else None,["E","F"],"blue","程序文件夹重复",target)

        if target["type"]=="program":
            program = checklist["programByCode"].get(target["canonicalCode"])

            if not program:
                _add_anomaly(result,{"kind":"program_not_in_checklist","type":"anomaly","code":target["programCode"],"name":target.get("programName",""),"row":None,"programCode":target["programCode"],"programName":target.get("programName",""),"jobCode":None,"jobName":"","paths":[program_folder["relPath"]],"message":"清单中不存在该程序文件编号。","markColumns":[],"markColor":"blue"})
                update_target_status(result)
                per_target.append(result)
                continue

            expected_job_code_set = {j["code"] for j in expected_jobs}
            registered_job_dirs = {}
            for d in program_folder["directDirs"]:
                ci = d.get("codeInfo")
                if ci and ci["kind"]=="job" and ci["canonical"] in expected_job_code_set:
                    registered_job_dirs.setdefault(ci["canonical"], []).append(d)
                else:
                    dir_files = [f for f in program_folder["files"] if is_under_relative_path(f["relativePath"], d["relativePath"])]
                    unreg = {"kind":"unregistered_job_dir","type":"anomaly",
                        "code":ci["rawCode"] if ci else "","name":d["name"],"row":None,
                        "relativePath":d["relativePath"],
                        "programCode":target["programCode"],"programName":target.get("programName",""),
                        "jobCode":None,"jobName":"",
                        "files":[{"name":f["name"],"relativePath":f["relativePath"],"canonicalCode":f["codeInfo"]["canonical"] if f.get("codeInfo") else "","rawCode":f["codeInfo"]["rawCode"] if f.get("codeInfo") else ""} for f in dir_files],
                        "fileCount":len(dir_files),
                        "message":f"盘上存在未登记作业文件目录，内含 {len(dir_files)} 个文件（内部文件不重复计入普通多余）。",
                        "markColumns":[],"markColor":"blue"}
                    result["unregisteredDirs"].append(unreg)
                    _add_anomaly(result, unreg)

            excluded_dirs = [item["relativePath"] for item in result["unregisteredDirs"]]
            eligible_files = [f for f in program_folder["files"] if not any(is_under_relative_path(f["relativePath"], d) for d in excluded_dirs)]
            files_by_code = index_files_by_code(eligible_files)

            evaluate_body("program", program, files_by_code, [program_folder["relPath"]], result)

            for job in expected_jobs:
                job_dirs = registered_job_dirs.get(job["code"], [])
                if not job_dirs:
                    _add_anomaly(result,{"kind":"job_folder_missing","type":"anomaly","code":job["rawCode"],"name":job["name"],"row":job["row"],"programCode":target["programCode"],"programName":target.get("programName",""),"jobCode":job["rawCode"],"jobName":job["name"],"paths":[],"message":"清单登记了该作业文件，盘上未找到对应作业目录。","markColumns":["J","K"],"markColor":"blue"})
                    add_row_mark(job["row"],["J","K"],"blue","作业文件目录缺失",result)
                else:
                    if len(job_dirs) > 1:
                        _add_anomaly(result,{"kind":"job_folder_duplicate","type":"anomaly","code":job["rawCode"],"name":job["name"],"row":job["row"],"programCode":target["programCode"],"programName":target.get("programName",""),"jobCode":job["rawCode"],"jobName":job["name"],"paths":[d["relativePath"] for d in job_dirs],"message":f"同一作业编号存在多个目录：{' / '.join(d['relativePath'] for d in job_dirs)}","markColumns":["J","K"],"markColor":"blue"})
                        add_row_mark(job["row"],["J","K"],"blue","作业目录重复",result)
                    evaluate_body("job", job, files_by_code, [d["relativePath"] for d in job_dirs], result)
                for record in [r for r in checklist["records"] if r["programCode"]==target["canonicalCode"] and r["jobCode"]==job["code"]]:
                    evaluate_record(record, files_by_code, [d["relativePath"] for d in job_dirs], result)

            for record in direct_records:
                evaluate_record(record, files_by_code, [program_folder["relPath"]], result)

            expected_record_codes = {r["code"] for r in direct_records} | {r["code"] for r in job_records}
            expected_job_codes = {j["code"] for j in expected_jobs}
            expected_program_codes = {program["code"]}
            for f in eligible_files:
                code = f["codeInfo"]["canonical"] if f.get("codeInfo") else ""
                is_record = code and code in expected_record_codes
                is_body_struct = code and not is_record and is_body_file(f["name"]) and (code in expected_job_codes or code in expected_program_codes)
                if is_record or is_body_struct: continue
                owning = job_for_file(f, program_folder)
                classify_extra(f, result, {"ownerType":"program", **owning})
        else:
            job = checklist["jobByCode"].get(target["canonicalCode"])
            if not job:
                _add_anomaly(result,{"kind":"job_not_in_checklist","type":"anomaly","code":target["code"],"name":target["name"],"row":None,"programCode":target["programCode"],"programName":target.get("programName",""),"jobCode":target.get("jobCode"),"jobName":target.get("jobName",""),"paths":[],"message":"清单中不存在该作业文件编号。","markColumns":[],"markColor":"blue"})
                update_target_status(result)
                per_target.append(result)
                continue
            job_dirs = [d for d in program_folder["directDirs"] if d.get("codeInfo") and d["codeInfo"]["kind"]=="job" and d["codeInfo"]["canonical"]==job["code"]]
            program_jobs = [j for j in checklist["jobs"] if j["programCode"]==prog_canon]
            registered_pj_codes = {j["code"] for j in program_jobs}
            unreg_sibling_dirs = [d for d in program_folder["directDirs"] if not (d.get("codeInfo") and d["codeInfo"]["kind"]=="job" and d["codeInfo"]["canonical"] in registered_pj_codes)]
            eligible_for_job = [f for f in program_folder["files"] if not any(is_under_relative_path(f["relativePath"], d["relativePath"]) for d in unreg_sibling_dirs)]
            files_by_code = index_files_by_code(eligible_for_job)
            result["jobFolderPaths"] = [d["relativePath"] for d in job_dirs]
            result["hasJobFolder"] = len(job_dirs) > 0
            if not job_dirs:
                _add_anomaly(result,{"kind":"job_folder_missing","type":"anomaly","code":job["rawCode"],"name":job["name"],"row":job["row"],"programCode":result["programCode"],"programName":result["programName"],"jobCode":job["rawCode"],"jobName":job["name"],"paths":[],"message":"清单登记了该作业文件，盘上未找到对应作业目录。","markColumns":["J","K"],"markColor":"blue"})
                add_row_mark(job["row"],["J","K"],"blue","作业文件目录缺失",result)
            else:
                if len(job_dirs) > 1:
                    _add_anomaly(result,{"kind":"job_folder_duplicate","type":"anomaly","code":job["rawCode"],"name":job["name"],"row":job["row"],"programCode":result["programCode"],"programName":result["programName"],"jobCode":job["rawCode"],"jobName":job["name"],"paths":[d["relativePath"] for d in job_dirs],"message":f"同一作业编号存在多个目录：{' / '.join(d['relativePath'] for d in job_dirs)}","markColumns":["J","K"],"markColor":"blue"})
                    add_row_mark(job["row"],["J","K"],"blue","作业目录重复",result)
                evaluate_body("job", job, files_by_code, [d["relativePath"] for d in job_dirs], result)
            for record in job_records:
                evaluate_record(record, files_by_code, [d["relativePath"] for d in job_dirs], result)
            job_file_set = [f for f in eligible_for_job if any(is_under_relative_path(f["relativePath"], d["relativePath"]) for d in job_dirs)]
            expected_record_codes = {r["code"] for r in job_records}
            for f in job_file_set:
                code = f["codeInfo"]["canonical"] if f.get("codeInfo") else ""
                is_record = code and code in expected_record_codes
                is_job_body = code and not is_record and is_body_file(f["name"]) and code == job["code"]
                if is_record or is_job_body: continue
                classify_extra(f, result, {"ownerType":"job","jobCode":job["rawCode"],"jobName":job["name"]})

        update_target_status(result)
        per_target.append(result)

    summary = {
        "total":len(per_target),
        "complete":sum(1 for r in per_target if r["complete"]),
        "missing":sum(1 for r in per_target if r["missingRecords"]),
        "extra":sum(1 for r in per_target if r["extraFiles"]),
        "anomaly":sum(1 for r in per_target if r["anomalies"]),
        "registeredComplete":sum(1 for r in per_target if not r["missingRecords"]),
        "completeBasis":"齐全 = 无缺失记录、无多余文件、无异常项",
        "counts":{
            "missingRecords":sum(len(r["missingRecords"]) for r in per_target),
            "extraFiles":sum(len(r["extraFiles"]) for r in per_target),
            "anomalies":sum(len(r["anomalies"]) for r in per_target),
            "duplicateCodes":sum(len(r["duplicates"]) for r in per_target),
            "unregisteredDirectories":sum(len(r["unregisteredDirs"]) for r in per_target),
            "bodyMissing":sum(1 for r in per_target for a in r["anomalies"] if a["kind"] in ("program_doc_missing","job_doc_missing")),
            "jobMissing":sum(1 for r in per_target for a in r["anomalies"] if a["kind"]=="job_folder_missing"),
        },
    }

    row_marks = sorted(mark_map.values(), key=lambda m: m["row"])
    for i, m in enumerate(row_marks):
        m["id"] = make_issue_id("M", i+1)
        m["reason"] = "；".join(m["reasons"])

    global_issues = {"missingRecords":[],"extraFiles":[],"anomalies":[],"unregisteredDirs":[],"duplicates":[]}
    for result in per_target:
        for issue in result["missingRecords"]:
            global_issues["missingRecords"].append({**issue,"targetCode":result["code"],"targetLabel":result["label"],"programLabel":_make_program_label(result),"jobLabel":job_label_for_code(issue["jobCode"], issue.get("jobName","")) if issue.get("jobCode") else _make_job_label(result)})
        for issue in result["extraFiles"]:
            parsed = parse_canonical_code(issue.get("canonicalCode","") or "")
            global_issues["extraFiles"].append({**issue,"targetCode":result["code"],"targetLabel":result["label"],"programLabel":_make_program_label(result),"jobLabel":job_label_for_code(issue["jobCode"], issue.get("jobName","")) if issue.get("jobCode") else (job_label_for_code(parsed["jobCode"]) if parsed and parsed["jobCode"] else _make_job_label(result))})
        for issue in result["anomalies"]:
            global_issues["anomalies"].append({**issue,"targetCode":result["code"],"targetLabel":result["label"],"programLabel":_make_program_label(result),"jobLabel":job_label_for_code(issue["jobCode"], issue.get("jobName","")) if issue.get("jobCode") else _make_job_label(result)})
            if issue["kind"]=="unregistered_job_dir":
                global_issues["unregisteredDirs"].append({**issue,"targetCode":result["code"],"targetLabel":result["label"],"programLabel":_make_program_label(result)})
        for issue in result["duplicates"]:
            parsed = parse_canonical_code(issue.get("canonicalCode","") or "")
            global_issues["duplicates"].append({**issue,"targetCode":result["code"],"targetLabel":result["label"],"programLabel":_make_program_label(result),"jobLabel":job_label_for_code(parsed["jobCode"]) if parsed and parsed["jobCode"] else _make_job_label(result)})

    global_issues["missingRecords"].sort(key=sort_by_row_key)
    global_issues["extraFiles"].sort(key=lambda x: x["relativePath"])
    global_issues["anomalies"].sort(key=lambda x: (x.get("row") or 99999, str(x.get("kind",""))))
    global_issues["unregisteredDirs"].sort(key=lambda x: x["relativePath"])
    global_issues["duplicates"].sort(key=sort_by_row_key)

    target_results = []
    for r in per_target:
        target_results.append({
            "type":r["type"],"code":r["code"],"canonicalCode":r["canonicalCode"],"name":r["name"],"row":r["row"],"label":r["label"],
            "programCode":r["programCode"],"programName":r["programName"],
            "jobCode":r["jobCode"],"jobName":r["jobName"],
            "hasProgramFolder":r["hasProgramFolder"],"hasJobFolder":r["hasJobFolder"],
            "programFolderPath":r["programFolderPath"],"jobFolderPaths":r["jobFolderPaths"],
            "expected":r["expected"],
            "counts":{"missingRecords":len(r["missingRecords"]),"extraFiles":len(r["extraFiles"]),"anomalies":len(r["anomalies"]),"duplicateCodes":len(r["duplicates"]),"unregisteredDirectories":len(r["unregisteredDirs"])},
            "missingRecords":r["missingRecords"],"extraFiles":r["extraFiles"],"anomalies":r["anomalies"],"duplicates":r["duplicates"],"unregisteredDirs":r["unregisteredDirs"],
            "status":r["status"],"statusText":r["statusText"],"complete":r["complete"],
        })

    return {
        "meta":{
            "generatedAt":generated_at,
            "query":scope.get("query","") or "（未指定，默认全部程序文件）",
            "queryReason":scope["reason"],
            "targets":[candidate_summary(t) for t in scope["targets"]],
            "targetCount":len(scope["targets"]),
            "sourceXlsx":checklist["sourcePath"],"sheetName":checklist["sheetName"],
            "diskRoot":disk["root"],"columnsRead":checklist["columnsRead"],
            "lastChecklistRow":checklist["lastDataRow"],
            "checklistStats":checklist["counts"],"diskStats":disk["stats"],
            "validation":options.get("validation"),
        },
        "summary":summary,"perTarget":target_results,"rowMarks":row_marks,
        "missingRecords":global_issues["missingRecords"],"extraFiles":global_issues["extraFiles"],
        "anomalies":global_issues["anomalies"],"unregisteredDirs":global_issues["unregisteredDirs"],
        "duplicates":global_issues["duplicates"],
    }

# ============================================================================
# 6. write_report
# ============================================================================

def _make_fill(argb):
    """作用：创建纯色填充对象（openpyxl PatternFill）。

    输入：argb —— ARGB 颜色串，如 "FFFFC7CE"。
    输出：PatternFill —— 可直接赋给 cell.fill 的实心填充。
    """
    return PatternFill(start_color=argb, end_color=argb, fill_type="solid")

def _set_cell_fill(cell, argb):
    """作用：给单元格设置背景填充色。

    输入：cell —— 目标单元格；argb —— ARGB 颜色串。
    输出：None —— 直接修改 cell.fill。
    """
    cell.fill = _make_fill(argb)

def _set_cell_font(cell, size=10, bold=False, color=None, name="微软雅黑"):
    """作用：统一设置单元格字体。

    输入：cell —— 目标单元格；size/bold/color/name —— 字号、加粗、字体颜色、字体名。
    输出：None —— 直接修改 cell.font。
    """
    cell.font = Font(name=name, size=size, bold=bold, color=color)

def _set_cell_align(cell, horizontal="left", vertical="center", wrap_text=True):
    """作用：统一设置单元格对齐与自动换行。

    输入：cell —— 目标单元格；horizontal/vertical —— 水平/垂直对齐；wrap_text —— 是否自动换行。
    输出：None —— 直接修改 cell.alignment。
    """
    cell.alignment = Alignment(horizontal=horizontal, vertical=vertical, wrap_text=wrap_text)

def _set_cell_border(cell, color=None):
    """作用：给单元格加细边框。

    输入：cell —— 目标单元格；color —— 边框颜色 ARGB，缺省用 CONFIG["colors"]["border"]。
    输出：None —— 直接修改 cell.border。
    """
    if color is None: color = CONFIG["colors"]["border"]
    side = Side(style="thin", color=color)
    cell.border = Border(top=side, left=side, bottom=side, right=side)

def _apply_row_marks(ws, row_marks):
    """作用：按 compare 算好的 rowMarks，在底表上批量标色（只上色，不改值）。

    输入：ws —— 底表工作表；row_marks —— compare 返回的 rowMarks（row/columns/color）。
    输出：None —— 直接修改 ws 单元格填充。
    """
    color_map = {"red":CONFIG["colors"]["red"],"yellow":CONFIG["colors"]["yellow"],"blue":CONFIG["colors"]["blue"]}
    for mark in row_marks:
        argb = color_map.get(mark["color"])
        if not argb: continue
        for col in mark["columns"]:
            _set_cell_fill(ws[f"{col}{mark['row']}"], argb)

def _merge_and_set(ws, range_str, row, value, style=None):
    """作用：在指定行合并指定列区间并写入值，同时套用样式。

    输入：ws —— 工作表；range_str —— 列区间如 "B:P" 或 "C"；row —— 行号；
          value —— 写入内容；style —— {fill, font, align, border} 样式字典。
    输出：cell —— 写入的起始单元格（合并失败/已合并时静默跳过）。
    """
    style = style or {}
    parts = range_str.split(":")
    start_col = parts[0]
    end_col = parts[1] if len(parts) > 1 else parts[0]
    full_range = f"{start_col}{row}:{end_col}{row}"
    if ":" in range_str:
        try:
            ws.merge_cells(full_range)
        except Exception as e:
            pass  # already merged
    cell = ws[f"{start_col}{row}"]
    cell.value = value
    if style.get("fill"): _set_cell_fill(cell, style["fill"])
    if style.get("font"): _set_cell_font(cell, **style["font"])
    if style.get("align"): _set_cell_align(cell, **style["align"])
    if style.get("border", True): _set_cell_border(cell)
    return cell

def _fill_row(ws, row, start_col, end_col, argb):
    """作用：把一行内连续列区间整块涂上同一背景色。

    输入：ws —— 工作表；row —— 行号；start_col/end_col —— 起始/结束列字母；argb —— 颜色。
    输出：None —— 直接修改单元格填充。
    """
    si = column_index_from_string(start_col)
    ei = column_index_from_string(end_col)
    for c in range(si, ei + 1):
        _set_cell_fill(ws.cell(row=row, column=c), argb)

def _append_report_section(ws, comparison, start_row=None):
    """作用：在底表末尾追加「补充区」——汇总、多余文件、未登记目录、其他异常、颜色说明。

    输入：ws —— 底表工作表；comparison —— compare 的完整返回；
          start_row —— 起始行，缺省取清单末行 + 2。
    输出：None —— 直接向 ws 写行、合并单元格、设样式；内部用 nonlocal_row 递增行指针。
    """
    summary = comparison["summary"]
    extra_files = comparison["extraFiles"]
    unregistered_dirs = comparison["unregisteredDirs"]
    anomalies = comparison["anomalies"]
    meta = comparison["meta"]
    row = start_row or (int(meta.get("lastChecklistRow") or 202) + 2)

    c = CONFIG["colors"]

    def title(text):
        """作用：旧版标题写入（已废弃，实际使用 _title）。

        输入：text —— 标题文本。输出：None。
        """
        _merge_and_set(ws, "B:P", row, text, {"fill":c["title"],"font":{"size":12,"bold":True,"color":"FFFFFFFF"},"align":{"horizontal":"left"}})
        ws.row_dimensions[row].height = 26
        nonlocal_row[0] += 1

    def sub_title(text, color=None):
        """作用：旧版分节小标题（已废弃，实际使用 _sub_title）。

        输入：text —— 标题文本；color —— 背景色。输出：None。
        """
        _merge_and_set(ws, "B:P", row, text, {"fill":color or c["label"],"font":{"size":11,"bold":True,"color":"FF1F4E79"},"align":{"horizontal":"left"}})
        ws.row_dimensions[row].height = 24
        nonlocal_row[0] += 1

    def meta_row(label, value):
        """作用：旧版「标签 + 值」行（已废弃，实际使用 _meta_row）。

        输入：label —— 左侧标签；value —— 右侧内容。输出：None。
        """
        _merge_and_set(ws, "B", row, label, {"fill":c["label"],"font":{"size":10,"bold":True},"align":{"horizontal":"center"}})
        _merge_and_set(ws, "C:P", row, value, {"fill":"FFFFFFFF","font":{"size":10},"align":{"horizontal":"left"}})
        ws.row_dimensions[row].height = 22
        nonlocal_row[0] += 1

    def header_row_fn(headers):
        """作用：旧版表头行（已废弃，实际使用 _header_row）。

        输入：headers —— 6 个表头文本。输出：None。
        """
        ranges = ["B","C","D:E","F:G","J:L","O:P"]
        for i, rng in enumerate(ranges):
            _merge_and_set(ws, rng, row, headers[i], {"fill":c["header"],"font":{"size":10,"bold":True,"color":"FFFFFFFF"},"align":{"horizontal":"center"}})
        ws.row_dimensions[row].height = 26
        nonlocal_row[0] += 1

    def data_row_fn(values, fill, height=30):
        """作用：旧版数据行（已废弃，实际使用 _data_row）。

        输入：values —— 6 个单元格值；fill —— 行底色；height —— 行高。输出：None。
        """
        ranges = ["B","C","D:E","F:G","J:L","O:P"]
        _fill_row(ws, row, "B", "P", fill)
        for i, rng in enumerate(ranges):
            _merge_and_set(ws, rng, row, values[i], {"font":{"size":9.5},"align":{"horizontal":"center" if i==0 else "left"}})
        ws.row_dimensions[row].height = height
        nonlocal_row[0] += 1

    nonlocal_row = [row]
    # patch closures to use nonlocal_row
    def _title(text):
        """作用：写一行标题（B:P 合并、深蓝底白字）。

        输入：text —— 标题文本。输出：None。
        """
        r = nonlocal_row[0]
        _merge_and_set(ws, "B:P", r, text, {"fill":c["title"],"font":{"size":12,"bold":True,"color":"FFFFFFFF"},"align":{"horizontal":"left"}})
        ws.row_dimensions[r].height = 26
        nonlocal_row[0] += 1
    def _sub_title(text, color=None):
        """作用：写一行分节小标题。

        输入：text —— 标题文本；color —— 背景色，缺省浅蓝标签色。输出：None。
        """
        r = nonlocal_row[0]
        _merge_and_set(ws, "B:P", r, text, {"fill":color or c["label"],"font":{"size":11,"bold":True,"color":"FF1F4E79"},"align":{"horizontal":"left"}})
        ws.row_dimensions[r].height = 24
        nonlocal_row[0] += 1
    def _meta_row(label, value):
        """作用：写一行「标签 + 值」（B 列标签、C:P 列值）。

        输入：label —— 左侧标签；value —— 右侧内容。输出：None。
        """
        r = nonlocal_row[0]
        _merge_and_set(ws, "B", r, label, {"fill":c["label"],"font":{"size":10,"bold":True},"align":{"horizontal":"center"}})
        _merge_and_set(ws, "C:P", r, value, {"fill":"FFFFFFFF","font":{"size":10},"align":{"horizontal":"left"}})
        ws.row_dimensions[r].height = 22
        nonlocal_row[0] += 1
    def _header_row(headers):
        """作用：写一行表格表头（B/C/D:E/F:G/J:L/O:P 六段合并）。

        输入：headers —— 6 个表头文本。输出：None。
        """
        r = nonlocal_row[0]
        ranges = ["B","C","D:E","F:G","J:L","O:P"]
        for i, rng in enumerate(ranges):
            _merge_and_set(ws, rng, r, headers[i], {"fill":c["header"],"font":{"size":10,"bold":True,"color":"FFFFFFFF"},"align":{"horizontal":"center"}})
        ws.row_dimensions[r].height = 26
        nonlocal_row[0] += 1
    def _data_row(values, fill, height=30):
        """作用：写一行表格数据（整行底色 + 六段合并写入）。

        输入：values —— 6 个单元格值；fill —— 行背景色；height —— 行高。输出：None。
        """
        r = nonlocal_row[0]
        ranges = ["B","C","D:E","F:G","J:L","O:P"]
        _fill_row(ws, r, "B", "P", fill)
        for i, rng in enumerate(ranges):
            _merge_and_set(ws, rng, r, values[i], {"font":{"size":9.5},"align":{"horizontal":"center" if i==0 else "left"}})
        ws.row_dimensions[r].height = height
        nonlocal_row[0] += 1
    def _blank():
        """作用：跳过一行做空行分隔。输入：无。输出：None（行指针 +1）。"""
        nonlocal_row[0] += 1

    _title("研发部体系文件齐全性核查报告（补充区）")
    _meta_row("清单", meta["sourceXlsx"])
    _meta_row("实盘", meta["diskRoot"])
    _meta_row("查询范围", meta["query"])
    _meta_row("生成时间", format_display_date(meta["generatedAt"]))
    _meta_row("口径", summary["completeBasis"])
    _blank()

    _sub_title("核查汇总")
    summary_rows = [
        ("总数", str(summary["total"]), "查询对象数（程序文件或作业文件）"),
        ("齐全", str(summary["complete"]), summary["completeBasis"]),
        ("缺失", str(summary["missing"]), "存在缺失记录的对象数"),
        ("多余", str(summary["extra"]), "存在多余文件的对象数"),
        ("异常", str(summary["anomaly"]), "存在异常项的对象数"),
    ]
    for label, value, note in summary_rows:
        r = nonlocal_row[0]
        _merge_and_set(ws, "B", r, label, {"fill":c["label"],"font":{"size":10,"bold":True},"align":{"horizontal":"center"}})
        _merge_and_set(ws, "C", r, value, {"fill":"FFFFFFFF","font":{"size":10,"bold":True},"align":{"horizontal":"center"}})
        _merge_and_set(ws, "D:P", r, note, {"fill":"FFFFFFFF","font":{"size":9.5},"align":{"horizontal":"left"}})
        ws.row_dimensions[r].height = 22
        nonlocal_row[0] += 1
    r = nonlocal_row[0]
    detail_val = f"缺失记录 {summary['counts']['missingRecords']} · 多余文件 {summary['counts']['extraFiles']} · 异常项 {summary['counts']['anomalies']} · 未登记作业目录 {summary['counts']['unregisteredDirectories']}"
    detail_note = f"重复编号 {summary['counts']['duplicateCodes']} · 正文缺失 {summary['counts']['bodyMissing']} · 作业目录缺失 {summary['counts']['jobMissing']}"
    _merge_and_set(ws, "B", r, "明细", {"fill":c["label"],"font":{"size":10,"bold":True},"align":{"horizontal":"center"}})
    _merge_and_set(ws, "C:P", r, f"{detail_val}；{detail_note}", {"fill":"FFFFFFFF","font":{"size":9.5},"align":{"horizontal":"left"}})
    ws.row_dimensions[r].height = 30
    nonlocal_row[0] += 1
    _blank()

    if extra_files:
        _sub_title(f"多余文件（黄）— {len(extra_files)} 个（盘上有、清单未登记）")
        _header_row(["序号","类别","所属程序文件","所属作业文件","相对路径","文件名 / 说明"])
        for i, item in enumerate(extra_files):
            _data_row([i+1, item["kind"], item["programLabel"], item.get("jobLabel") or "—（程序直属）", item["relativePath"], item["file"]], c["yellow"], 30)
        _blank()

    if unregistered_dirs:
        _sub_title(f"未登记作业文件目录（蓝）— {len(unregistered_dirs)} 处（内部文件不重复计入普通多余）")
        _header_row(["序号","类别","所属程序文件","目录名","相对路径","内含文件"])
        for i, item in enumerate(unregistered_dirs):
            files_text = f"内含 {item['fileCount']} 个文件：{'；'.join(f['name'] for f in item['files'])}" if item.get("files") else "空目录"
            _data_row([i+1, "未登记作业目录", item["programLabel"], item["name"], item["relativePath"], files_text], c["blue"], 70 if item.get("files") and len(item["files"]) > 8 else 38)
        _blank()

    other_anomalies = [a for a in anomalies if a["kind"] != "unregistered_job_dir"]
    if other_anomalies:
        _sub_title(f"其他异常（蓝）— {len(other_anomalies)} 项（正文缺失 / 重复正本 / 层级异常等）")
        _header_row(["序号","类别","所属程序文件","所属作业文件","涉及路径","说明"])
        for i, item in enumerate(other_anomalies):
            paths = "；".join(item.get("paths") or []) if item.get("paths") else "—"
            _data_row([i+1, anomaly_kind_label(item["kind"]), item["programLabel"], item.get("jobLabel") or "—（程序直属）", paths, item["message"]], c["blue"], 42 if item.get("paths") and len(item["paths"]) > 1 else 30)
        _blank()

    _sub_title("颜色说明")
    legend = [
        (c["red"], "红色：缺失记录", "清单有登记、盘上未找到。底表 O / P / Q 列标红。"),
        (c["yellow"], "黄色：多余文件", "盘上有、清单未登记。在本补充区按文件逐条标黄。"),
        (c["blue"], "蓝色：异常", "正文缺失 / 重复正本 / 层级异常 / 未登记作业目录。底表对应 E / F 或 J / K 或 O / P / Q 列标蓝，补充区同色。"),
    ]
    for color, label, text in legend:
        r = nonlocal_row[0]
        swatch = ws[f"B{r}"]
        swatch.value = ""
        _set_cell_fill(swatch, color)
        _set_cell_border(swatch)
        ws.row_dimensions[r].height = 22
        _merge_and_set(ws, "C:P", r, f"{label}  {text}", {"fill":"FFFFFFFF","font":{"size":10},"align":{"horizontal":"left"}})
        nonlocal_row[0] += 1
    _blank()
    r = nonlocal_row[0]
    _merge_and_set(ws, "B:P", r, "说明：本报告只呈现 compare 的判定结果，不重新判定；原清单文件未被修改。未登记作业目录内部文件只在该目录行列出，不重复计入普通多余。", {"fill":"FFFFFFFF","font":{"size":9,"bold":False,"color":"FF666666"},"align":{"horizontal":"left"},"border":False})
    ws.row_dimensions[r].height = 30


def _build_markdown(comparison):
    """作用：把比对结果渲染成 Markdown 报告文本（汇总 + 逐对象明细 + 颜色说明）。

    输入：comparison —— compare 的完整返回。
    输出：str —— 完整 Markdown 文本（用换行连接，供直接写文件）。
    """
    summary, meta, per_target = comparison["summary"], comparison["meta"], comparison["perTarget"]
    lines = []
    lines.append("# 研发部体系文件齐全性核查报告")
    lines.append("")
    lines.append(f"- **清单**：{meta['sourceXlsx']} →「{meta['sheetName']}」{meta['columnsRead']}")
    lines.append(f"- **实盘**：{meta['diskRoot']}")
    lines.append(f"- **查询范围**：{meta['query']}")
    lines.append(f"- **生成时间**：{format_display_date(meta['generatedAt'])}")
    lines.append(f"- **口径**：{summary['completeBasis']}")
    lines.append("")
    lines.append("## 汇总")
    lines.append("")
    lines.append("| 项目 | 数量 |")
    lines.append("|---|---:|")
    lines.append(f"| 查询对象总数 | {summary['total']} |")
    lines.append(f"| 齐全 | {summary['complete']} |")
    lines.append(f"| 有缺失 | {summary['missing']} |")
    lines.append(f"| 有多余 | {summary['extra']} |")
    lines.append(f"| 有异常 | {summary['anomaly']} |")
    lines.append("")
    cnt = summary["counts"]
    lines.append(f"**明细计数**：缺失记录 {cnt['missingRecords']} 个；多余文件 {cnt['extraFiles']} 个；异常项 {cnt['anomalies']} 项；未登记作业目录 {cnt['unregisteredDirectories']} 处；重复编号 {cnt['duplicateCodes']} 个；正文缺失 {cnt['bodyMissing']} 个；作业目录缺失 {cnt['jobMissing']} 个。")
    lines.append("")
    lines.append(f"> 齐全 = 无缺失记录、无多余文件、无异常项。仅登记记录无缺失的对象数（registeredComplete）为 {summary['registeredComplete']}，其中仍可能有多余文件或其他异常，不等同于齐全对象数。")
    lines.append("")
    lines.append("## 逐对象明细")
    lines.append("")
    for t in per_target:
        icon = "✅" if t["complete"] else ("❌" if "missing" in t["status"] else "⚠️")
        lines.append(f"### {icon} {t['code']} {t['name']}（Excel 行 {t['row']}）")
        lines.append("")
        lines.append(f"- 对象类型：{'程序文件' if t['type']=='program' else '作业文件'}")
        lines.append(f"- 所属程序：{t['programCode']} {t.get('programName','')}")
        if t["type"] == "job":
            lines.append(f"- 所属作业：{t['jobCode']} {t.get('jobName','')}")
        status_suffix = '' if t['status']=='complete' else f"（{t['status']}）"
        lines.append(f"- 状态：{t['statusText']}{status_suffix}")
        lines.append(f"- 预期：直属记录 {t['expected']['directRecords']} 个；作业下记录 {t['expected']['jobRecords']} 个；作业文件 {t['expected']['jobs']} 个")
        if t.get("programFolderPath"): lines.append(f"- 程序目录：{t['programFolderPath']}")
        if t.get("jobFolderPaths"): lines.append(f"- 作业目录：{' / '.join(t['jobFolderPaths'])}")
        lines.append("")
        if t["missingRecords"]:
            lines.append(f"#### ❌ 缺失记录（{len(t['missingRecords'])}）")
            lines.append("")
            lines.append("| 编号 | 名称 | 行号 | 类型 |")
            lines.append("|---|---|---:|---|")
            for item in t["missingRecords"]:
                lines.append(f"| {md_cell(item['code'])} | {md_cell(item['name'])} | {item['row']} | {'作业下记录' if item['ownerType']=='job' else '程序直属记录'} |")
            lines.append("")
        if t["extraFiles"]:
            lines.append(f"#### ➕ 多余文件（{len(t['extraFiles'])}）")
            lines.append("")
            lines.append("| 类别 | 相对路径 | 文件名 |")
            lines.append("|---|---|---|")
            for item in t["extraFiles"]:
                lines.append(f"| {md_cell(item['kind'])} | {md_cell(item['relativePath'])} | {md_cell(item['file'])} |")
            lines.append("")
        if t["anomalies"]:
            lines.append(f"#### ⚠️ 异常（{len(t['anomalies'])}）")
            lines.append("")
            for item in t["anomalies"]:
                if item["kind"] == "unregistered_job_dir":
                    lines.append(f"- **[未登记作业文件] {md_cell(item['relativePath'])}**（{item['fileCount']} 个文件，内部文件不重复计入普通多余）")
                    for f in item.get("files",[]):
                        lines.append(f"  - {md_cell(f['relativePath'])}")
                else:
                    lines.append(f"- **{anomaly_kind_label(item['kind'])}**：{md_cell(item['message'])}")
                    if item.get("code"): lines.append(f"  - 编号：{md_cell(item['code'])}{'（Excel 行 ' + str(item['row']) + '）' if item.get('row') else ''}")
                    if item.get("paths"): lines.append(f"  - 路径：{' / '.join(md_cell(p) for p in item['paths'])}")
            lines.append("")
        if t["duplicates"]:
            lines.append(f"#### ⚠️ 重复正本（{len(t['duplicates'])}）")
            lines.append("")
            for item in t["duplicates"]:
                lines.append(f"- {md_cell(item['code'])}：{' / '.join(md_cell(p) for p in item['paths'])}")
            lines.append("")
    lines.append("## 颜色说明")
    lines.append("")
    lines.append("- 红色：缺失记录，底表 O / P / Q 列。")
    lines.append("- 黄色：多余文件，报告补充区逐条标黄。")
    lines.append("- 蓝色：正文缺失、重复正本、层级异常、未登记作业目录；底表对应 E / F 或 J / K 或 O / P / Q 列，补充区同色。")
    lines.append("")
    lines.append("> 本报告只呈现 compare 结果，不重新判定；原清单未被覆盖。")
    lines.append("")
    return "\n".join(lines)


def _resolve_output_paths(comparison, options=None):
    """作用：确定 XLSX / Markdown / JSON 三份输出的路径，并做防覆盖保护。

    输入：comparison —— compare 的返回（用于取清单路径、时间）；
          options —— dict，可含 "out"（输出目录或 .xlsx 文件路径，缺省当前目录）。
    输出：dict —— {outDir, xlsxPath, markdownPath, jsonPath}；
            任一产物重名自动加 -1/-2 后缀；若指向原始清单（包括符号链接）则抛异常。
    """
    options = options or {}
    output = options.get("out") or os.getcwd()
    output = os.path.abspath(output)
    if re.search(r"\.xlsx$", output, re.IGNORECASE):
        xlsx_path = output
        output = os.path.dirname(output)
    else:
        stamp = format_timestamp(_dt.datetime.now())
        xlsx_path = os.path.join(output, f"研发部体系文件齐全性检查报告-{stamp}.xlsx")
    os.makedirs(output, exist_ok=True)
    if os.path.realpath(xlsx_path) == os.path.realpath(comparison["meta"]["sourceXlsx"]):
        raise ValueError("输出路径不能覆盖原始清单，请换一个 --out 目录或文件名。")
    # 三份产物作为一组避让重名，避免 Excel 已移走时覆盖留下的 Markdown/JSON。
    base_path = os.path.splitext(xlsx_path)[0]
    candidate = base_path
    suffix = 1
    while any(os.path.lexists(candidate + ext) for ext in (".xlsx", ".md", ".json")):
        candidate = f"{base_path}-{suffix}"
        suffix += 1
    xlsx_path = candidate + ".xlsx"
    base = os.path.splitext(os.path.basename(xlsx_path))[0]
    return {
        "outDir": os.path.dirname(xlsx_path),
        "xlsxPath": xlsx_path,
        "markdownPath": os.path.join(os.path.dirname(xlsx_path), f"{base}.md"),
        "jsonPath": os.path.join(os.path.dirname(xlsx_path), f"{base}.json"),
    }


def write_report(comparison, options=None):
    """作用：生成交付物。只读取 comparison 中已经算好的问题，不再重新判定。

    输入：comparison —— compare 的完整返回（必须有 meta 与 summary）；
          options —— dict，可含 "out"（输出目录或 .xlsx 路径）。
    输出：dict —— {xlsxPath, markdownPath, jsonPath, summary, counts}；
            产物：标色底表 xlsx（底表末尾追加补充区）+ Markdown 报告 + 原始结果 JSON。
            不含 meta/summary 时抛 ValueError。
    """
    options = options or {}
    if not comparison or not comparison.get("meta") or not comparison.get("summary"):
        raise ValueError("write_report 需要 compare 返回的完整比对结果。")
    paths = _resolve_output_paths(comparison, options)

    wb = openpyxl.load_workbook(comparison["meta"]["sourceXlsx"])
    sheet_name = comparison["meta"].get("sheetName", CONFIG["sheet_name"])
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"底表中未找到「{sheet_name}」工作表。")
    ws = wb[sheet_name]

    _apply_row_marks(ws, comparison.get("rowMarks", []))
    merge_max_row = 0
    for mr in ws.merged_cells.ranges:
        if mr.max_row > merge_max_row:
            merge_max_row = mr.max_row
    start_row = max(int(comparison["meta"].get("lastChecklistRow") or 0), merge_max_row) + 2
    _append_report_section(ws, comparison, start_row)

    wb.save(paths["xlsxPath"])

    with open(paths["markdownPath"], "w", encoding="utf-8") as f:
        f.write(_build_markdown(comparison))
    with open(paths["jsonPath"], "w", encoding="utf-8") as f:
        json.dump(comparison, f, ensure_ascii=False, indent=2, default=str)

    return {
        "xlsxPath": paths["xlsxPath"],
        "markdownPath": paths["markdownPath"],
        "jsonPath": paths["jsonPath"],
        "summary": comparison["summary"],
        "counts": comparison["summary"]["counts"],
    }

# ============================================================================
# main
# ============================================================================

def terminal_text(message, tone, *, stream=None, mode="auto"):
    """仅给终端的状态标签上色，保留重定向输出的纯文本。"""
    stream = sys.stdout if stream is None else stream
    automatic = stream.isatty() and "NO_COLOR" not in os.environ and os.environ.get("TERM") != "dumb"
    if mode != "always" and (mode != "auto" or not automatic):
        return message
    colors = {"info":"1;36", "success":"1;32", "warning":"1;33", "error":"1;31"}
    return f"\033[{colors[tone]}m{message}\033[0m"


def _usage():
    """作用：返回命令行帮助/用法说明文本。

    输入：无。
    输出：str —— 用法与查询示例全文。
    """
    return (
        "用法：\n"
        "  python check-records.py --xlsx \"<清单.xlsx>\" --disk \"<实盘根目录>\"\n"
        "    [--query \"<范围>\"] [--out \"<输出目录或.xlsx>\"]\n"
        "    [--multi] [--verbose] [--allow-scope-mismatch] [--color auto|always|never]\n"
        "\n"
        "查询示例：\n"
        "  （不传 --query）                默认全部程序文件\n"
        "  --query \"全部程序文件\"\n"
        "  --query \"全部作业文件\"\n"
        "  --query \"R&D03\"\n"
        "  --query \"R&D03-C02\"\n"
        "  --query \"R&D03,R&D13\"\n"
        "  --query \"产品设计 程序文件\"\n"
        "\n"
        "说明：记录编号不作为查询入口；单对象名称命中多个时返回候选。"
    )


def _print_resolve_failure(scope, color="auto"):
    """作用：当查询解析失败时，把原因、候选对象或改查建议打印到 stderr。

    输入：scope —— resolve_targets 的返回（ok 为 False）。
    输出：None —— 仅向 stderr 打印：记录编号误用 / 歧义候选 / 零命中原因 + 用法。
    """
    def heading(message):
        print(terminal_text(message, "error", stream=sys.stderr, mode=color), file=sys.stderr)

    if scope["reason"] == "record_not_allowed":
        heading("查询条件包含记录文件编号，记录编号不作为查询入口。")
        for item in scope.get("recordSuggestions", []):
            print(f"- {item['code']}：{item['message']}", file=sys.stderr)
            if item.get("suggestion"):
                print(f"  建议查询：{item['suggestion']['code']} {item['suggestion']['name']}（Excel 行 {item['suggestion']['row']}）", file=sys.stderr)
    elif scope["reason"] == "ambiguous":
        heading("单对象查询存在歧义，返回候选对象。请用完整编号或更具体的名称重试：")
        for cand in scope["candidates"]:
            print(f"- [{'程序' if cand['type']=='program' else '作业'}] {cand['code']} {cand['name']}（Excel 行 {cand['row']}{'；所属程序 ' + cand['programCode'] if cand.get('jobCode') else ''}）", file=sys.stderr)
    else:
        if scope["targets"]:
            heading("查询条件未全部解析，未开始核查。请核对以下词条：")
        else:
            heading("查询零命中，未扩大为全部范围。请核对编号或名称：")
        for item in scope["unresolved"]:
            print(f"- {item['term']}：{item['message']}", file=sys.stderr)
    print("", file=sys.stderr)
    print(_usage(), file=sys.stderr)


def _print_passed_validation(validation, verbose, color="auto"):
    """作用：在口径校验通过后，打印告警及（verbose 时）逐项检查明细。

    输入：validation —— validate_scope 的返回；verbose —— 是否输出逐项检查。
    输出：None —— 仅打印到 stdout。
    """
    if validation["warnings"]:
        print(terminal_text("口径告警：", "warning", mode=color))
        for w in validation["warnings"]:
            print(f"- {w}")
    if verbose and validation["checks"]:
        print(terminal_text("口径检查：", "info", mode=color))
        for check in validation["checks"]:
            status = terminal_text("通过" if check["ok"] else "未通过", "success" if check["ok"] else "error", mode=color)
            print(f"- {status}：{check['name']} — {check['detail']}")


def _print_short_summary(comparison, outputs, verbose, color="auto"):
    """作用：在终端打印核查结果摘要（列表默认各截前 8 条，verbose 时全量）。

    输入：comparison —— compare 的返回；outputs —— write_report 的返回（产物路径）；
          verbose —— 是否完整列出。
    输出：None —— 仅打印：汇总数字、缺失/多余/异常条目、三份产物路径。
    """
    summary = comparison["summary"]
    print("")
    tone = "success" if summary["total"] == summary["complete"] else "warning"
    print(terminal_text("研发部体系文件齐全性核查完成。", tone, mode=color))
    print(f"查询范围：{comparison['meta']['query']}")
    print(f"汇总：总数 {summary['total']} · 齐全 {summary['complete']} · 缺失 {summary['missing']} · 多余 {summary['extra']} · 异常 {summary['anomaly']}")
    print(f"明细：缺失记录 {summary['counts']['missingRecords']} · 多余文件 {summary['counts']['extraFiles']} · 异常项 {summary['counts']['anomalies']} · 未登记作业目录 {summary['counts']['unregisteredDirectories']} · 重复编号 {summary['counts']['duplicateCodes']}")
    limit = 999999 if verbose else 8
    missing = comparison["missingRecords"][:limit]
    if missing:
        print(terminal_text("缺失记录：", "error", mode=color))
        for item in missing:
            print(f"- {item['code']} {item['name']}（Excel 行 {item['row']}；所属程序 {item['programLabel']}{'；所属作业 ' + item['jobLabel'] if item.get('jobLabel') else ''}）")
        if not verbose and len(comparison["missingRecords"]) > limit:
            print(f"- ……另有 {len(comparison['missingRecords']) - limit} 条，见 Markdown / JSON。")
    extras = comparison["extraFiles"][:limit]
    if extras:
        print(terminal_text("多余文件：", "warning", mode=color))
        for item in extras:
            print(f"- [{item['kind']}] {item['relativePath']}")
        if not verbose and len(comparison["extraFiles"]) > limit:
            print(f"- ……另有 {len(comparison['extraFiles']) - limit} 条，见 Markdown / JSON。")
    anomalies = comparison["anomalies"][:limit]
    if anomalies:
        print(terminal_text("异常：", "warning", mode=color))
        for item in anomalies:
            if item["kind"] == "unregistered_job_dir":
                print(f"- [未登记作业目录] {item['relativePath']}（{item['fileCount']} 个文件）")
            else:
                print(f"- [{anomaly_kind_label(item['kind'])}] {item.get('code','')} {item['message']}")
        if not verbose and len(comparison["anomalies"]) > limit:
            print(f"- ……另有 {len(comparison['anomalies']) - limit} 条，见 Markdown / JSON。")
    print("")
    print(f"XLSX：{outputs['xlsxPath']}")
    print(f"Markdown：{outputs['markdownPath']}")
    print(f"JSON：{outputs['jsonPath']}")


def main(argv=None):
    """作用：命令行入口 —— 串起六个步骤并映射退出码。

    输入：argv —— 参数列表，缺省取 sys.argv[1:]；支持 --xlsx/--disk/--query/--out/
          --multi/--verbose/--allow-scope-mismatch/--color/-h。
    输出：int —— 退出码：0 成功；1 清单读取或报告生成失败；2 查询解析失败；3 口径校验阻断。
          成功时打印摘要并写出 XLSX/Markdown/JSON。
    """
    if argv is None:
        argv = sys.argv[1:]
    import argparse
    parser = argparse.ArgumentParser(add_help=False)
    parser.add_argument("--xlsx", default=None)
    parser.add_argument("--disk", default=None)
    parser.add_argument("--query", default=None)
    parser.add_argument("--out", default=None)
    parser.add_argument("--multi", action="store_true")
    parser.add_argument("--verbose", action="store_true")
    parser.add_argument("--allow-scope-mismatch", action="store_true", dest="allow_scope_mismatch")
    parser.add_argument("--color", choices=("auto", "always", "never"), default="auto")
    parser.add_argument("-h", "--help", action="store_true")
    args = parser.parse_args(argv)

    if args.help:
        print(_usage())
        return 0

    def error(message):
        print(terminal_text(message, "error", stream=sys.stderr, mode=args.color), file=sys.stderr)

    xlsx_path = os.path.abspath(args.xlsx or DEFAULT_XLSX)
    disk_root = os.path.abspath(args.disk) if args.disk else ""
    if not disk_root:
        error("缺少 --disk 实盘根目录。")
        print("", file=sys.stderr)
        print(_usage(), file=sys.stderr)
        return 1

    query = args.query or ""
    out = args.out if args.out else os.getcwd()
    allow_multiple = bool(args.multi)
    verbose = bool(args.verbose)
    allow_scope_mismatch = bool(args.allow_scope_mismatch)

    # 1. 读取清单
    try:
        checklist = load_checklist(xlsx_path, {"sheetName": CONFIG["sheet_name"]})
    except Exception as e:
        error(f"清单读取失败：{e}")
        return 1
    if any(w["severity"] == "error" for w in checklist["warnings"]):
        error("清单存在结构错误，已停止：")
        for w in checklist["warnings"]:
            if w["severity"] == "error":
                print(f"- {w['message']}", file=sys.stderr)
        return 1

    # 2. 解析查询范围
    scope = resolve_targets(checklist, query, {"allowMultiple": allow_multiple})
    if not scope["ok"]:
        _print_resolve_failure(scope, args.color)
        return 2

    # 3. 扫描实盘
    disk = scan_disk(disk_root, scope, {"allowScopeMismatch": allow_scope_mismatch})

    # 4. 校验口径
    validation = validate_scope(checklist, disk, scope, {"allowProgramSetMismatch": allow_scope_mismatch})
    if not validation["ok"]:
        error("口径校验未通过，已停止生成报告：")
        for reason in validation["blocking"]:
            print(f"- {reason}", file=sys.stderr)
        for check in validation["checks"]:
            if not check["ok"]:
                print(f"  未通过项：{check['name']} — {check['detail']}", file=sys.stderr)
        if disk["wrapperHints"]:
            print("可尝试的实盘根目录：", file=sys.stderr)
            for hint in disk["wrapperHints"]:
                print(f"- {hint['candidateRoot']}", file=sys.stderr)
        return 3
    _print_passed_validation(validation, verbose, args.color)

    # 5. 判定差异
    comparison = compare(checklist, disk, scope, {"validation": validation})

    # 6. 生成报告
    try:
        outputs = write_report(comparison, {"out": out})
    except Exception as e:
        error(f"报告生成失败：{e}")
        return 1

    _print_short_summary(comparison, outputs, verbose, args.color)
    return 0


if __name__ == "__main__":
    sys.exit(main())
