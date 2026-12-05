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
  write_report     同一份比对结果 -> 标色底表及分类明细 XLSX + JSON

函数速查（每个函数均有 docstring 说明「作用 / 输入 / 输出」）：
  通用工具：cell_text、normalize_code、parse_canonical_code、extract_code_info、
            normalize_name、is_body_file、ignored_reason、to_posix、join_rel、
            is_under_relative_path、format_timestamp、format_display_date、
            make_issue_id、sort_by_row_key、sort_targets_key、anomaly_kind_label
  1 读清单：load_checklist（内部 push_warning）
  2 定范围：make_program_target、make_job_target、target_key、split_query_terms、
            clean_query_term、type_hint_from_term、candidate_summary、_sorted_targets、
            resolve_targets（内部 add_target、fail_ambiguous）
  3 扫磁盘：scan_disk（内部 read_dir、scan_program_folder、walk）
  4 校验口径：validate_scope（内部 add_check）
  5 定差异：empty_target_result、_add_anomaly、_make_path_list、_make_program_label、
            _make_job_label、compare（内部 add_row_mark、job_label_for_code、job_for_file、
            evaluate_record、evaluate_body、classify_extra、update_target_status）
  6 出报告：_make_fill、_set_cell_fill、_set_cell_font、_set_cell_align、
            _apply_row_marks、_report_issue_rows、_write_issue_sheet、
            _resolve_output_paths、write_report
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
    "sheet_name": "研发部",
    "header_row": 4,
    "data_start_row": 5,
    "columns": ["B","C","D","E","F","G","H","I","J","K","L","M","N","O","P","Q"],
    "colors": {
        "red": "FFFFC7CE", "yellow": "FFFFEB9C", "purple": "FFD9B3FF",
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

def normalize_code(value):
    """作用：把编号统一到一种规范写法，避免全角/空格/破折号差异导致比对失败。

    输入：value —— 任意来源的编号文本（单元格、文件名、查询串）。
    输出：str —— NFKC 归一化 → 转大写 → 去掉 &／＆／空白／《》 → 统一破折号为 "-"；
                   能匹配 Q-MH-B-RDxxx(-Cxxx)(-Dxxx) 时重排为 "Q-MH-B-RD3-C2-D5"（去前导 0），
                   匹配不上则返回清洗后的原文。
    """
    if value is None: return ""
    text = unicodedata.normalize("NFKC", str(value)).upper()
    text = text.replace("&","").replace("＆","")
    text = re.sub(r"[\s\u00A0]+", "", text)
    text = re.sub(r"[‐‑‒–—－]", "-", text)
    text = text.replace("《","").replace("》","")
    m = re.match(r"^Q-MH-B-RD(\d{1,3})(?:-C(\d{1,3}))?(?:-D(\d{1,3}))?$", text)
    if not m: return text
    r = f"Q-MH-B-RD{int(m.group(1))}"
    if m.group(2) is not None: r += f"-C{int(m.group(2))}"
    if m.group(3) is not None: r += f"-D{int(m.group(3))}"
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
    pn = int(m.group(1))
    jn = int(m.group(3)) if m.group(3) is not None else None
    rn = int(m.group(5)) if m.group(5) is not None else None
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
    text = unicodedata.normalize("NFKC", str(value))
    m = re.search(r"Q-MH-B\s*-\s*R\s*[&＆]?\s*D\s*\d{1,3}(?:\s*-\s*C\s*\d{1,3})?(?:\s*-\s*D\s*\d{1,3})?", text, re.IGNORECASE)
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
        term = clean_query_term(hint_text)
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

        record_short = re.match(r"^(?:Q-MH-B[-\s]*)?R[&＆]?D\s*0*(\d{1,3})(?:\s*-\s*C\s*0*(\d{1,3}))?\s*-\s*D\s*0*(\d{1,3})$", term, re.IGNORECASE)
        if record_short:
            canonical = normalize_code(f"Q-MH-B-RD{record_short.group(1)}" + (f"-C{record_short.group(2)}" if record_short.group(2) else "") + f"-D{record_short.group(3)}")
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

        short_match = re.match(r"^(?:Q-MH-B[-\s]*)?R[&＆]?D\s*0*(\d{1,3})(?:\s*-\s*C\s*0*(\d{1,3}))?$", term, re.IGNORECASE)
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

        c_only = re.match(r"^C\s*0*(\d{1,3})$", term, re.IGNORECASE)
        if c_only:
            jn = int(c_only.group(1))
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

    result["rootEntries"] = [{"name":e.name,"kind":"dir" if e.is_dir() else ("file" if e.is_file() else "other")} for e in root_entries]

    def read_dir(abs_dir, rel_dir="."):
        """作用：安全读目录，失败时记录 readErrors 而不中断扫描。

        输入：abs_dir —— 绝对路径；rel_dir —— 用于报错的相对路径。
        输出：list[os.DirEntry] —— 目录项列表，读取失败返回空列表。
        """
        try: return list(os.scandir(abs_dir))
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

        def walk(dir_abs, rel_from_prog, depth):
            """作用：递归遍历子目录，把文件/目录记入 folder 与 result（相对路径以程序目录为基准）。

            输入：dir_abs —— 当前绝对路径；rel_from_prog —— 相对程序目录的路径（根为 ""）；
                  depth —— 层级深度（0 为程序目录直属）。
            输出：None —— 副作用写入索引；忽略文件进 ignored，符号链接进 skippedSymlinks。
            """
            entries = read_dir(dir_abs, rel_from_prog or folder_rel)
            for entry in entries:
                entry_abs = os.path.join(dir_abs, entry.name)
                entry_from_prog = join_rel(rel_from_prog, entry.name) if rel_from_prog else entry.name
                entry_rel = join_rel(folder_rel, entry_from_prog)
                if entry.is_file(follow_symlinks=False):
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
                elif entry.is_dir(follow_symlinks=False):
                    dir_rel = join_rel(folder_rel, rel_from_prog) if rel_from_prog else folder_rel
                    d = {
                        "name":entry.name,"relativePath":entry_rel,"absPath":entry_abs,
                        "programRelPath":folder["relPath"],"programRelativePath":entry_from_prog,
                        "parentRelativePath":(os.path.dirname(dir_rel) if dir_rel != folder_rel else folder_rel),
                        "depth":depth+1,"codeInfo":extract_code_info(entry.name),
                    }
                    folder["dirs"].append(d)
                    if depth == 0: folder["directDirs"].append(d)
                    result["allDirs"].append(d)
                    result["stats"]["directories"] += 1
                    walk(entry_abs, entry_from_prog, depth+1)
                elif entry.is_symlink():
                    result["skippedSymlinks"].append({"name":entry.name,"relativePath":entry_rel,"absPath":entry_abs,"reason":"符号链接未跟随"})

        walk(folder_abs, "", 0)
        result["programFolders"].append(folder)
        result["stats"]["programFolders"] += 1
        result["programFoldersByCode"].setdefault(folder["code"], []).append(folder)

    for entry in root_entries:
        entry_abs = os.path.join(absolute_root, entry.name)
        if entry.is_file(follow_symlinks=False):
            result["rootFiles"].append({"name":entry.name,"relativePath":entry.name,"absPath":entry_abs,"ignoredReason":ignored_reason(entry.name)})
            result["stats"]["rootFiles"] += 1
            continue
        if not entry.is_dir(follow_symlinks=False): continue
        ci = extract_code_info(entry.name)
        if ci and ci["kind"] == "program":
            scan_program_folder(entry)
        else:
            result["rootOtherDirs"].append({"name":entry.name,"relativePath":entry.name,"absPath":entry_abs,"codeInfo":ci,"ignoredReason":ignored_reason(entry.name)})

    if not result["programFolders"] and result["rootOtherDirs"]:
        for od in result["rootOtherDirs"]:
            child_entries = read_dir(od["absPath"], od["relativePath"])
            prog_children = [{"name":e.name,"codeInfo":extract_code_info(e.name)} for e in child_entries if e.is_dir() and extract_code_info(e.name) and extract_code_info(e.name)["kind"]=="program"]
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
        dup_text = '；'.join(f"{item['code']}（{' / '.join(item['folders'])}）" for item in dup_pf)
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

    if not scope["targets"]:
        blocking.append("查询范围为空，未找到明确对象。")
        add_check("查询范围", False, "0 个对象")
    else:
        add_check("查询范围", True, f"{len(scope['targets'])} 个对象")
        for t in scope["targets"]:
            if t["type"] == "program":
                if t["canonicalCode"] not in checklist["programByCode"]:
                    blocking.append(f"查询对象不在清单中：{t['code']}")
            elif t["canonicalCode"] not in checklist["jobByCode"]:
                blocking.append(f"查询作业对象不在清单中：{t['code']}")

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
              color —— "red"/"yellow"/"purple"；reason —— 中文原因；target —— 所属对象（可 None）。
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

    def evaluate_record(record, files, expected_parents, result):
        """作用：判定单条记录是否缺失、是否放错目录、是否重复。

        输入：record —— 清单里的一条记录；files —— 参与比对的盘上文件（已排除未登记目录）；
              expected_parents —— 该记录应所在的目录相对路径列表；result —— 对象结果 dict。
        输出：None —— 写入 result["missingRecords"]/anomalies/duplicates，并登记底表标色。
        """
        found = [f for f in files if f.get("codeInfo") and f["codeInfo"]["canonical"]==record["code"]]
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
                "markColumns":["O","P","Q"],"markColor":"purple"})
            add_row_mark(record["row"],["O","P","Q"],"purple","记录层级异常",result)
        if len(found) > 1:
            result["duplicates"].append({"kind":"record_duplicate","code":record["rawCode"],"canonicalCode":record["code"],"name":record["name"],"row":record["row"],"paths":_make_path_list(found)})
            _add_anomaly(result,{"kind":"record_duplicate","type":"anomaly",
                "code":record["rawCode"],"canonicalCode":record["code"],"name":record["name"],
                "row":record["row"],"ownerType":record["ownerType"],
                "programCode":result["programCode"],"programName":result["programName"],
                "jobCode":record["jobCode"],"jobName":record.get("jobName",""),
                "paths":_make_path_list(found),
                "message":f"同一编号存在 {len(found)} 个正本文件。",
                "markColumns":["O","P","Q"],"markColor":"purple"})
            add_row_mark(record["row"],["O","P","Q"],"purple","重复正本",result)

    def evaluate_body(kind, item, files, folder_rel_paths, result):
        """作用：判定程序/作业正文（.doc/.docx/.pdf）是否缺失、放错目录、重复。

        输入：kind —— "program"/"job"；item —— 对应的程序或作业条目；
              files —— 参与比对的盘上文件；folder_rel_paths —— 正文应所在的目录相对路径列表；
              result —— 对象结果 dict。
        输出：None —— 写入 result["anomalies"]/duplicates，并按 E/F 或 J/K 列登记标色。
        """
        body_files = [f for f in files if f.get("codeInfo") and f["codeInfo"]["canonical"]==item["code"] and is_body_file(f["name"])]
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
                "markColumns":mc,"markColor":"red"})
            add_row_mark(item["row"],mc,"red","程序文件正文缺失" if kind=="program" else "作业文件正文缺失",result)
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
                    "markColumns":mc,"markColor":"purple"})
                add_row_mark(item["row"],mc,"purple","重复正文正本",result)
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
                    "markColumns":mc,"markColor":"purple"})
                add_row_mark(item["row"],mc,"purple","正文位置异常",result)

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
                "markColumns":["E","F"],"markColor":"red"})
            if target["type"]=="program":
                add_row_mark(target["row"],["E","F"],"red","程序文件夹缺失",target)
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
                    "markColumns":["E","F"],"markColor":"purple"})
            add_row_mark(target["row"] if target["type"]=="program" else None,["E","F"],"purple","程序文件夹重复",target)

        if target["type"]=="program":
            program = checklist["programByCode"].get(target["canonicalCode"])
            expected_jobs = [j for j in checklist["jobs"] if j["programCode"]==target["canonicalCode"]]
            direct_records = [r for r in checklist["records"] if r["programCode"]==target["canonicalCode"] and r["ownerType"]=="program"]
            job_records = [r for r in checklist["records"] if r["programCode"]==target["canonicalCode"] and r["ownerType"]=="job"]
            result["expected"]["directRecords"] = len(direct_records)
            result["expected"]["jobRecords"] = len(job_records)
            result["expected"]["jobs"] = len(expected_jobs)

            if not program:
                _add_anomaly(result,{"kind":"program_not_in_checklist","type":"anomaly","code":target["programCode"],"name":target.get("programName",""),"row":None,"programCode":target["programCode"],"programName":target.get("programName",""),"jobCode":None,"jobName":"","paths":[program_folder["relPath"]],"message":"清单中不存在该程序文件编号。","markColumns":[],"markColor":"purple"})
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
                        "markColumns":[],"markColor":"purple"}
                    result["unregisteredDirs"].append(unreg)
                    _add_anomaly(result, unreg)

            excluded_dirs = [item["relativePath"] for item in result["unregisteredDirs"]]
            eligible_files = [f for f in program_folder["files"] if not any(is_under_relative_path(f["relativePath"], d) for d in excluded_dirs)]

            evaluate_body("program", program, eligible_files, [program_folder["relPath"]], result)

            for job in expected_jobs:
                job_dirs = registered_job_dirs.get(job["code"], [])
                if not job_dirs:
                    _add_anomaly(result,{"kind":"job_folder_missing","type":"anomaly","code":job["rawCode"],"name":job["name"],"row":job["row"],"programCode":target["programCode"],"programName":target.get("programName",""),"jobCode":job["rawCode"],"jobName":job["name"],"paths":[],"message":"清单登记了该作业文件，盘上未找到对应作业目录。","markColumns":["J","K"],"markColor":"red"})
                    add_row_mark(job["row"],["J","K"],"red","作业文件目录缺失",result)
                else:
                    if len(job_dirs) > 1:
                        _add_anomaly(result,{"kind":"job_folder_duplicate","type":"anomaly","code":job["rawCode"],"name":job["name"],"row":job["row"],"programCode":target["programCode"],"programName":target.get("programName",""),"jobCode":job["rawCode"],"jobName":job["name"],"paths":[d["relativePath"] for d in job_dirs],"message":f"同一作业编号存在多个目录：{' / '.join(d['relativePath'] for d in job_dirs)}","markColumns":["J","K"],"markColor":"purple"})
                        add_row_mark(job["row"],["J","K"],"purple","作业目录重复",result)
                    evaluate_body("job", job, eligible_files, [d["relativePath"] for d in job_dirs], result)
                for record in [r for r in checklist["records"] if r["programCode"]==target["canonicalCode"] and r["jobCode"]==job["code"]]:
                    evaluate_record(record, eligible_files, [d["relativePath"] for d in job_dirs], result)

            for record in direct_records:
                evaluate_record(record, eligible_files, [program_folder["relPath"]], result)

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
                _add_anomaly(result,{"kind":"job_not_in_checklist","type":"anomaly","code":target["code"],"name":target["name"],"row":None,"programCode":target["programCode"],"programName":target.get("programName",""),"jobCode":target.get("jobCode"),"jobName":target.get("jobName",""),"paths":[],"message":"清单中不存在该作业文件编号。","markColumns":[],"markColor":"purple"})
                update_target_status(result)
                per_target.append(result)
                continue
            job_dirs = [d for d in program_folder["directDirs"] if d.get("codeInfo") and d["codeInfo"]["kind"]=="job" and d["codeInfo"]["canonical"]==job["code"]]
            program_jobs = [j for j in checklist["jobs"] if j["programCode"]==prog_canon]
            registered_pj_codes = {j["code"] for j in program_jobs}
            unreg_sibling_dirs = [d for d in program_folder["directDirs"] if not (d.get("codeInfo") and d["codeInfo"]["kind"]=="job" and d["codeInfo"]["canonical"] in registered_pj_codes)]
            eligible_for_job = [f for f in program_folder["files"] if not any(is_under_relative_path(f["relativePath"], d["relativePath"]) for d in unreg_sibling_dirs)]
            result["jobFolderPaths"] = [d["relativePath"] for d in job_dirs]
            result["hasJobFolder"] = len(job_dirs) > 0
            result["expected"]["jobs"] = 1
            result["expected"]["directRecords"] = 0
            result["expected"]["jobRecords"] = len([r for r in checklist["records"] if r["jobCode"]==job["code"]])
            if not job_dirs:
                _add_anomaly(result,{"kind":"job_folder_missing","type":"anomaly","code":job["rawCode"],"name":job["name"],"row":job["row"],"programCode":result["programCode"],"programName":result["programName"],"jobCode":job["rawCode"],"jobName":job["name"],"paths":[],"message":"清单登记了该作业文件，盘上未找到对应作业目录。","markColumns":["J","K"],"markColor":"red"})
                add_row_mark(job["row"],["J","K"],"red","作业文件目录缺失",result)
            else:
                if len(job_dirs) > 1:
                    _add_anomaly(result,{"kind":"job_folder_duplicate","type":"anomaly","code":job["rawCode"],"name":job["name"],"row":job["row"],"programCode":result["programCode"],"programName":result["programName"],"jobCode":job["rawCode"],"jobName":job["name"],"paths":[d["relativePath"] for d in job_dirs],"message":f"同一作业编号存在多个目录：{' / '.join(d['relativePath'] for d in job_dirs)}","markColumns":["J","K"],"markColor":"purple"})
                    add_row_mark(job["row"],["J","K"],"purple","作业目录重复",result)
                evaluate_body("job", job, eligible_for_job, [d["relativePath"] for d in job_dirs], result)
            job_records = [r for r in checklist["records"] if r["jobCode"]==job["code"]]
            for record in job_records:
                evaluate_record(record, eligible_for_job, [d["relativePath"] for d in job_dirs], result)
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

def _apply_row_marks(ws, row_marks):
    """作用：按 compare 算好的 rowMarks，在底表上批量标色（只上色，不改值）。

    输入：ws —— 底表工作表；row_marks —— compare 返回的 rowMarks（row/columns/color）。
    输出：None —— 直接修改 ws 单元格填充。
    """
    color_map = {"red":CONFIG["colors"]["red"],"yellow":CONFIG["colors"]["yellow"],"purple":CONFIG["colors"]["purple"]}
    for mark in row_marks:
        argb = color_map.get(mark["color"])
        if not argb: continue
        for col in mark["columns"]:
            _set_cell_fill(ws[f"{col}{mark['row']}"], argb)

REPORT_CATEGORIES = ("缺失文件", "多余文件", "异常文件")
FILE_TYPES = {"program": "程序文件", "job": "作业文件", "record": "记录文件"}
MISSING_KINDS = {"program_doc_missing", "job_doc_missing", "program_folder_missing", "job_folder_missing"}


def _report_issue_rows(comparison):
    """将现有比对结果整理为类别、文件层级、名称、编号等逐条明细。"""
    rows = []
    seen = set()

    def add(category, item, fallback, kind, message):
        raw_code = item.get("code") or item.get("rawCode") or item.get("canonicalCode") or ""
        info = extract_code_info(raw_code) if raw_code else None
        file_type = FILE_TYPES[info["kind"] if info else fallback]
        paths = item.get("paths") or ([item["relativePath"]] if item.get("relativePath") else [])
        paths = "\n".join(sorted(set(paths)))
        name = item.get("file") or item.get("name") or "名称未填写"
        code = raw_code or "未识别编号"
        if not info:
            message += " 按所在目录归入" + file_type + "，文件编号未识别。"
        key = (category, file_type, normalize_code(raw_code), name, paths, kind)
        if key in seen:
            return
        seen.add(key)
        program = item.get("programLabel") or " ".join(filter(None, [item.get("programCode"), item.get("programName")]))
        job = item.get("jobLabel") or " ".join(filter(None, [item.get("jobCode"), item.get("jobName")]))
        location = paths or ("研发部第 " + str(item["row"]) + " 行" if item.get("row") else "未登记")
        rows.append({"category": category, "fileType": file_type, "name": name, "code": code,
                     "owner": "\n".join(filter(None, [program, job])), "location": location,
                     "message": message})

    for item in comparison.get("missingRecords", []):
        add("缺失文件", item, "record", "record_missing", item.get("message", "记录文件缺失。"))
    for item in comparison.get("extraFiles", []):
        fallback = "job" if item.get("jobCode") or item.get("ownerType") == "job" else "program"
        add("多余文件", item, fallback, "extra_file", item.get("message", "盘上存在、清单未登记的文件。"))
    for item in comparison.get("anomalies", []):
        kind = item["kind"]
        fallback = "program" if kind.startswith("program_") else "record" if kind.startswith("record_") else "job"
        category = "缺失文件" if kind in MISSING_KINDS else "异常文件"
        add(category, item, fallback, kind, item["message"])
        if kind == "unregistered_job_dir":
            for file in item.get("files", []):
                nested = {**file, "programCode": item.get("programCode"), "programName": item.get("programName"),
                          "jobCode": item.get("code"), "jobName": item.get("name")}
                add("异常文件", nested, "job", kind, "文件位于未登记作业目录 " + item["relativePath"] + "。")
    rows.sort(key=lambda row: (REPORT_CATEGORIES.index(row["category"]),
                              tuple(FILE_TYPES.values()).index(row["fileType"]), row["code"], row["name"], row["location"]))
    return rows


def _write_issue_sheet(ws, comparison, rows, font_name):
    """写入按三类问题、三个文件层级排列的独立工作表。"""
    colors = CONFIG["colors"]
    fills = dict(zip(REPORT_CATEGORIES, (colors["red"], colors["yellow"], colors["purple"])))

    def write(row, values, fill=None, bold=False, header=False):
        for column, value in enumerate(values, 2):
            cell = ws.cell(row, column, value)
            if isinstance(value, str):
                cell.data_type = "s"
            _set_cell_font(cell, size=10, bold=bold, name=font_name)
            _set_cell_align(cell, horizontal="center" if header else "left")
            if fill:
                _set_cell_fill(cell, fill)

    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    widths = {"B": 14, "C": 14, "D": 30, "E": 38, "F": 38, "G": 55, "H": 52}
    for column, width in widths.items():
        ws.column_dimensions[column].width = width
    write(2, ["研发部体系文件核查问题明细"], bold=True)
    ws["B2"].font = Font(name=font_name, size=14, bold=True)
    for column in range(2, 9):
        ws.cell(2, column).border = Border(bottom=Side(style="thin", color=colors["border"]))
    ws.row_dimensions[2].height = 22
    write(3, [ws.title])
    write(5, ["查询范围  " + comparison["meta"]["query"]])
    write(6, ["生成时间  " + format_display_date(comparison["meta"]["generatedAt"])])
    write(7, [f"核查对象 {comparison['summary']['total']} 个，齐全 {comparison['summary']['complete']} 个。"])
    write(8, ["问题类别", *FILE_TYPES.values(), "合计"], fill="FFF2F2F2", bold=True, header=True)
    for row_number, category in enumerate(REPORT_CATEGORIES, 9):
        counts = [sum(item["category"] == category and item["fileType"] == file_type for item in rows)
                  for file_type in FILE_TYPES.values()]
        write(row_number, [category, *counts, sum(counts)])
        _set_cell_fill(ws.cell(row_number, 2), fills[category])
        for column in range(3, 7):
            ws.cell(row_number, column).number_format = "0"
            ws.cell(row_number, column).alignment = Alignment(horizontal="right", vertical="center")
    write(12, ["按问题条目统计，同一文件的不同问题分别列示，重叠查询中的同一问题去重。"])
    write(13, ["颜色说明  红色表示缺失文件，黄色表示多余文件，紫色表示异常文件。"])
    write(14, ["问题类别", "文件层级", "文件名称", "文件编号", "所属程序／作业", "位置／路径", "问题说明"],
          fill="FFF2F2F2", bold=True, header=True)
    for row_number, item in enumerate(rows, 15):
        values = [item[key] for key in ("category", "fileType", "name", "code", "owner", "location", "message")]
        write(row_number, values, fill=fills[item["category"]])
        line_count = 1
        for value, width in zip(values, widths.values()):
            wrapped_lines = 0
            for line in str(value).split("\n"):
                text_width = sum(2 if unicodedata.east_asian_width(char) in "WF" else 1 for char in line)
                wrapped_lines += max(1, (text_width + width - 1) // width)
            line_count = max(line_count, wrapped_lines)
        ws.row_dimensions[row_number].height = max(14, line_count * 14)
    for row_number in (3, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14):
        ws.row_dimensions[row_number].height = 14
    for address in ("B2", "B5", "B6", "B7", "B12", "B13"):
        ws[address].alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
    ws.freeze_panes = "F15"
    ws.auto_filter.ref = f"B14:H{max(14, len(rows) + 14)}"
    ws.print_options.horizontalCentered = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A3
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins = openpyxl.worksheet.page.PageMargins(left=.25, right=.25, top=.25, bottom=.25)
    ws.print_title_rows = "1:14"
    ws.print_area = f"B2:H{max(14, len(rows) + 14)}"


def _resolve_output_paths(comparison, options=None):
    """确定 XLSX 和结果 JSON 路径，整组避让已有文件，保护原始清单。"""
    options = options or {}
    output = os.path.abspath(options.get("out") or os.getcwd())
    if output.lower().endswith(".xlsx"):
        xlsx_path = output
        output = os.path.dirname(output)
    else:
        stamp = format_timestamp(_dt.datetime.now())
        xlsx_path = os.path.join(output, f"研发部体系文件齐全性检查报告-{stamp}.xlsx")
    source = comparison["meta"]["sourceXlsx"]
    if os.path.realpath(xlsx_path) == os.path.realpath(source) or (
        os.path.exists(xlsx_path) and os.path.samefile(xlsx_path, source)
    ):
        raise ValueError("输出路径不能覆盖原始清单，请换一个 --out 目录或文件名。")
    os.makedirs(output, exist_ok=True)
    base = os.path.splitext(xlsx_path)[0]
    suffix = 0
    candidate = base
    while any(os.path.exists(candidate + extension) for extension in (".xlsx", ".json")):
        suffix += 1
        candidate = f"{base}-{suffix}"
    return {"outDir": output, "xlsxPath": candidate + ".xlsx", "jsonPath": candidate + ".json"}


def write_report(comparison, options=None):
    """生成标色底表及其后一张分类明细工作表，另存机器可读 JSON。"""
    if not comparison or not comparison.get("meta") or not comparison.get("summary"):
        raise ValueError("write_report 需要 compare 返回的完整比对结果。")
    paths = _resolve_output_paths(comparison, options)
    rows = _report_issue_rows(comparison)
    wb = openpyxl.load_workbook(comparison["meta"]["sourceXlsx"])
    try:
        sheet_name = comparison["meta"].get("sheetName", CONFIG["sheet_name"])
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"底表中未找到「{sheet_name}」工作表。")
        ws = wb[sheet_name]
        _apply_row_marks(ws, comparison.get("rowMarks", []))
        details = wb.create_sheet("核查问题明细", wb.index(ws) + 1)
        _write_issue_sheet(details, comparison, rows, ws["E4"].font.name or "微软雅黑")
        wb.active = wb.index(details)
        wb.save(paths["xlsxPath"])
    finally:
        wb.close()
    with open(paths["jsonPath"], "w", encoding="utf-8") as stream:
        json.dump({**comparison, "reportDetails": rows}, stream, ensure_ascii=False, indent=2, default=str)
    return {"xlsxPath": paths["xlsxPath"], "jsonPath": paths["jsonPath"],
            "detailSheetName": details.title, "summary": comparison["summary"],
            "counts": comparison["summary"]["counts"], "reportDetails": rows}


# ============================================================================
# main
# ============================================================================

def _usage():
    """作用：返回命令行帮助/用法说明文本。

    输入：无。
    输出：str —— 用法与查询示例全文。
    """
    return (
        "用法：\n"
        "  python check-records.py --xlsx \"<清单.xlsx>\" --disk \"<实盘根目录>\"\n"
        "    [--query \"<范围>\"] [--out \"<输出目录或.xlsx>\"]\n"
        "    [--multi] [--verbose] [--allow-scope-mismatch]\n"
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
        "说明：记录编号不作为查询入口；单对象名称命中多个时返回候选。\n"
        "输出：XLSX 中在研发部之后新增分类问题明细工作表，另存 JSON 结果。"
    )


def _print_resolve_failure(scope):
    """作用：当查询解析失败时，把原因、候选对象或改查建议打印到 stderr。

    输入：scope —— resolve_targets 的返回（ok 为 False）。
    输出：None —— 仅向 stderr 打印：记录编号误用 / 歧义候选 / 零命中原因 + 用法。
    """
    if scope["reason"] == "record_not_allowed":
        print("查询条件包含记录文件编号，记录编号不作为查询入口。", file=sys.stderr)
        for item in scope.get("recordSuggestions", []):
            print(f"- {item['code']}：{item['message']}", file=sys.stderr)
            if item.get("suggestion"):
                print(f"  建议查询：{item['suggestion']['code']} {item['suggestion']['name']}（Excel 行 {item['suggestion']['row']}）", file=sys.stderr)
    elif scope["reason"] == "ambiguous":
        print("单对象查询存在歧义，返回候选对象。请用完整编号或更具体的名称重试：", file=sys.stderr)
        for cand in scope["candidates"]:
            print(f"- [{'程序' if cand['type']=='program' else '作业'}] {cand['code']} {cand['name']}（Excel 行 {cand['row']}{'；所属程序 ' + cand['programCode'] if cand.get('jobCode') else ''}）", file=sys.stderr)
    else:
        print("查询零命中，未扩大为全部范围。请核对编号或名称：", file=sys.stderr)
        for item in scope["unresolved"]:
            print(f"- {item['term']}：{item['message']}", file=sys.stderr)
    print("", file=sys.stderr)
    print(_usage(), file=sys.stderr)


def _print_passed_validation(validation, verbose):
    """作用：在口径校验通过后，打印告警及（verbose 时）逐项检查明细。

    输入：validation —— validate_scope 的返回；verbose —— 是否输出逐项检查。
    输出：None —— 仅打印到 stdout。
    """
    if validation["warnings"]:
        print("口径告警：")
        for w in validation["warnings"]:
            print(f"- {w}")
    if verbose and validation["checks"]:
        print("口径检查：")
        for check in validation["checks"]:
            print(f"- {'通过' if check['ok'] else '未通过'}：{check['name']} — {check['detail']}")


def _print_short_summary(comparison, outputs, verbose):
    """终端显示本轮对象数、分类问题条目及报告路径。"""
    summary = comparison["summary"]
    rows = outputs["reportDetails"]
    print("\n研发部体系文件齐全性核查完成。")
    print(f"查询范围：{comparison['meta']['query']}")
    print(f"核查对象 {summary['total']} 个，齐全 {summary['complete']} 个。")
    for category in REPORT_CATEGORIES:
        selected = [row for row in rows if row["category"] == category]
        print(f"{category}：{len(selected)} 条")
        visible = selected if verbose else selected[:8]
        for item in visible:
            print(f"- [{item['fileType']}] {item['code']} {item['name']}，{item['message']}")
        if len(visible) < len(selected):
            print(f"- 另有 {len(selected) - len(visible)} 条，见 Excel「{outputs['detailSheetName']}」工作表。")
    print(f"\nXLSX：{outputs['xlsxPath']}")
    print(f"JSON：{outputs['jsonPath']}")


def main(argv=None):
    """作用：命令行入口 —— 串起六个步骤并映射退出码。

    输入：argv —— 参数列表，缺省取 sys.argv[1:]；支持 --xlsx/--disk/--query/--out/
          --multi/--verbose/--allow-scope-mismatch/-h。
    输出：int —— 退出码：0 成功；1 清单读取或报告生成失败；2 查询解析失败；3 口径校验阻断。
          成功时打印摘要并写出 XLSX 和 JSON。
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
    parser.add_argument("-h", "--help", action="store_true")
    args = parser.parse_args(argv)

    if args.help:
        print(_usage())
        return 0

    xlsx_path = os.path.abspath(args.xlsx or DEFAULT_XLSX)
    disk_root = os.path.abspath(args.disk) if args.disk else ""
    if not disk_root:
        print("缺少 --disk 实盘根目录。", file=sys.stderr)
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
        print(f"清单读取失败：{e}", file=sys.stderr)
        return 1
    if any(w["severity"] == "error" for w in checklist["warnings"]):
        print("清单存在结构错误，已停止：", file=sys.stderr)
        for w in checklist["warnings"]:
            if w["severity"] == "error":
                print(f"- {w['message']}", file=sys.stderr)
        return 1

    # 2. 解析查询范围
    scope = resolve_targets(checklist, query, {"allowMultiple": allow_multiple})
    if not scope["ok"]:
        _print_resolve_failure(scope)
        return 2

    # 3. 扫描实盘
    disk = scan_disk(disk_root, scope, {"allowScopeMismatch": allow_scope_mismatch})

    # 4. 校验口径
    validation = validate_scope(checklist, disk, scope, {"allowProgramSetMismatch": allow_scope_mismatch})
    if not validation["ok"]:
        print("口径校验未通过，已停止生成报告：", file=sys.stderr)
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
    _print_passed_validation(validation, verbose)

    # 5. 判定差异
    comparison = compare(checklist, disk, scope, {"validation": validation})

    # 6. 生成报告
    try:
        outputs = write_report(comparison, {"out": out})
    except Exception as e:
        print(f"报告生成失败：{e}", file=sys.stderr)
        return 1

    _print_short_summary(comparison, outputs, verbose)
    return 0


if __name__ == "__main__":
    sys.exit(main())
