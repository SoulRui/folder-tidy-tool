# -*- coding: utf-8 -*-
"""
文件夹整理工具
==============
功能一：按 Excel 分类整理
  - 整理对象二选一：对文件夹调整（移动子文件夹）/ 对里面的文件调整（移动文件，不限格式）
  - 处理方式二选一：移动（在待处理文件夹内整理）/ 复制到新目录（原文件保留）
  - 自动识别表头行与列名（"编号/文件夹名/名称/ID…"、"一级/二级/三级…"等相近写法均可）
  - 优先读取“146号图斑”中的完整编号；年月日和独立年份不参与编号匹配
  - 数字编号按完整数字边界匹配，分类表写 146 或 146 号均可；末尾重复项括号不参与识别
  - 去向按 Excel 级别目录（一级/二级/三级/…，级别数不限，取最深非空级）
  - 未匹配到的源文件夹/文件进入"整理失败"文件夹，并生成《整理结果报告》Excel

功能二：批量获取文件夹名（生成目录清单）
  - 递归扫描所选文件夹，列出全部子文件夹与文件（含分级路径列）
  - 可选：同时与分类 Excel 比对，标注每个顶层文件夹的归类去向

功能二·五：按 Excel 批量重命名
  - Excel 两列：一列旧名称、一列新名称（自动识别表头；无表头按 A 列旧、B 列新）
  - 整理对象二选一：只重命名子文件夹 / 只重命名文件（不限格式，按去后缀名匹配，
    新名称不带扩展名时保留原扩展名）
  - 处理方式二选一：移动（原位重命名）/ 复制到新目录（原位置保留）
  - 生成《重命名结果报告》Excel

功能三：批量移动同名文件到同一文件夹
  - 按完整文件名分组：name.shp/name.shx/name.dbf … 归入 name 文件夹
  - 按文件名前 N 位分组：如取前 5 位字符作为文件夹名
  - 可限定扩展名（留空处理全部文件）

支持拖拽导入文件/文件夹、自动记住上次路径。
"""
import os
import re
import sys
import json
import threading
import traceback
from dataclasses import replace
from datetime import datetime

from tidy_plan import (
    Plan,
    append_text_row,
    check_plan,
    execute_plan,
    is_link_path,
    operation_roots,
    read_top_level,
    save_workbook,
    valid_component,
)

APP_NAME = "文件夹整理工具"
APP_VERSION = "1.1.0"
FAIL_DIR_NAME = "整理失败"


def _resource_path(relative_path):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, relative_path)


# ---------------------------------------------------------------- 配置记忆

def _config_path():
    base = os.environ.get("APPDATA") or os.path.expanduser("~")
    d = os.path.join(base, APP_NAME)
    os.makedirs(d, exist_ok=True)
    return os.path.join(d, "config.json")


def load_config():
    try:
        with open(_config_path(), "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def save_config(cfg):
    try:
        with open(_config_path(), "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


# ---------------------------------------------------------------- Excel 解析

CN_NUM = {"一": 1, "二": 2, "三": 3, "四": 4, "五": 5,
          "六": 6, "七": 7, "八": 8, "九": 9, "十": 10}

# 编号列的相近叫法（归一化后包含任一关键词即认为是对应列）
ID_KEYWORDS = ["编号", "文件夹名", "文件名", "名称", "原名", "图版", "图幅",
               "图号", "目录名", "id", "code", "name"]

LEVEL_RE = re.compile(r"^第?([一二三四五六七八九十]|\d+)\s*级")


def _norm(s):
    return re.sub(r"[\s_（）()\[\]【】]", "", str(s)).lower() if s is not None else ""


def _match_id_col(cell_norm):
    return any(k in cell_norm for k in ID_KEYWORDS)


def _match_level_col(cell_norm):
    m = LEVEL_RE.match(cell_norm)
    if not m:
        return None
    token = m.group(1)
    return CN_NUM.get(token, int(token) if token.isdigit() else None)


def find_header(ws, scan_rows=10):
    """在前 scan_rows 行中定位表头行。
    返回 (表头行号[1-based], 编号列索引[0-based], [(层级数, 列索引), ...])"""
    best = None
    for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=scan_rows, values_only=True), start=1):
        id_col = None
        levels = []
        for c_idx, v in enumerate(row):
            cn = _norm(v)
            if not cn:
                continue
            if id_col is None and _match_id_col(cn):
                id_col = c_idx
                continue
            lv = _match_level_col(cn)
            if lv is not None:
                levels.append((lv, c_idx))
        if id_col is not None and levels:
            levels.sort()
            score = len(levels)
            if best is None or score > best[0]:
                best = (score, r_idx, id_col, levels)
    if best is None:
        raise ValueError("未能在前 %d 行识别到表头：需要包含『编号/文件夹名/名称』类列和『一级/二级…』类列" % scan_rows)
    _, r_idx, id_col, levels = best
    return r_idx, id_col, [(lv, ci) for lv, ci in levels]


def _cell_to_name(v):
    """单元格 -> 文件夹名字符串（数字编号去小数点，文字原样保留）"""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _duplicate_rules(rules, canonical):
    """Keep the first spelling and flag any conflicting values for the same key."""
    mapping = {}
    first = {}
    collisions = set()
    warnings = []
    for name, value, row in rules:
        normal = canonical(name)
        if normal in first:
            original, prior_value, prior_row = first[normal]
            if value != prior_value:
                collisions.add(normal)
                warnings.append(f"第 {prior_row}、{row} 行的「{original} / {name}」规则不同，请修正重复编号或名称")
            else:
                warnings.append(f"第 {row} 行的「{name}」重复，使用第 {prior_row} 行规则")
        else:
            first[normal] = (name, value, row)
        mapping.setdefault(name, value)
    invalid = {name for name in mapping if canonical(name) in collisions}
    return mapping, invalid, tuple(warnings)


def _load_classification(excel_path, log):
    import openpyxl

    with open(excel_path, "rb") as stream:
        workbook = openpyxl.load_workbook(stream, data_only=True)
    try:
        return _classification_rules(workbook, log)
    finally:
        workbook.close()


def _classification_rules(workbook, log):
    last_err = None
    for ws in workbook.worksheets:  # 逐个 Sheet 尝试，取第一个能识别表头的
        try:
            header_row, id_col, level_cols = find_header(ws)
        except ValueError as e:
            last_err = e
            continue
        header = [ws.cell(row=header_row, column=c + 1).value for c in range(ws.max_column)]
        log(f"使用 Sheet「{ws.title}」，表头在第 {header_row} 行")
        log(f"识别列：编号列=「{header[id_col]}」，层级列="
            + "、".join(f"「{header[ci]}」(第{lv}级)" for lv, ci in level_cols))
        rules = []
        for row_index, row in enumerate(ws.iter_rows(min_row=header_row + 1, values_only=True), header_row + 1):
            name = _cell_to_name(row[id_col] if id_col < len(row) else None)
            if not name:
                continue
            levels = []
            for _, ci in level_cols:
                lv = _cell_to_name(row[ci] if ci < len(row) else None)
                levels.append(lv if lv else None)
            rules.append((name, levels, row_index))
        if rules:
            return _duplicate_rules(rules, _classification_key)
        last_err = ValueError(f"工作表「{ws.title}」中没有有效的分类编号")
    raise ValueError(str(last_err) if last_err else "Excel 中没有可用的 Sheet")


def load_classification(excel_path, log=print):
    """读取分类 Excel，返回 {原文件夹名: [一级, 二级, ...]}。"""
    mapping, _, warnings = _load_classification(excel_path, log)
    for warning in warnings:
        log(warning)
    return mapping


def deepest_path(levels):
    parts = [lv for lv in levels if lv]
    return os.path.join(*parts) if parts else None


NUMERIC_KEY_RE = re.compile(r"^第?\s*(\d+)(?:\s*号(?:\s*图斑)?)?$")
EXPLICIT_NUMBER_RE = re.compile(r"(?<!\d)(\d+)\s*号")
NUMBER_TOKEN_RE = re.compile(r"\d+")
TEMPORAL_RES = (
    re.compile(r"(?<!\d)(?:19|20)\d{2}\s*年\s*\d{1,2}\s*月\s*\d{1,2}\s*[日号]?"),
    re.compile(r"(?<!\d)(?:19|20)\d{2}[-/.]\d{1,2}(?:[-/.]\d{1,2})?"),
    re.compile(r"(?<!\d)(?:19|20)(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])(?!\d)"),
    re.compile(r"(?<!\d)\d{1,2}\s*月\s*\d{1,2}\s*[日号]"),
    re.compile(r"(?<!\d)(?:19|20)\d{2}\s*年(?:\s*\d{1,2}\s*月)?"),
    re.compile(r"(?<!\d)\d{1,2}\s*[月日]"),
    re.compile(r"(?<!\d)(?:19|20)\d{2}(?!\d)"),
)


def numeric_key(key):
    """返回数字编号的规范形式；兼容 146、146号、第146号、146号图斑。"""
    match = NUMERIC_KEY_RE.fullmatch(str(key).strip())
    return match.group(1) if match else None


def _classification_key(name):
    number = numeric_key(name)
    return (number is not None, number if number is not None else name.casefold())


def remove_temporal_values(name):
    """遮蔽年月日和独立年份，避免其中的数字被误认为业务编号。"""
    cleaned = name
    for pattern in TEMPORAL_RES:
        cleaned = pattern.sub(" ", cleaned)
    return cleaned


TRAILING_PAREN_RE = re.compile(r"\s*[(（][^()（）]*[)）]\s*$")


def strip_trailing_parenthetical(name):
    """去掉文件名末尾的重复项括号，如 4 (1)、4(2)、4（3） -> 4。"""
    base = name.strip()
    while True:
        stripped = TRAILING_PAREN_RE.sub("", base).strip()
        if stripped == base:
            return base
        base = stripped


class _ClassificationMatcher:
    def __init__(self, mapping):
        self.mapping = mapping
        self.exact = {}
        self.numbers = {}
        self.text = []
        for position, key in enumerate(mapping):
            lower = key.lower()
            self.exact.setdefault(lower, key)
            number = numeric_key(key)
            if number is not None:
                self.numbers.setdefault(number, (len(number), -position, key))
            elif lower:
                self.text.append((lower, (len(lower), -position, key)))

    def match(self, name):
        if not name:
            return None
        if name in self.mapping:
            return name
        lower = name.lower()
        if lower in self.exact:
            return self.exact[lower]

        explicit = False
        for match in EXPLICIT_NUMBER_RE.finditer(name):
            if re.search(r"月\s*$", name[:match.start()]):
                continue
            explicit = True
            number = match.group(1)
            if number in self.numbers:
                return self.numbers[number][2]
        if explicit:
            return None

        cleaned = remove_temporal_values(name)
        matches = [self.numbers[number] for number in NUMBER_TOKEN_RE.findall(cleaned) if number in self.numbers]
        cleaned_lower = cleaned.lower()
        matches.extend(rank for label, rank in self.text if label in cleaned_lower)
        # Longest identifier wins, with worksheet order breaking equal-length ties.
        return max(matches)[2] if matches else None

    def match_file(self, filename):
        stem = os.path.splitext(filename)[0].strip()
        base = strip_trailing_parenthetical(stem)
        key = self.match(base)
        if key is None and base == stem:
            # Preserve rules containing the extension without reintroducing a
            # stripped duplicate suffix into the search.
            return self.match(filename)
        return key


def match_key(name, mapping):
    """按完整有效编号匹配名称；明确编号不在表中时不回退。"""
    return _ClassificationMatcher(mapping).match(name)


def match_file_key(filename, mapping):
    """按有效编号匹配文件名，忽略末尾的重复项括号。"""
    return _ClassificationMatcher(mapping).match_file(filename)


# ---------------------------------------------------------------- 功能一：分类整理

def _classification_destination(name, is_dir, matcher, invalid):
    key = (matcher.match if is_dir else matcher.match_file)(name)
    if key is None:
        return None, None, "分类表中没有匹配的编号"
    if key in invalid:
        return key, None, f"编号「{key}」有不同的重复规则，请修正 Excel"
    levels = [level for level in matcher.mapping[key] if level]
    if not levels:
        return key, None, "该条记录层级均为空"
    for level in levels:
        if not valid_component(level):
            return key, None, f"Excel 目录名称无效：{level}"
    return key, os.path.join(*levels), f"匹配编号「{key}」"


def plan_classify(excel_path, work_dir, mode="both", action="move", out_dir=None, log=print):
    """Validate Excel classification and compute destinations without writing files."""
    work_dir, base_dir = operation_roots(work_dir, action, out_dir)
    mapping, invalid, warnings = _load_classification(excel_path, log)
    matcher = _ClassificationMatcher(mapping)
    log(f"分类表共 {len(mapping)} 条记录")
    category_roots = {FAIL_DIR_NAME.casefold()}
    if action == "move":
        for key, levels in mapping.items():
            if key not in invalid:
                level = next((level for level in levels if level), None)
                if level and valid_component(level):
                    category_roots.add(level.casefold())
    items = []
    matched = set()
    for item in read_top_level(work_dir, mode, (os.path.realpath(excel_path),)):
        name = os.path.basename(item.source)
        if item.is_dir and name.casefold() in category_roots:
            continue
        if item.status != "ready":
            items.append(item)
            continue
        key, relative, reason = _classification_destination(name, item.is_dir, matcher, invalid)
        if key is None:
            destination = os.path.join(base_dir, FAIL_DIR_NAME, name)
            items.append(replace(item, destination=destination, reason=f"{reason}，归入「{FAIL_DIR_NAME}」",
                                 category="unmatched"))
            continue
        matched.add(_classification_key(key))
        if relative is None:
            status = "skipped" if not any(mapping[key]) else "invalid"
            if key in invalid:
                status = "invalid"
            items.append(replace(item, status=status, reason=reason))
            continue
        destination = os.path.join(base_dir, relative, name)
        items.append(replace(item, destination=destination, reason=reason))

    missing = []
    seen = set()
    for key, levels in sorted(mapping.items()):
        canonical = _classification_key(key)
        if canonical in matched or canonical in seen or key in invalid:
            continue
        seen.add(canonical)
        if valid_component(key) and (os.path.isdir(os.path.join(work_dir, key))
                                     or key.casefold() in category_roots):
            continue
        valid = all(valid_component(level) for level in levels if level)
        relative = (deepest_path(levels) or "") if valid else ""
        if relative and valid_component(key) and os.path.isdir(os.path.join(base_dir, relative, key)):
            continue
        missing.append((key, relative))
    return check_plan(Plan("classify", action, work_dir, base_dir, tuple(items), warnings, tuple(missing)))


def classify(excel_path, work_dir, mode="both", action="move", out_dir=None, log=print):
    """Run classification and return the existing per-type summary tuple."""
    plan = plan_classify(excel_path, work_dir, mode, action, out_dir, log)
    for warning in plan.warnings:
        log(warning)
    result = execute_plan(plan, log)
    matched = [0, 0]
    unmatched = [0, 0]
    conflicts = [0, 0]
    for outcome in result.outcomes:
        index = 0 if outcome.item.is_dir else 1
        if outcome.status == "succeeded":
            counts = unmatched if outcome.item.category == "unmatched" else matched
            counts[index] += 1
        elif outcome.status == "conflict":
            conflicts[index] += 1
    return (*matched, *unmatched, *conflicts, len(plan.missing), result.report_path)


# ---------------------------------------------------------------- 功能二：目录清单

def generate_listing(root_dir, out_xlsx=None, compare_excel=None, log=print):
    import openpyxl

    if not root_dir:
        raise ValueError("请选择有效的扫描目录")
    root_dir = os.path.realpath(root_dir)
    if not os.path.isdir(root_dir):
        raise ValueError("请选择有效的扫描目录")
    rows = []       # (depth, parts, name, type, size_kb)
    max_depth = 0
    for cur, dirs, files in os.walk(root_dir):
        rel = os.path.relpath(cur, root_dir)
        parts = [] if rel == "." else rel.split(os.sep)
        dirs.sort()
        for d in dirs:
            p = parts + [d]
            rows.append((len(p), p, d, "文件夹", None))
            max_depth = max(max_depth, len(p))
        dirs[:] = [d for d in dirs if not is_link_path(os.path.join(cur, d))]
        for fn in sorted(files):
            p = parts + [fn]
            try:
                size_kb = round(os.path.getsize(os.path.join(cur, fn)) / 1024, 1)
            except OSError:
                size_kb = None
            rows.append((len(p), p, fn, "文件", size_kb))
            max_depth = max(max_depth, len(p))

    mapping = {}
    invalid = set()
    if compare_excel:
        mapping, invalid, warnings = _load_classification(compare_excel, log)
        matcher = _ClassificationMatcher(mapping)
        log(f"比对分类表 {len(mapping)} 条记录")
        for warning in warnings:
            log(warning)

    explicit_output = bool(out_xlsx)
    if not explicit_output:
        ts = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        out_xlsx = os.path.join(root_dir, f"目录清单_{ts}.xlsx")
    else:
        out_xlsx = os.path.abspath(out_xlsx)
        if not out_xlsx.lower().endswith(".xlsx"):
            raise ValueError("目录清单的保存位置必须使用 .xlsx 扩展名")
    if compare_excel:
        same_path = os.path.realpath(out_xlsx) == os.path.realpath(compare_excel)
        existing_alias = os.path.exists(out_xlsx) and os.path.samefile(out_xlsx, compare_excel)
        if same_path or existing_alias:
            raise ValueError("目录清单不能覆盖用来比对的分类 Excel")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "目录清单"
    header = ["序号", "名称", "类型", "相对路径", "深度"]
    header += [f"第{i}级" for i in range(1, max_depth + 1)]
    header.append("大小(KB)")
    if compare_excel:
        header += ["是否在分类表中", "分类目标"]
    ws.append(header)

    top_total = unmatched = 0
    for i, (depth, parts, name, typ, size_kb) in enumerate(rows, start=1):
        rel = os.path.join(*parts)
        row = [i, name, typ, rel, depth]
        row += [parts[j] if j < len(parts) else "" for j in range(max_depth)]
        row.append(size_kb if size_kb is not None else "")
        if compare_excel:
            if depth == 1 and typ == "文件夹":
                top_total += 1
                key, target, reason = _classification_destination(name, True, matcher, invalid)
                if key is None:
                    unmatched += 1
                    row += ["否", ""]
                elif target is None:
                    row += ["无有效去向", reason]
                else:
                    row += ["是", target]
            else:
                row += ["", ""]
        append_text_row(ws, row)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for col_cells in ws.columns:
        width = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells)
        ws.column_dimensions[col_cells[0].column_letter].width = min(width * 2 + 4, 60)
    save_workbook(wb, out_xlsx, overwrite=explicit_output)
    n_dir = sum(1 for r in rows if r[3] == "文件夹")
    n_file = len(rows) - n_dir
    log(f"清单已保存：{out_xlsx}（文件夹 {n_dir} 个，文件 {n_file} 个）")
    if compare_excel:
        log(f"顶层文件夹 {top_total} 个，其中 {unmatched} 个不在分类表中")
    return out_xlsx


# ---------------------------------------------------------------- 功能四：按 Excel 批量重命名

def _load_rename_rules(excel_path, log):
    import openpyxl

    with open(excel_path, "rb") as stream:
        workbook = openpyxl.load_workbook(stream, data_only=True)
    try:
        return _rename_rules(workbook, log)
    finally:
        workbook.close()


def _rename_rules(workbook, log):
    for ws in workbook.worksheets:
        header_row = old_col = new_col = None
        for r_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=10, values_only=True), start=1):
            oc = nc = None
            for c_idx, value in enumerate(row):
                name = _norm(value)
                if not name:
                    continue
                if oc is None and any(key in name for key in ("旧", "原", "old", "before")):
                    oc = c_idx
                    continue
                if nc is None and any(key in name for key in ("新", "new", "after")):
                    nc = c_idx
            if oc is not None and nc is not None:
                header_row, old_col, new_col = r_idx, oc, nc
                break
        if header_row is None:
            header_row, old_col, new_col = 0, 0, 1
            log(f"Sheet「{ws.title}」未识别到表头，按 A列=旧名称、B列=新名称（无表头）处理")
        else:
            header = [ws.cell(row=header_row, column=c + 1).value for c in range(ws.max_column)]
            log(f"使用 Sheet「{ws.title}」，表头在第 {header_row} 行："
                f"旧名称列=「{header[old_col]}」，新名称列=「{header[new_col]}」")
        rules = []
        for row_index, row in enumerate(ws.iter_rows(min_row=header_row + 1, values_only=True), header_row + 1):
            old = _cell_to_name(row[old_col] if old_col < len(row) else None)
            new = _cell_to_name(row[new_col] if new_col < len(row) else None)
            if old and new:
                rules.append((old, new, row_index))
        if rules:
            return _duplicate_rules(rules, str.casefold)
    raise ValueError("Excel 中没有有效的重命名记录")


def load_rename_map(excel_path, log=print):
    """读取重命名 Excel，返回 {旧名称: 新名称}。"""
    mapping, _, warnings = _load_rename_rules(excel_path, log)
    for warning in warnings:
        log(warning)
    return mapping


def plan_rename(excel_path, work_dir, mode="dirs", action="move", out_dir=None, log=print):
    """Validate a bulk rename, including destinations vacated by the same batch."""
    work_dir, base_dir = operation_roots(work_dir, action, out_dir)
    mapping, invalid, warnings = _load_rename_rules(excel_path, log)
    log(f"重命名表共 {len(mapping)} 条记录")
    lower_index = {key.casefold(): key for key in mapping}

    def lookup(name):
        return name if name in mapping else lower_index.get(name.casefold())

    items = []
    for item in read_top_level(work_dir, mode, (os.path.realpath(excel_path),)):
        if item.status != "ready":
            items.append(item)
            continue
        name = os.path.basename(item.source)
        stem, suffix = (name, "") if item.is_dir else os.path.splitext(name)
        key = lookup(stem) or lookup(name)
        if key is None:
            items.append(replace(item, status="unmatched", reason="重命名表中无此名称"))
            continue
        if key in invalid:
            items.append(replace(item, status="invalid", reason=f"「{key}」有不同的新名称，请修正重复规则"))
            continue
        new = mapping[key]
        new_name = new if item.is_dir or os.path.splitext(new)[1] else new + suffix
        if not valid_component(new) or not valid_component(new_name):
            items.append(replace(item, status="invalid", reason=f"Excel 目标名称无效：{new}"))
            continue
        destination = os.path.join(base_dir, new_name)
        if destination == item.source:
            items.append(replace(item, destination=destination, status="skipped", reason="名称无需更改"))
            continue
        items.append(replace(item, destination=destination, reason=f"匹配旧名称「{key}」"))
    return check_plan(Plan("rename", action, work_dir, base_dir, tuple(items), warnings))


def rename_by_excel(excel_path, work_dir, mode="dirs", action="move", out_dir=None, log=print):
    """Run Excel renaming and return the existing summary tuple."""
    plan = plan_rename(excel_path, work_dir, mode, action, out_dir, log)
    for warning in plan.warnings:
        log(warning)
    result = execute_plan(plan, log)
    unmatched = sum(outcome.status == "unmatched" for outcome in result.outcomes)
    return result.succeeded, unmatched, result.conflicts, result.report_path


# ---------------------------------------------------------------- 功能三：同名文件归组

def plan_group(folder, mode="full", prefix_len=5, exts=None):
    """Plan grouping of top-level files by stem or prefix."""
    folder, _ = operation_roots(folder, "move")
    if mode not in ("full", "prefix"):
        raise ValueError("归组方式必须是 full 或 prefix")
    if mode == "prefix" and (not isinstance(prefix_len, int) or prefix_len <= 0):
        raise ValueError("归组使用的字符数必须是正整数")
    extensions = {f".{ext.lower().lstrip('.')}" for ext in exts} if exts else set()
    items = []
    for item in read_top_level(folder, "files"):
        name = os.path.basename(item.source)
        stem, suffix = os.path.splitext(name)
        if extensions and suffix.lower() not in extensions:
            continue
        if item.status != "ready":
            items.append(item)
            continue
        key = (stem if mode == "full" else stem[:prefix_len]).strip()
        if not valid_component(key):
            items.append(replace(item, status="invalid", reason="无法得到有效的归组目录名"))
            continue
        destination = os.path.join(folder, key, name)
        items.append(replace(item, destination=destination, reason=f"归入「{key}」"))
    return check_plan(Plan("group", "move", folder, folder, tuple(items)))


def group_files(folder, mode="full", prefix_len=5, exts=None, log=print):
    """Run grouping and return the existing summary tuple."""
    result = execute_plan(plan_group(folder, mode, prefix_len, exts), log)
    return result.succeeded, result.skipped - result.conflicts, result.conflicts


# ---------------------------------------------------------------- GUI

def run_gui():
    from tidy_gui import run_gui as start_desktop

    start_desktop(sys.modules[__name__])


# ---------------------------------------------------------------- CLI

def _print_preview(kind, plan, as_json):
    if as_json:
        print(json.dumps({
            "version": APP_VERSION,
            "kind": kind,
            "output_dir": plan.output_dir,
            "warnings": list(plan.warnings),
            "items": [
                {
                    "source": item.source,
                    "destination": item.destination,
                    "status": item.status,
                    "reason": item.reason,
                    "category": item.category,
                }
                for item in plan.items
            ],
        }, ensure_ascii=True, indent=2))
        return

    status_labels = {
        "ready": "可执行",
        "unmatched": "未匹配",
        "conflict": "冲突",
        "skipped": "跳过",
        "invalid": "无效",
    }
    ready = sum(item.status == "ready" for item in plan.items)
    print(f"试运行预览（dry-run）：共 {len(plan.items)} 项，可执行 {ready} 项。")
    print(f"输出目录：{plan.output_dir}")
    for warning in plan.warnings:
        print(f"[注意] {warning}")
    for item in plan.items:
        target = f" → {item.destination}" if item.destination else ""
        label = status_labels.get(item.status, item.status)
        print(f"[{label}] {item.source}{target} | {item.reason}")


def main(argv=None):
    import argparse
    from zipfile import BadZipFile

    from openpyxl.utils.exceptions import InvalidFileException

    if argv is None:
        argv = sys.argv[1:]
    if not argv:
        run_gui()
        return 0

    # Frozen Windows CLI processes can inherit a legacy encoding for redirected output.
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8", errors="backslashreplace")

    parser = argparse.ArgumentParser(description=f"{APP_NAME} {APP_VERSION}")
    parser.add_argument("--version", action="version", version=f"Folder Tidy Tool {APP_VERSION}")
    commands = parser.add_subparsers(dest="command", required=True)
    classify_parser = commands.add_parser("classify", help="按 Excel 分类")
    rename_parser = commands.add_parser("rename", help="按 Excel 批量重命名")
    for command_parser, default_mode in ((classify_parser, "both"), (rename_parser, "dirs")):
        command_parser.add_argument("excel", help="Excel 文件")
        command_parser.add_argument("folder", help="待处理文件夹")
        command_parser.add_argument("mode", nargs="?", choices=("dirs", "files", "both"), default=default_mode)
        command_parser.add_argument("action", nargs="?", choices=("move", "copy"), default="move")
        command_parser.add_argument("output", nargs="?", help="复制模式的输出目录")

    scan_parser = commands.add_parser("scan", help="导出递归目录清单")
    scan_parser.add_argument("folder", help="待扫描文件夹")
    scan_parser.add_argument("output", nargs="?", help="清单保存位置")
    scan_parser.add_argument("compare_excel", nargs="?", help="分类比对 Excel")

    group_parser = commands.add_parser("group", help="将同名文件移入同一文件夹")
    group_parser.add_argument("folder", help="待处理文件夹")
    group_parser.add_argument("mode", nargs="?", choices=("full", "prefix"), default="full")
    group_parser.add_argument("prefix_length", nargs="?", type=int, default=5)
    group_parser.add_argument("legacy_extensions", nargs="?", metavar="extensions", help="扩展名（旧式位置参数）")
    group_parser.add_argument("--extensions", help="扩展名，如 jpg,shp")

    for command_parser in (classify_parser, rename_parser, group_parser):
        command_parser.add_argument("--dry-run", action="store_true", help="只预览，不写入文件")
        command_parser.add_argument("--json", action="store_true", help="以 JSON 输出试运行结果")

    args = parser.parse_args(argv)
    try:
        if args.command == "scan":
            generate_listing(args.folder, args.output, args.compare_excel)
            return 0

        if args.json and not args.dry_run:
            parser.error("--json 需要与 --dry-run 一起使用")
        if args.command == "group":
            if args.extensions is not None and args.legacy_extensions is not None:
                group_parser.error("请使用 --extensions 或扩展名位置参数其中一种")
            extension_list = args.extensions or args.legacy_extensions or ""
            extensions = [part for part in re.split(r"[,，;；\s]+", extension_list) if part]
            plan = plan_group(args.folder, args.mode, args.prefix_length, extensions)
        else:
            planner = plan_classify if args.command == "classify" else plan_rename
            planning_log = (lambda message: None) if args.json else print
            plan = planner(args.excel, args.folder, args.mode, args.action, args.output, log=planning_log)

        if args.dry_run:
            _print_preview(args.command, plan, args.json)
            return 0

        for warning in plan.warnings:
            print(f"[注意] {warning}")
        result = execute_plan(plan)
        return 1 if result.failed or result.report_error else 0
    except (OSError, ValueError, BadZipFile, InvalidFileException) as error:
        print(f"操作失败：{error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
