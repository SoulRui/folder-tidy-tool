"""Read-only plans and shared execution for bulk file operations."""

from collections import Counter, defaultdict, deque
from dataclasses import dataclass, replace
from datetime import datetime
import json
import os
from pathlib import PureWindowsPath
import re
import shutil
import stat
import tempfile


@dataclass(frozen=True)
class PlanItem:
    source: str
    destination: str | None
    status: str
    reason: str
    is_dir: bool = False
    category: str = ""
    fingerprint: tuple | None = None


@dataclass(frozen=True)
class Plan:
    kind: str
    action: str
    source_dir: str
    output_dir: str
    items: tuple[PlanItem, ...]
    warnings: tuple[str, ...] = ()
    missing: tuple[tuple[str, str], ...] = ()


@dataclass(frozen=True)
class Outcome:
    item: PlanItem
    status: str
    reason: str


@dataclass(frozen=True)
class Result:
    output_dir: str
    report_path: str | None
    journal_path: str
    succeeded: int
    failed: int
    skipped: int
    conflicts: int
    outcomes: tuple[Outcome, ...]
    report_error: str | None = None


_GENERATED_FILE = re.compile(
    r"^(?:整理结果报告|重命名结果报告|归组结果报告|目录清单|文件整理操作记录)_"
    r"\d{8}_\d{6}(?:_\d{6})?\.(?:xlsx|jsonl)$"
)
_REPORT_NAMES = {
    "classify": ("整理结果报告", "整理结果"),
    "rename": ("重命名结果报告", "重命名结果"),
    "group": ("归组结果报告", "归组结果"),
}
_STATUS_LABELS = {
    "succeeded": "成功",
    "failed": "失败",
    "unmatched": "未匹配",
    "conflict": "目标冲突",
    "skipped": "跳过",
    "invalid": "无效",
}
_XML_INVALID = re.compile(r"[^\x09\x0a\x0d\x20-\ud7ff\ue000-\ufffd\U00010000-\U0010ffff]")
# Windows distinguishes links/junctions from other reparse points such as cloud files.
_LINK_REPARSE_TAGS = {0xA0000003, 0xA000000C}


def is_generated_file(name):
    return bool(_GENERATED_FILE.fullmatch(name))


def valid_component(name):
    return bool(name and not name.endswith((".", " "))
                and not re.search(r'[<>:"/\\|?*\x00-\x1f]', name)
                and not PureWindowsPath(name).is_reserved())


def inside(path, root):
    try:
        return os.path.commonpath((path, root)) == root
    except ValueError:
        return False


def operation_roots(source, action, output=None):
    if not source:
        raise ValueError("请选择有效的源文件夹")
    source = os.path.realpath(source)
    if not os.path.isdir(source):
        raise ValueError("请选择有效的源文件夹")
    if action == "move":
        return source, source
    if action != "copy":
        raise ValueError("处理方式必须是 move 或 copy")
    if not output:
        raise ValueError("复制模式需要指定输出目录")
    parent = os.path.abspath(output)
    while not os.path.lexists(parent):
        parent = os.path.dirname(parent)
    if not os.path.isdir(parent):
        raise ValueError(f"输出路径被文件或失效的目录链接占用：{parent}")
    output = os.path.realpath(output)
    if inside(output, source):
        raise ValueError("复制目标必须位于源文件夹之外")
    return source, output


def _link(info):
    return (stat.S_ISLNK(info.st_mode)
            or getattr(info, "st_reparse_tag", None) in _LINK_REPARSE_TAGS)


def is_link_path(path):
    try:
        return _link(os.lstat(path))
    except FileNotFoundError:
        return False


def _fingerprint(info):
    # Windows derives the execute bits from the extension, which renames can change.
    mode = info.st_mode & ~0o111 if os.name == "nt" else info.st_mode
    return info.st_dev, info.st_ino, mode, info.st_size, info.st_mtime_ns


def read_top_level(root, mode, excluded=()):
    """Return prospective inputs with their identities, excluding app-owned files."""
    if mode not in ("dirs", "files", "both"):
        raise ValueError("整理对象必须是 dirs、files 或 both")
    excluded = {os.path.normcase(path) for path in excluded}
    with os.scandir(root) as directory:
        entries = sorted(directory, key=lambda entry: (entry.name.casefold(), entry.name))
    for entry in entries:
        if (os.path.normcase(entry.path) in excluded or is_generated_file(entry.name)
                or entry.name.lower() in {"desktop.ini", "thumbs.db"}
                or entry.name.startswith(".folder-tidy-")):
            continue
        # Windows DirEntry.stat omits the file identity used to detect stale plans.
        info = os.lstat(entry.path)
        is_dir = stat.S_ISDIR(info.st_mode)
        if _link(info):
            yield PlanItem(entry.path, None, "invalid", "不处理符号链接或目录联接", is_dir)
        elif (is_dir and mode != "files") or (stat.S_ISREG(info.st_mode) and mode != "dirs"):
            yield PlanItem(entry.path, None, "ready", "", is_dir, fingerprint=_fingerprint(info))


class _ExistingPaths:
    """Look up filesystem names case-insensitively for Windows-compatible plans."""

    def __init__(self):
        self._cache = {}

    def matches(self, path):
        parent, name = os.path.split(path)
        if parent not in self._cache:
            names = defaultdict(list)
            try:
                with os.scandir(parent) as entries:
                    for entry in entries:
                        names[entry.name.casefold()].append(entry.path)
            except FileNotFoundError:
                pass
            self._cache[parent] = names
        return self._cache[parent].get(name.casefold(), ())


def _parent_issue(path, root, known_paths=None):
    parent = os.path.dirname(path)
    if not inside(parent, root):
        return "目标位置不在所选输出目录内"
    if os.path.realpath(root) != root:
        return "输出目录已变更或是符号链接"
    while parent != root:
        try:
            info = os.lstat(parent)
        except FileNotFoundError:
            if known_paths and known_paths.matches(parent):
                return f"目标目录与已有名称仅大小写不同：{os.path.basename(parent)}"
        except NotADirectoryError:
            # Continue up to report the specific parent which is a file.
            pass
        else:
            if _link(info):
                return f"目标目录包含符号链接或目录联接：{os.path.basename(parent)}"
            if not stat.S_ISDIR(info.st_mode):
                return f"目标目录被同名文件占用：{os.path.basename(parent)}"
        parent = os.path.dirname(parent)
    if os.path.lexists(root) and not os.path.isdir(root):
        return "目标根目录被文件占用"
    return None


def _path_key(path):
    return os.path.normcase(path).casefold()


def check_plan(plan):
    """Mark conflicts without creating directories or altering the selected inputs."""
    items = list(plan.items)
    existing = _ExistingPaths()
    by_target = defaultdict(list)
    by_source = defaultdict(list)
    dependencies = defaultdict(list)
    pending = deque()
    movable = plan.kind == "rename" and plan.action == "move"

    def conflict(index, reason):
        items[index] = replace(items[index], status="conflict", reason=reason)
        pending.append(index)

    for index, item in enumerate(items):
        if item.status != "ready":
            continue
        by_source[_path_key(item.source)].append(index)
        if plan.action == "copy" and inside(item.destination, plan.source_dir):
            conflict(index, "复制目标位于所选源文件夹内")
            continue
        issue = _parent_issue(item.destination, plan.output_dir, existing)
        if issue:
            conflict(index, issue)
            continue
        by_target[_path_key(item.destination)].append(index)

    for indices in by_target.values():
        if len(indices) > 1:
            for index in indices:
                conflict(index, "本批次有多个项目使用同一目标名称")
            continue
        index = indices[0]
        item = items[index]
        owners = existing.matches(item.destination)
        if not owners:
            continue
        sources = by_source.get(_path_key(item.destination), ())
        if movable and len(owners) == 1 and len(sources) == 1:
            dependencies[sources[0]].append(index)
        else:
            conflict(index, "目标位置已有同名项目")
    while pending:
        for dependent in dependencies[pending.popleft()]:
            if items[dependent].status == "ready":
                conflict(dependent, "目标名称由无法移动的项目占用")
    return replace(plan, items=tuple(items))


def _check_source(item, root):
    issue = _parent_issue(item.source, root)
    if issue:
        raise OSError(issue)
    if _fingerprint(os.lstat(item.source)) != item.fingerprint:
        raise OSError("源项目在预览后已变更，请重新预览")


def _check_destination(destination, root):
    issue = _parent_issue(destination, root)
    if issue:
        raise OSError(issue)
    # The plan uses a case-insensitive index. During execution, use the filesystem's
    # native lookup so Windows detects new conflicts without rescanning the directory.
    if os.path.lexists(destination):
        raise FileExistsError(f"目标位置已有同名项目：{destination}")


def _move_new(source, destination, is_dir):
    """Move without overwriting an existing destination."""
    if os.name == "nt":
        os.rename(source, destination)
        return
    # POSIX rename can replace an existing name. Reserve our own slot first.
    if is_dir:
        os.mkdir(destination)
    else:
        with open(destination, "xb"):
            pass
    try:
        os.replace(source, destination)
    except OSError:
        if is_dir:
            os.rmdir(destination)
        else:
            os.unlink(destination)
        raise


def _reject_links_during_copy(directory, names):
    for name in names:
        path = os.path.join(directory, name)
        if _link(os.lstat(path)):
            raise OSError(f"复制目录包含符号链接或目录联接：{path}")
    return ()


def _transfer(source, destination, is_dir, action):
    if action == "move":
        _move_new(source, destination, is_dir)
        return
    # Keep an incomplete copy separate so a copy failure leaves no final output.
    with tempfile.TemporaryDirectory(prefix=".folder-tidy-copy-", dir=os.path.dirname(destination)) as stage:
        temporary = os.path.join(stage, "item")
        if is_dir:
            shutil.copytree(source, temporary, symlinks=True, ignore=_reject_links_during_copy)
        else:
            shutil.copy2(source, temporary, follow_symlinks=False)
        _move_new(temporary, destination, is_dir)


def _connected_renames(plan):
    """Only stage renames sharing a destination/source name, including case-only changes."""
    if plan.kind != "rename" or plan.action != "move":
        return {}
    sources = {_path_key(item.source): i for i, item in enumerate(plan.items) if item.status == "ready"}
    edges = defaultdict(set)
    for index in sources.values():
        owner = sources.get(_path_key(plan.items[index].destination))
        if owner is not None:
            edges[index].add(owner)
            edges[owner].add(index)
    components = {}
    for index in edges:
        if index in components:
            continue
        members = {index}
        remaining = [index]
        while remaining:
            new = edges[remaining.pop()] - members
            members.update(new)
            remaining.extend(new)
        component = tuple(sorted(members))
        components.update((member, component) for member in component)
    return components


def _rename_component(plan, indices, journal):
    items = [plan.items[index] for index in indices]
    staged = {}
    finalized = set()
    directory = None
    try:
        for item in items:
            _check_source(item, plan.source_dir)
        directory = tempfile.mkdtemp(prefix=".folder-tidy-rename-", dir=plan.source_dir)
        for index, item in zip(indices, items):
            temporary = os.path.join(directory, str(index))
            journal("staging", index, temporary=temporary)
            _move_new(item.source, temporary, item.is_dir)
            staged[index] = temporary
            journal("staged", index, temporary=temporary)
        for index, item in zip(indices, items):
            _check_destination(item.destination, plan.output_dir)
            journal("transferring", index, temporary=staged[index])
            _transfer(staged[index], item.destination, item.is_dir, "move")
            finalized.add(index)
            journal("transferred", index)
    except OSError as error:
        rollback_errors = []
        for index, item in reversed(list(zip(indices, items))):
            if index not in finalized:
                continue
            try:
                if _fingerprint(os.lstat(item.destination)) != item.fingerprint:
                    raise OSError("目标项目已变更")
                _move_new(item.destination, staged[index], item.is_dir)
                finalized.remove(index)
            except OSError as rollback_error:
                rollback_errors.append(f"{item.destination}：{rollback_error}")
        for index, item in reversed(list(zip(indices, items))):
            if index not in staged or index in finalized:
                continue
            try:
                _move_new(staged[index], item.source, item.is_dir)
                journal("restored", index)
            except OSError as rollback_error:
                rollback_errors.append(f"{item.source}：{rollback_error}")
        if rollback_errors:
            reason = f"{error}；部分项目无法恢复，请查看操作记录：" + "；".join(rollback_errors)
        elif staged:
            reason = f"{error}；已恢复此组原始名称"
        else:
            reason = str(error)
        return {index: Outcome(item, "failed", reason) for index, item in zip(indices, items)}
    finally:
        if directory is not None:
            try:
                os.rmdir(directory)
            except OSError:
                # A failed restoration can leave the only copy here; preserve it.
                pass
    return {index: Outcome(item, "succeeded", item.reason) for index, item in zip(indices, items)}


def _run_item(plan, index, journal):
    item = plan.items[index]
    if item.status != "ready":
        return Outcome(item, item.status, item.reason)
    try:
        _check_source(item, plan.source_dir)
        _check_destination(item.destination, plan.output_dir)
        os.makedirs(os.path.dirname(item.destination), exist_ok=True)
        journal("transferring", index)
        _transfer(item.source, item.destination, item.is_dir, plan.action)
    except OSError as error:
        return Outcome(item, "failed", str(error))
    return Outcome(item, "succeeded", item.reason)


def append_text_row(sheet, values):
    """Store filenames and workbook-provided labels as literal text."""
    def valid_xml(value):
        if not isinstance(value, str):
            return value
        text = _XML_INVALID.sub(lambda match: f"\\u{ord(match[0]):04x}", value)
        if text.startswith("="):
            from openpyxl.cell import Cell
            cell = Cell(sheet, value=text)
            cell.data_type = "s"
            return cell
        return text
    sheet.append([valid_xml(value) for value in values])


def save_workbook(workbook, path, *, overwrite=False):
    """Publish a complete workbook, leaving any existing export intact on failure."""
    try:
        with tempfile.TemporaryDirectory(prefix=".folder-tidy-report-", dir=os.path.dirname(path)) as stage:
            temporary = os.path.join(stage, "report.xlsx")
            workbook.save(temporary)
            if overwrite:
                os.replace(temporary, path)
            else:
                _move_new(temporary, path, False)
    finally:
        workbook.close()


def _write_report(plan, outcomes, path):
    import openpyxl

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = _REPORT_NAMES[plan.kind][1]
    if plan.kind == "rename":
        sheet.append(["原名称", "新名称", "处理结果", "说明"])
    else:
        sheet.append(["原文件夹/文件名", "处理结果", "目标位置", "说明"])
    for outcome in outcomes:
        item = outcome.item
        name = os.path.basename(item.source)
        label = _STATUS_LABELS[outcome.status]
        if outcome.status == "succeeded" and item.category == "unmatched":
            label = "未匹配，已归入整理失败"
        destination = os.path.relpath(item.destination, plan.output_dir) if item.destination else ""
        if plan.kind == "rename":
            append_text_row(sheet, (name, destination, label, outcome.reason))
        else:
            append_text_row(sheet, (name, label, destination, outcome.reason))
    for name, target in plan.missing:
        append_text_row(sheet, (name, "源项目缺失", target, "分类表有记录，但源目录中没有匹配项"))
    summary = workbook.create_sheet("汇总")
    summary.append(["项目", "数量"])
    summary.append(["处理方式", "复制" if plan.action == "copy" else "移动 / 原位重命名"])
    counts = Counter(outcome.status for outcome in outcomes)
    for status, label in _STATUS_LABELS.items():
        summary.append([label, counts[status]])
    if plan.missing:
        summary.append(["分类表有记录但源缺失", len(plan.missing)])
    for warning in plan.warnings:
        append_text_row(summary, ("预览提示", warning))
    for page in workbook:
        page.freeze_panes = "A2"
        page.auto_filter.ref = page.dimensions
        for cells in page.columns:
            width = max(len(str(cell.value)) if cell.value is not None else 0 for cell in cells)
            page.column_dimensions[cells[0].column_letter].width = min(width * 2 + 4, 60)
    save_workbook(workbook, path)


def execute_plan(plan, log=print, progress=None):
    """Apply the reviewed plan and persist outcomes before writing the Excel report."""
    if os.path.realpath(plan.output_dir) != plan.output_dir:
        raise OSError("输出目录在预览后已变更，请重新预览")
    os.makedirs(plan.output_dir, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    journal_path = os.path.join(plan.output_dir, f"文件整理操作记录_{timestamp}.jsonl")
    report_path = os.path.join(plan.output_dir, f"{_REPORT_NAMES[plan.kind][0]}_{timestamp}.xlsx")
    completed = {}
    components = _connected_renames(plan)
    with open(journal_path, "x", encoding="utf-8", errors="backslashreplace") as stream:
        def journal(event, index=None, **fields):
            entry = {"event": event, **fields}
            if index is not None:
                item = plan.items[index]
                entry.update(index=index, source=item.source, destination=item.destination)
            stream.write(json.dumps(entry, ensure_ascii=False) + "\n")
            stream.flush()
            os.fsync(stream.fileno())

        journal("started", kind=plan.kind, action=plan.action, source_dir=plan.source_dir,
                output_dir=plan.output_dir)
        log(f"操作记录：{journal_path}")
        for index, item in enumerate(plan.items):
            if index not in completed:
                if index in components:
                    completed.update(_rename_component(plan, components[index], journal))
                else:
                    completed[index] = _run_item(plan, index, journal)
            outcome = completed[index]
            journal(outcome.status, index, reason=outcome.reason, category=item.category)
            log(f"[{_STATUS_LABELS[outcome.status]}] {os.path.basename(item.source)}：{outcome.reason}")
            if progress:
                progress(index + 1, len(plan.items))
        journal("completed")
    outcomes = tuple(completed[index] for index in range(len(plan.items)))
    counts = Counter(outcome.status for outcome in outcomes)
    report_error = None
    try:
        _write_report(plan, outcomes, report_path)
    except Exception as error:
        # Report rendering occurs after transfers have finished. Preserve their
        # outcomes and the journal even if workbook serialization fails.
        report_error = str(error)
        log(f"无法生成 Excel 报告：{report_error}。已保留操作记录。")
        report_path = None
    else:
        log(f"结果报告已保存：{report_path}")
    succeeded, failed = counts["succeeded"], counts["failed"]
    skipped = len(outcomes) - succeeded - failed
    log(f"完成：成功 {succeeded}，失败 {failed}，跳过 {skipped}（冲突 {counts['conflict']}）")
    return Result(plan.output_dir, report_path, journal_path, succeeded, failed, skipped,
                  counts["conflict"], outcomes, report_error)
