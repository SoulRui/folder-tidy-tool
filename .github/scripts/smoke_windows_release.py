"""Exercise the built desktop and console executables with disposable inputs."""

import ctypes
from ctypes import wintypes
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import time
import traceback

import openpyxl


REPO = Path(__file__).resolve().parents[2]


def run(executable, *args):
    result = subprocess.run(
        [str(executable), *map(str, args)],
        capture_output=True,
        encoding="utf-8",
        errors="replace",
        timeout=90,
    )
    if result.returncode:
        detail = (result.stderr or result.stdout).strip()
        raise RuntimeError(f"{executable.name} {args[0]} exited {result.returncode}: {detail}")
    return result


def check_desktop_window(executable, version, appdata):
    user32 = ctypes.WinDLL("user32", use_last_error=True)
    user32.FindWindowW.argtypes = (wintypes.LPCWSTR, wintypes.LPCWSTR)
    user32.FindWindowW.restype = wintypes.HWND
    user32.IsWindowVisible.argtypes = (wintypes.HWND,)
    user32.IsWindowVisible.restype = wintypes.BOOL
    user32.PostMessageW.argtypes = (wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM)
    user32.PostMessageW.restype = wintypes.BOOL
    title = f"文件夹整理工具 · v{version}"
    wm_close = 0x0010

    process = subprocess.Popen([str(executable)], env={**os.environ, "APPDATA": str(appdata)})
    try:
        deadline = time.monotonic() + 45
        while time.monotonic() < deadline:
            if process.poll() is not None:
                raise RuntimeError(f"GUI exited during startup with code {process.returncode}")
            window = user32.FindWindowW(None, title)
            if window and user32.IsWindowVisible(window):
                break
            time.sleep(0.2)
        else:
            raise RuntimeError(f"Expected a visible GUI window with title {title!r}")

        if not user32.PostMessageW(window, wm_close, 0, 0):
            raise ctypes.WinError(ctypes.get_last_error())
        if process.wait(timeout=20) != 0:
            raise RuntimeError(f"GUI exited with code {process.returncode} after closing the window")
    finally:
        if process.poll() is None:
            subprocess.run(["taskkill", "/pid", str(process.pid), "/t", "/f"], timeout=15, check=False)
            process.wait(timeout=15)


def check_release(gui, cli):
    with tempfile.TemporaryDirectory(prefix="folder tidy 示例 ") as temp_dir:
        root = Path(temp_dir).resolve()
        source = root / "输入目录"
        folder = source / "DEMO-001 外业照片"
        folder.mkdir(parents=True)
        (folder / "photo.txt").write_text("sample", encoding="utf-8")
        output = root / "分类输出"
        workbook = REPO / "examples" / "classification-example.xlsx"
        classify = ("classify", workbook, source, "dirs", "copy", output)
        planned_file = output / "示例项目" / "区域A" / "有树" / folder.name / "photo.txt"

        result = run(cli, *classify, "--dry-run", "--json")
        plan = json.loads(result.stdout)
        if os.environ.get("GITHUB_REF_TYPE") == "tag":
            tag = os.environ["GITHUB_REF_NAME"]
            assert plan["version"] == tag.removeprefix("v"), plan
        assert plan["kind"] == "classify", plan
        assert Path(plan["output_dir"]) == output, plan
        ready = [item for item in plan["items"] if item["status"] == "ready"]
        assert len(ready) == 1, plan
        assert Path(ready[0]["source"]) == folder, plan
        assert Path(ready[0]["destination"]) == planned_file.parent, plan
        assert not output.exists(), "Dry-run created an output directory"

        if sys.platform == "win32":
            check_desktop_window(gui, plan["version"], root / "app data")

        run(gui, *classify)
        assert planned_file.read_text(encoding="utf-8") == "sample"
        assert (folder / "photo.txt").is_file(), "Copy mode moved the source file"

        listing_path = root / "目录清单.xlsx"
        result = run(cli, "scan", output, listing_path)
        assert "清单已保存" in result.stdout, result.stdout
        listing = openpyxl.load_workbook(listing_path, read_only=True)
        try:
            assert any(row[1] == "photo.txt" for row in listing.active.values)
        finally:
            listing.close()

        (source / "draft.txt").write_text("draft", encoding="utf-8")
        run(cli, "rename", REPO / "examples" / "rename-example.xlsx", source, "files", "move")
        assert (source / "报告_最终.txt").read_text(encoding="utf-8") == "draft"
        assert not (source / "draft.txt").exists()

        for suffix in ("shp", "dbf"):
            (source / f"roads.{suffix}").write_text(suffix, encoding="utf-8")
        run(cli, "group", source, "full", 5, "shp,dbf")
        for suffix in ("shp", "dbf"):
            assert (source / "roads" / f"roads.{suffix}").read_text(encoding="utf-8") == suffix


if __name__ == "__main__":
    gui_path, cli_path = (Path(arg).resolve() for arg in sys.argv[1:])
    try:
        check_release(gui_path, cli_path)
    except Exception as error:
        if summary := os.environ.get("GITHUB_STEP_SUMMARY"):
            with open(summary, "a", encoding="utf-8") as stream:
                stream.write(f"### Windows executable smoke failed\n\n```text\n{traceback.format_exc()}```\n")
            message = str(error).split("\n", 1)[0].replace("%", "%25")
            print(f"::error::Windows executable smoke failed: {message}", flush=True)
        raise
    print("Bundled executables passed the classification, scan, rename and grouping smoke checks.")
