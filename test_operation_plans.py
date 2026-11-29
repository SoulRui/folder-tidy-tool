import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import openpyxl

import folder_tidy_tool as tool


APP = Path(tool.__file__).resolve()


def discard(_message):
    pass


class OperationPlanTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name).resolve()
        self.source = self.root / "input"
        self.source.mkdir()

    def workbook(self, headers, *rows):
        path = self.root / "rules.xlsx"
        workbook = openpyxl.Workbook()
        workbook.active.append(headers)
        for row in rows:
            workbook.active.append(row)
        workbook.save(path)
        workbook.close()
        return path

    def write_files(self, *names):
        for name in names:
            (self.source / name).write_text(name, encoding="utf-8")

    def read_files(self, directory):
        return {
            entry.name: entry.read_text(encoding="utf-8")
            for entry in directory.glob("*.txt")
        }

    def test_cli_scan_reports_success_under_a_legacy_terminal_encoding(self):
        self.write_files("现场照片.txt")
        listing = self.root / "目录清单.xlsx"
        result = subprocess.run(
            [sys.executable, str(APP), "scan", str(self.source), str(listing)],
            env={**os.environ, "PYTHONIOENCODING": "cp1252"},
            capture_output=True,
            encoding="utf-8",
            timeout=30,
        )

        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertIn("清单已保存", result.stdout)
        self.assertTrue(listing.is_file())

    def test_classification_plan_and_listing_have_same_destination(self):
        sheet = self.workbook(("编号", "一级", "二级"), ("DEMO-001", "项目", "外业"))
        folder = self.source / "DEMO-001 外业照片"
        folder.mkdir()
        (folder / "photo.txt").write_text("photo", encoding="utf-8")
        output = self.root / "output"

        plan = tool.plan_classify(sheet, self.source, mode="dirs", action="copy", out_dir=output, log=discard)

        self.assertFalse(output.exists())
        self.assertEqual(list(self.source.iterdir()), [folder])
        self.assertEqual(len(plan.items), 1)
        item = plan.items[0]
        destination = output / "项目" / "外业" / folder.name
        self.assertEqual(item.status, "ready")
        self.assertEqual(Path(item.destination), destination)

        listing = self.root / "listing.xlsx"
        tool.generate_listing(self.source, listing, sheet, log=discard)
        with listing.open("rb") as stream:
            workbook = openpyxl.load_workbook(stream, read_only=True)
            try:
                rows = list(workbook.active.values)
            finally:
                workbook.close()
        row = next(row for row in rows[1:] if row[1] == folder.name)
        self.assertEqual(row[-2], "是")
        self.assertEqual(Path(row[-1]), destination.parent.relative_to(output))

        result = tool.execute_plan(plan, log=discard)
        self.assertEqual((result.succeeded, result.failed), (1, 0))
        self.assertEqual((folder / "photo.txt").read_text(encoding="utf-8"), "photo")
        self.assertEqual((destination / "photo.txt").read_text(encoding="utf-8"), "photo")
        self.assertTrue(Path(result.report_path).is_file())

    def test_conflicting_duplicate_rename_rows_do_not_choose_one(self):
        sheet = self.workbook(
            ("旧名称", "新名称"), ("draft", "first"), ("DRAFT", "second"), ("safe", "done")
        )
        self.write_files("draft.txt", "safe.txt")

        plan = tool.plan_rename(sheet, self.source, mode="files", log=discard)
        items = {Path(item.source).name: item for item in plan.items}
        self.assertEqual(items["draft.txt"].status, "invalid")
        self.assertEqual(items["safe.txt"].status, "ready")
        self.assertTrue(plan.warnings)

        result = tool.execute_plan(plan, log=discard)

        self.assertEqual(result.succeeded, 1)
        self.assertEqual(self.read_files(self.source), {"draft.txt": "draft.txt", "done.txt": "safe.txt"})

    def test_rename_rejects_reserved_windows_destination(self):
        sheet = self.workbook(("旧名称", "新名称"), ("draft", "NUL"))
        self.write_files("draft.txt")

        plan = tool.plan_rename(sheet, self.source, mode="files", log=discard)

        self.assertEqual(plan.items[0].status, "invalid")
        self.assertEqual(self.read_files(self.source), {"draft.txt": "draft.txt"})

    def test_failed_listing_save_preserves_previous_workbook(self):
        output = self.workbook(("Existing user workbook",), ("Keep this data",))
        previous = output.read_bytes()
        self.write_files("draft.txt")

        def interrupted_save(_workbook, destination):
            Path(destination).write_bytes(b"incomplete workbook")
            raise OSError("fixture interrupted output")

        with patch.object(openpyxl.Workbook, "save", autospec=True, side_effect=interrupted_save):
            with self.assertRaisesRegex(OSError, "interrupted output"):
                tool.generate_listing(self.source, output, log=discard)

        self.assertEqual(output.read_bytes(), previous)

    def test_copy_output_cannot_be_source_directory(self):
        sheet = self.workbook(("旧名称", "新名称"), ("A", "B"))
        self.write_files("A.txt")
        with self.assertRaises(ValueError):
            tool.plan_rename(sheet, self.source, mode="files", action="copy", out_dir=self.source, log=discard)
        self.assertEqual(self.read_files(self.source), {"A.txt": "A.txt"})

    def test_two_sources_cannot_claim_the_same_destination(self):
        sheet = self.workbook(("旧名称", "新名称"), ("north", "combined"), ("south", "combined"))
        self.write_files("north.txt", "south.txt")

        plan = tool.plan_rename(sheet, self.source, mode="files", log=discard)
        self.assertEqual([item.status for item in plan.items], ["conflict", "conflict"])
        result = tool.execute_plan(plan, log=discard)

        self.assertEqual((result.succeeded, result.conflicts), (0, 2))
        self.assertEqual(self.read_files(self.source), {"north.txt": "north.txt", "south.txt": "south.txt"})

    def test_chain_cycle_and_case_only_renames_keep_each_file_contents(self):
        sheet = self.workbook(
            ("旧名称", "新名称"),
            ("A", "B"), ("B", "C"),
            ("data1", "data2"), ("data2", "data1"),
            ("REPORT", "report"),
        )
        self.write_files("A.txt", "B.txt", "data1.txt", "data2.txt", "REPORT.txt")
        plan = tool.plan_rename(sheet, self.source, mode="files", log=discard)
        self.assertEqual([item.status for item in plan.items], ["ready"] * 5)

        result = tool.execute_plan(plan, log=discard)

        self.assertEqual((result.succeeded, result.failed, result.skipped), (5, 0, 0))
        self.assertEqual(self.read_files(self.source), {
            "B.txt": "A.txt", "C.txt": "B.txt", "data1.txt": "data2.txt",
            "data2.txt": "data1.txt", "report.txt": "REPORT.txt",
        })

    def test_chain_restores_original_names_if_a_later_step_fails(self):
        from tidy_plan import _transfer

        # Windows derives executable mode bits from the .cmd extension.
        sheet = self.workbook(("旧名称", "新名称"), ("A", "B.cmd"), ("B.cmd", "C.txt"), ("other", "done"))
        self.write_files("A.txt", "B.cmd", "other.txt")
        plan = tool.plan_rename(sheet, self.source, mode="files", log=discard)

        def fail_last_link(source, destination, is_dir, action):
            if Path(destination).name == "C.txt":
                raise PermissionError("fixture cannot finish chain")
            return _transfer(source, destination, is_dir, action)

        with patch("tidy_plan._transfer", side_effect=fail_last_link):
            result = tool.execute_plan(plan, log=discard)

        self.assertEqual((result.succeeded, result.failed), (1, 2))
        self.assertEqual(self.read_files(self.source), {"A.txt": "A.txt", "done.txt": "other.txt"})
        self.assertEqual((self.source / "B.cmd").read_text(encoding="utf-8"), "B.cmd")
        self.assertFalse(list(self.source.glob(".folder-tidy-rename-*")))
        records = [json.loads(line) for line in Path(result.journal_path).read_text(encoding="utf-8").splitlines()]
        self.assertEqual({Path(record["source"]).name for record in records if record["event"] == "restored"},
                         {"A.txt", "B.cmd"})

    def test_group_report_preserves_existing_destination_and_records_success(self):
        self.write_files("roads.shp", "roads.dbf", "notes.txt")
        existing = self.source / "roads" / "roads.shp"
        existing.parent.mkdir()
        existing.write_text("existing geometry", encoding="utf-8")

        plan = tool.plan_group(self.source, exts=["shp", "dbf"])
        self.assertEqual((self.source / "roads.dbf").read_text(encoding="utf-8"), "roads.dbf")
        self.assertFalse((existing.parent / "roads.dbf").exists())
        self.assertEqual(
            {Path(item.source).name: item.status for item in plan.items if item.status != "skipped"},
            {"roads.shp": "conflict", "roads.dbf": "ready"},
        )

        result = tool.execute_plan(plan, log=discard)

        self.assertEqual((result.succeeded, result.failed, result.conflicts), (1, 0, 1))
        self.assertEqual(existing.read_text(encoding="utf-8"), "existing geometry")
        self.assertEqual((existing.parent / "roads.dbf").read_text(encoding="utf-8"), "roads.dbf")
        self.assertFalse((self.source / "roads.dbf").exists())
        self.assertTrue((self.source / "roads.shp").exists())
        self.assertTrue((self.source / "notes.txt").exists())
        with Path(result.report_path).open("rb") as stream:
            workbook = openpyxl.load_workbook(stream, read_only=True)
            try:
                report_cells = [cell for row in workbook.active.values for cell in row]
            finally:
                workbook.close()
        self.assertTrue(any("roads.dbf" in str(cell) for cell in report_cells))
        self.assertTrue(any("roads.shp" in str(cell) for cell in report_cells))

    def test_execution_rechecks_targets_created_after_preview(self):
        self.write_files("photo.jpg")
        plan = tool.plan_group(self.source)
        target = self.source / "photo" / "photo.jpg"
        target.parent.mkdir()
        target.write_text("created after preview", encoding="utf-8")

        result = tool.execute_plan(plan, log=discard)

        self.assertEqual((result.succeeded, result.failed), (0, 1))
        self.assertEqual(target.read_text(encoding="utf-8"), "created after preview")
        self.assertEqual((self.source / "photo.jpg").read_text(encoding="utf-8"), "photo.jpg")

    def test_partial_failure_is_journaled_and_does_not_stop_other_items(self):
        from tidy_plan import _transfer

        self.write_files("blocked.txt", "good.txt")
        plan = tool.plan_group(self.source)

        def fail_selected_file(source, destination, is_dir, action):
            if Path(source).name == "blocked.txt":
                raise PermissionError("fixture access denied")
            return _transfer(source, destination, is_dir, action)

        progress = []
        with patch("tidy_plan._transfer", side_effect=fail_selected_file):
            result = tool.execute_plan(plan, log=discard, progress=lambda done, total: progress.append((done, total)))

        self.assertEqual((result.succeeded, result.failed), (1, 1))
        self.assertEqual(progress[-1], (2, 2))
        self.assertEqual((self.source / "blocked.txt").read_text(encoding="utf-8"), "blocked.txt")
        self.assertEqual((self.source / "good" / "good.txt").read_text(encoding="utf-8"), "good.txt")
        records = [json.loads(line) for line in Path(result.journal_path).read_text(encoding="utf-8").splitlines()]
        self.assertTrue(any("blocked.txt" in str(record) and "fixture access denied" in str(record) for record in records))
        self.assertTrue(any("good.txt" in str(record) for record in records))

    def test_cli_dry_run_json_uses_plan_and_does_not_create_output(self):
        sheet = self.workbook(("旧名称", "新名称"), ("draft", "final"))
        self.write_files("draft.txt")
        output = self.root / "output"
        request = [
            sys.executable, "-X", "utf8", str(APP), "rename", str(sheet), str(self.source),
            "files", "copy", str(output), "--dry-run", "--json",
        ]

        response = subprocess.run(request, cwd=self.root, capture_output=True, check=True, encoding="utf-8")
        preview = json.loads(response.stdout)

        self.assertEqual(preview["kind"], "rename")
        self.assertEqual(Path(preview["output_dir"]), output)
        self.assertEqual(len(preview["items"]), 1)
        self.assertEqual(Path(preview["items"][0]["destination"]), output / "final.txt")
        self.assertEqual(preview["items"][0]["status"], "ready")
        self.assertFalse(output.exists())
        self.assertEqual(self.read_files(self.source), {"draft.txt": "draft.txt"})

    def test_cli_group_accepts_named_and_legacy_positional_extension_filters(self):
        self.write_files("道路.SHP", "道路.dbf", "draft.txt")
        base = [sys.executable, "-X", "utf8", str(APP), "group", str(self.source), "full"]
        for filter_args in (["--extensions", "shp,dbf"], ["5", "shp,dbf"]):
            with self.subTest(filter_args=filter_args):
                response = subprocess.run(
                    [*base, *filter_args, "--dry-run", "--json"], cwd=self.root,
                    capture_output=True, check=True, encoding="utf-8",
                )
                preview = json.loads(response.stdout)
                files = {Path(item["source"]).name for item in preview["items"] if item["status"] == "ready"}
                self.assertEqual(files, {"道路.SHP", "道路.dbf"})
                self.assertFalse((self.source / "道路").exists())


if __name__ == "__main__":
    unittest.main()
