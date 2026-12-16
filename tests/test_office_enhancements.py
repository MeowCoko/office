# -*- coding: utf-8 -*-
"""Office 离线回归测试：状态、缓存、校验门禁、结构化读取与差异、编辑计划。"""
import contextlib
import io
import json
import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
sys.path.insert(0, str(ROOT))

from officekit import backup, state  # noqa: E402


class OfficeUnitTests(unittest.TestCase):
    def setUp(self):
        self._temp = tempfile.TemporaryDirectory(prefix="office-test-")
        self.tmp = Path(self._temp.name)
        self._old_state = os.environ.get("OFFICE_STATE_DIR")
        os.environ["OFFICE_STATE_DIR"] = str(self.tmp / "state")

    def tearDown(self):
        if self._old_state is None:
            os.environ.pop("OFFICE_STATE_DIR", None)
        else:
            os.environ["OFFICE_STATE_DIR"] = self._old_state
        self._temp.cleanup()

    def test_snapshot_and_cache(self):
        file = self.tmp / "data.bin"
        file.write_bytes(b"one")
        snap = state.snapshot(file)
        self.assertEqual(len(snap["snapshot"]), 16)
        self.assertTrue(state.sha256_file(file).startswith(snap["snapshot"]))
        file.write_bytes(b"two")
        self.assertFalse(state.sha256_file(file).startswith(snap["snapshot"]))
        state.cache_set("unit", "k", {"a": 1})
        self.assertEqual(state.cache_get("unit", "k"), {"a": 1})
        self.assertIsNone(state.cache_get("unit", "other"))

    def test_atomic_publish_and_lock(self):
        src = self.tmp / "src.bin"
        dst = self.tmp / "dst.bin"
        src.write_bytes(b"new")
        dst.write_bytes(b"old")
        state.atomic_publish(src, dst)
        self.assertEqual(dst.read_bytes(), b"new")
        self.assertFalse(list(self.tmp.glob("*.tmp")))
        with state.lock_files([dst], timeout=0.5):
            with self.assertRaises(RuntimeError):
                with state.lock_files([dst], timeout=0.05):
                    pass
        with state.lock_files([dst], timeout=0.5):
            pass

    def test_backup_fail_closed(self):
        src = self.tmp / "a.xlsx"
        src.write_bytes(b"payload")
        bak = backup.backup_file(src)
        self.assertEqual(bak.read_bytes(), b"payload")
        with mock.patch.object(backup.shutil, "copy2", side_effect=OSError("denied")):
            with self.assertRaises(RuntimeError):
                backup.backup_file(src)
        self.assertFalse(backup.backup_file(self.tmp / "missing.xlsx"))

    def test_verify_gate_and_brief(self):
        import office

        passed = {"ok": True, "pages": 1, "summary": {"errors": 0, "warnings": 0, "infos": 0}}
        failed = {"ok": False, "pages": 1, "summary": {"errors": 1, "warnings": 0, "infos": 0},
                  "issues": [{"severity": "error", "code": "x", "detail": "boom"}]}
        for payload, rc, expected_ok, expected_state in [
                (passed, 0, True, "PASS"), (failed, 0, False, "FAIL"),
                (None, 2, False, "unavailable")]:
            fake = mock.Mock(returncode=rc, stdout=json.dumps(payload) if payload else "")
            with mock.patch.object(office, "_run", return_value=fake), redirect_stdout(io.StringIO()):
                result = office._verify_brief("x.docx")
            self.assertEqual(result["ok"], expected_ok)
            self.assertEqual(result["state"], expected_state)

        with redirect_stdout(io.StringIO()):
            with mock.patch.object(office, "_verify_brief", return_value={"ok": True, "state": "PASS"}):
                self.assertEqual(office._done("x", "n"), 0)
            with mock.patch.object(office, "_verify_brief", return_value={"ok": False, "state": "FAIL"}):
                self.assertEqual(office._done("x", "n"), 1)
            with mock.patch.object(office, "_verify_brief",
                                   return_value={"ok": False, "state": "unavailable", "exitCode": 2}):
                self.assertEqual(office._done("x", "n"), 2)
            self.assertEqual(office._done("x", "n", verify=False), 0)

    def test_structured_read_diff_and_snapshot_edit(self):
        import office
        from docx import Document
        from openpyxl import Workbook
        old = self.tmp / "old.docx"
        new = self.tmp / "new.docx"
        d = Document(); d.add_paragraph("Alpha"); d.add_paragraph("Beta"); d.save(old)
        d = Document(old); d.paragraphs[1].text = "Beta changed"; d.add_paragraph("Gamma"); d.save(new)
        out = io.StringIO()
        with redirect_stdout(out):
            self.assertEqual(office.cmd_read([str(old), "--json", "--limit", "1"]), 0)
        doc = json.loads(out.getvalue())
        self.assertEqual((doc["shown"], doc["count"], doc["truncated"]), (1, 2, True))
        self.assertEqual(doc["snapshot"], state.snapshot(old)["snapshot"])
        out = io.StringIO()
        with redirect_stdout(out):
            self.assertEqual(office.cmd_diff([str(old), str(new)]), 0)
        result = json.loads(out.getvalue())
        self.assertEqual(result["summary"]["changed"], 1)
        self.assertEqual(result["summary"]["added"], 1)
        xlsx = self.tmp / "book.xlsx"
        wb = Workbook(); wb.active["A1"] = "old"; wb.save(xlsx)
        snap = state.snapshot(xlsx)["snapshot"]
        self.assertEqual(office.cmd_edit([str(xlsx), "--cell", "A1=new", "--dry-run"]), 0)
        self.assertEqual(office.cmd_edit([str(xlsx), "--cell", "A1=new", "--snapshot", "deadbeef", "--dry-run"]), 2)
        self.assertEqual(office.cmd_edit([str(xlsx), "--cell", "A1=new", "--snapshot", snap, "--dry-run"]), 0)

    def test_replace_sheet_and_all_pairs_forwarded(self):
        import office
        target = self.tmp / "book.xlsx"
        target.write_bytes(b"fixture")
        calls = []

        def fake_run(script, args, capture=False):
            calls.append((script, args))
            return mock.Mock(returncode=0, stdout="child ok", stderr="")

        out = io.StringIO()
        with mock.patch.object(office, "_run", side_effect=fake_run), redirect_stdout(out):
            rc = office.cmd_replace([str(target), "-f", "a", "-t", "A", "-f", "b", "-t", "B",
                                     "--sheet", "Data", "--dry-run"])
        self.assertEqual(rc, 0)
        self.assertEqual(len(calls), 2)
        for script, args in calls:
            self.assertEqual(script, "xlsx_editor.py")
            self.assertEqual(args[:2], ["--no-backup", "batch-replace"])
            self.assertIn("--sheet", args)
            self.assertEqual(args[args.index("--sheet") + 1], "Data")
        self.assertIn("snapshot: " + state.snapshot(target)["snapshot"], out.getvalue())

    def test_verify_cache_roundtrip_and_bypass(self):
        import verify as verify_mod
        target = self.tmp / "dummy.xlsx"
        target.write_bytes(b"same bytes")
        report = {"ok": True, "file": str(target), "fmt": "xlsx", "pages": 1,
                  "issues": [], "summary": {"errors": 0, "warnings": 0, "infos": 0}}
        old_argv = sys.argv
        try:
            sys.argv = ["verify.py", str(target), "--json"]
            with mock.patch.object(verify_mod, "verify", return_value=dict(report)) as run, \
                    redirect_stdout(io.StringIO()):
                self.assertEqual(verify_mod.main(), 0)
            self.assertEqual(run.call_count, 1)
            out = io.StringIO()
            with mock.patch.object(verify_mod, "verify") as run2, redirect_stdout(out):
                self.assertEqual(verify_mod.main(), 0)
            self.assertEqual(run2.call_count, 0)
            self.assertTrue(json.loads(out.getvalue())["cached"])
            sys.argv = ["verify.py", str(target), "--json", "--no-cache"]
            with mock.patch.object(verify_mod, "verify", return_value=dict(report)) as run3, \
                    redirect_stdout(io.StringIO()):
                verify_mod.main()
            self.assertEqual(run3.call_count, 1)
        finally:
            sys.argv = old_argv


def redirect_stdout(buf):
    return contextlib.redirect_stdout(buf)


if __name__ == "__main__":
    unittest.main()
