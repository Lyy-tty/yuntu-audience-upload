"""Offline checks using synthetic data only. No Yuntu account is needed."""
import hashlib
import json
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import unittest
import zipfile

import openpyxl

SCRIPTS = Path(__file__).resolve().parents[1] / "skills" / "yuntu-audience-upload" / "scripts"


def digest(label):
    return hashlib.md5(("synthetic:" + label).encode("ascii")).hexdigest()


class OfflineTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.base = Path(temp.name)
        self.run_dir = self.base / "batch"
        self.source = self.base / "sample.xlsx"
        book = openpyxl.Workbook()
        sheet = book.active
        sheet.append(["型号", "手机号 MD5"])
        for label in ("one", "two", "one"):
            sheet.append(["A", digest(label)])
        sheet.append(["A", None])
        sheet.append(["B", digest("one").upper()])
        hidden = book.create_sheet("其他")
        hidden.sheet_state = "hidden"
        hidden.append(["型号", "设备号"])
        hidden.append(["C", digest("unknown")])
        book.save(self.source)
        book.close()
        config = {
            "brand": "离线示例", "period": "示例周期", "max_rows": 1,
            "files": [{"path": self.source.name, "sheets": {
                "1": {"group": 1, "id": 2, "kind": "phone", "source": "md5", "target": "md5"},
                "2": {"group": 1, "id": 2, "source": "unknown"}
            }}]
        }
        (self.base / "job.json").write_text(json.dumps(config), encoding="utf-8")
        before = self.source.read_bytes()
        self.cli("prepare", "build", "job.json", "batch")
        self.assertTrue(before == self.source.read_bytes())
        manifest = json.loads((self.run_dir / "manifest.json").read_text(encoding="utf-8"))
        self.groups = {g["category"]: g for g in manifest["groups"]}

    def cli(self, script, *args, fail=False):
        proc = subprocess.run(
            [sys.executable, str(SCRIPTS / (script + ".py")), *args],
            cwd=self.base, capture_output=True, text=True, encoding="utf-8",
            env={**os.environ, "PYTHONUTF8": "1", "PYTHONDONTWRITEBYTECODE": "1"},
        )
        self.assertEqual(proc.returncode != 0, fail, proc.stderr)
        return proc.stdout

    def test_inspection_and_deduplication(self):
        scan = self.cli("prepare", "inspect", self.source.name)
        self.assertEqual(len(scan.splitlines()), 2)
        self.assertNotIn(digest("one"), scan)
        self.assertFalse(self.groups["C"]["batches"])
        self.assertEqual(self.groups["C"]["pending"], 1)
        self.assertEqual(self.groups["A"]["invalid"], 1)
        self.assertEqual(self.groups["A"]["duplicates"], 1)
        for group, labels in [("A", ["one", "two"]), ("B", ["one"])]:
            values = []
            for batch in self.groups[group]["batches"]:
                with zipfile.ZipFile(self.run_dir / batch["zip"]) as z:
                    self.assertEqual(z.namelist(), ["data.txt"])
                    self.assertEqual(batch["lines"], 1)
                    values.extend(z.read("data.txt").decode("ascii").splitlines())
            self.assertEqual(sorted(values), sorted(map(digest, labels)))

    def test_changed_archive_is_rejected(self):
        self.cli("prepare", "verify", "batch")
        first = self.groups["A"]["batches"][0]
        with (self.run_dir / first["zip"]).open("ab") as f:
            f.write(b"changed")
        self.cli("prepare", "verify", "batch", fail=True)

    def test_report_preserves_hidden_coverage_and_id(self):
        key = self.groups["B"]["batches"][0]["key"]
        totals = json.loads(self.cli("tracking", "batch", "list").splitlines()[-1])
        self.assertEqual(totals["总上传包数"], 0)
        self.cli("tracking", "batch", "set", key, "--upload", "已上传", fail=True)
        self.cli("tracking", "batch", "set", key, "--upload", "已上传",
                 "--audience-id", "00042", "--calc", "已生效",
                 "--coverage", "隐藏", "--portrait", "覆盖不足")
        result = json.loads(self.cli("tracking", "batch", "report", "summary.xlsx"))
        self.assertEqual(result["覆盖不足数"], 1)
        self.assertEqual(result["上传失败数"], 0)
        self.assertEqual(result["已发起画像数"], 0)
        wb = openpyxl.load_workbook(self.base / "summary.xlsx", read_only=True)
        self.addCleanup(wb.close)
        rows = list(wb["人群包明细"].values)
        data = [dict(zip(rows[0], row)) for row in rows[1:]]
        b = next(r for r in data if r["分类名称"] == "B")
        self.assertEqual(b["平台覆盖人数"], "隐藏")
        self.assertEqual(b["人群ID"], "00042")
        self.assertNotIn(digest("one"), str(rows))


if __name__ == "__main__":
    unittest.main()
