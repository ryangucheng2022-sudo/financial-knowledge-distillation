"""Offline unit tests for financial-knowledge-distillation."""
from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
REPLAY_SCRIPT = ROOT / "scripts" / "check_replay.py"
EVIDENCE_SCRIPT = ROOT / "scripts" / "workbook_evidence.py"


class TestFinancialKnowledgeDistillation(unittest.TestCase):
    def test_required_files_exist(self) -> None:
        for rel in (
            "SKILL.md",
            "LICENSE",
            "README.md",
            "README.zh-CN.md",
            "references/playbook.md",
            "references/synthetic-allocation.md",
            "templates/workpack.md",
            "scripts/check_replay.py",
            "scripts/workbook_evidence.py",
        ):
            self.assertTrue((ROOT / rel).is_file(), f"Missing {rel}")

    def test_check_replay_match_diff_and_block(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td)
            a = tmp / "audited.csv"
            b = tmp / "recomputed.csv"
            c = tmp / "diff.csv"
            dup = tmp / "dup.csv"

            base_csv = "period,sku,amount\n202609,SKU-1,100.50\n202609,SKU-2,200.00\n"
            a.write_text(base_csv, encoding="utf-8")
            b.write_text(base_csv, encoding="utf-8")
            c.write_text("period,sku,amount\n202609,SKU-1,100.50\n202609,SKU-2,199.00\n", encoding="utf-8")
            dup.write_text("period,sku,amount\n202609,SKU-1,100.50\n202609,SKU-1,100.50\n", encoding="utf-8")

            r_ok = subprocess.run(
                [sys.executable, str(REPLAY_SCRIPT), str(a), str(b), "--key", "period", "--key", "sku", "--measure", "amount"],
                capture_output=True, text=True, check=False,
            )
            self.assertEqual(r_ok.returncode, 0, r_ok.stderr)
            self.assertEqual(json.loads(r_ok.stdout)["status"], "MATCH_ONLY")

            r_diff = subprocess.run(
                [sys.executable, str(REPLAY_SCRIPT), str(a), str(c), "--key", "period", "--key", "sku", "--measure", "amount"],
                capture_output=True, text=True, check=False,
            )
            self.assertEqual(r_diff.returncode, 1)
            diff_doc = json.loads(r_diff.stdout)
            self.assertEqual(diff_doc["status"], "DIFFERENCES")
            self.assertEqual(len(diff_doc["issues"]), 1)

            r_dup = subprocess.run(
                [sys.executable, str(REPLAY_SCRIPT), str(a), str(dup), "--key", "period", "--key", "sku", "--measure", "amount"],
                capture_output=True, text=True, check=False,
            )
            self.assertEqual(r_dup.returncode, 2)

            r_same = subprocess.run(
                [sys.executable, str(REPLAY_SCRIPT), str(a), str(a), "--key", "period", "--key", "sku", "--measure", "amount"],
                capture_output=True, text=True, check=False,
            )
            self.assertEqual(r_same.returncode, 2)

    def test_workbook_evidence_scan_and_diff(self) -> None:
        r_help = subprocess.run(
            [sys.executable, str(EVIDENCE_SCRIPT), "--help"],
            capture_output=True, text=True, check=False,
        )
        self.assertEqual(r_help.returncode, 0)

        try:
            import openpyxl  # type: ignore
        except ImportError:
            self.skipTest("openpyxl not installed")

        with tempfile.TemporaryDirectory() as td:
            tmp = Path(td)
            old_xlsx = tmp / "m1.xlsx"
            new_xlsx = tmp / "m2.xlsx"

            wb1 = openpyxl.Workbook()
            ws1 = wb1.active
            ws1.title = "Allocation"
            ws1["A1"] = 100
            ws1["B1"] = "=A1*0.2"
            wb1.save(old_xlsx)

            wb2 = openpyxl.Workbook()
            ws2 = wb2.active
            ws2.title = "Allocation"
            ws2["A1"] = 100
            ws2["B1"] = 25  # Manual literal override replacing formula!
            wb2.save(new_xlsx)

            scan_r = subprocess.run(
                [sys.executable, str(EVIDENCE_SCRIPT), "scan", str(old_xlsx), "--period", "202609"],
                capture_output=True, text=True, check=False,
            )
            self.assertEqual(scan_r.returncode, 0, scan_r.stderr)
            scan_doc = json.loads(scan_r.stdout)
            self.assertEqual(scan_doc["period"], "202609")
            self.assertEqual(scan_doc["sheets"][0]["formulas"][0]["cell"], "B1")

            diff_r = subprocess.run(
                [
                    sys.executable, str(EVIDENCE_SCRIPT), "diff",
                    str(old_xlsx), str(new_xlsx),
                    "--old-period", "202609", "--new-period", "202610",
                ],
                capture_output=True, text=True, check=False,
            )
            self.assertEqual(diff_r.returncode, 0, diff_r.stderr)
            diff_doc = json.loads(diff_r.stdout)
            self.assertEqual(len(diff_doc["changes"]), 1)
            self.assertEqual(diff_doc["changes"][0]["kind"], "possible_manual_override")


if __name__ == "__main__":
    unittest.main()
