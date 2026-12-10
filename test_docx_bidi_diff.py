from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from docx_bidi_diff import compare, snapshot
from make_demo import generate, write_document


class DirectionTests(unittest.TestCase):
    def setUp(self):
        scratch = tempfile.TemporaryDirectory()
        self.addCleanup(scratch.cleanup)
        self.root = Path(scratch.name)
        generate(self.root)
        self.before = self.root / "before.docx"
        self.after = self.root / "after.docx"

    def test_explicit_toggle_and_missing_run_flag(self):
        report = compare(snapshot(self.before), snapshot(self.after))
        self.assertEqual(report["changes"], [
            {"paragraph": 1, "setting": "w:bidi", "before": False, "after": True},
            {"paragraph": 1, "run": 1, "setting": "w:rtl", "before": None, "after": True},
        ])

    def test_identical_files(self):
        self.assertFalse(any(compare(snapshot(self.before), snapshot(self.before)).values()))

    def test_missing_and_explicit_false_are_distinct(self):
        write_document(self.after, "<w:p><w:r><w:t>سلام دنیا</w:t></w:r></w:p>")
        self.assertEqual(compare(snapshot(self.before), snapshot(self.after))["changes"], [
            {"paragraph": 1, "setting": "w:bidi", "before": False, "after": None},
        ])

    def test_split_runs_are_reported_as_unaligned(self):
        write_document(self.after, '<w:p><w:r><w:t xml:space="preserve">سلام </w:t></w:r>'
                       '<w:r><w:t>دنیا</w:t></w:r></w:p>')
        self.assertEqual(compare(snapshot(self.before), snapshot(self.after))["skipped_run_alignment"], [1])

    def test_changed_paragraph_text_is_rejected(self):
        write_document(self.after, "<w:p><w:r><w:t>changed</w:t></w:r></w:p>")
        with self.assertRaisesRegex(ValueError, "Paragraph text differs"):
            compare(snapshot(self.before), snapshot(self.after))

    def test_cli_exit_codes(self):
        command = [sys.executable, str(Path(__file__).with_name("docx_bidi_diff.py")), str(self.before)]
        for target, status in [(self.before, 0), (self.after, 1), (self.root / "missing.docx", 2)]:
            with self.subTest(status=status):
                result = subprocess.run([*command, str(target)], capture_output=True)
                self.assertEqual(result.returncode, status)
