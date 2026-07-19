import os
import sys
import subprocess
import tempfile
import unittest
import openpyxl

class TestCLIIntegration(unittest.TestCase):
    def setUp(self):
        self.td = tempfile.TemporaryDirectory()
        self.dir_path = self.td.name

    def tearDown(self):
        self.td.cleanup()

    def run_cmd(self, args, input_str=None):
        cmd = [sys.executable, "main.py"] + args
        proc = subprocess.run(cmd, cwd=os.getcwd(), input=input_str, text=True, capture_output=True)
        return proc

    def test_files_from(self):
        f1 = os.path.join(self.dir_path, "a.txt")
        f2 = os.path.join(self.dir_path, "b.txt")
        with open(f1, "w", encoding="utf-8") as f:
            f.write("target line 1\n")
        with open(f2, "w", encoding="utf-8") as f:
            f.write("target line 2\n")

        list_file = os.path.join(self.dir_path, "list.txt")
        with open(list_file, "w", encoding="utf-8") as f:
            f.write(f"{f1}\n{f2}\n")

        res = self.run_cmd(["target", "--files-from", list_file])
        self.assertEqual(res.returncode, 0)
        self.assertIn("a.txt", res.stdout)
        self.assertIn("b.txt", res.stdout)

    def test_max_line_length(self):
        f1 = os.path.join(self.dir_path, "long.txt")
        with open(f1, "w", encoding="utf-8") as f:
            f.write("A" * 100 + "MATCH" + "B" * 100 + "\n")

        res = self.run_cmd(["MATCH", f1, "-M", "20"])
        self.assertEqual(res.returncode, 0)
        self.assertIn("...", res.stdout)
        self.assertNotIn("A" * 50, res.stdout)

    def test_group_separator(self):
        f1 = os.path.join(self.dir_path, "ctx.txt")
        with open(f1, "w", encoding="utf-8") as f:
            f.write("line 1 MATCH\nline 2\nline 3\nline 4\nline 5 MATCH\n")

        res_custom = self.run_cmd(["MATCH", f1, "-C", "1", "--group-separator", "===SEP==="])
        self.assertEqual(res_custom.returncode, 0)
        self.assertIn("===SEP===", res_custom.stdout)

        res_no = self.run_cmd(["MATCH", f1, "-C", "1", "--no-group-separator"])
        self.assertEqual(res_no.returncode, 0)
        self.assertNotIn("--", res_no.stdout)
        self.assertNotIn("===SEP===", res_no.stdout)

    def test_basic_regexp(self):
        f1 = os.path.join(self.dir_path, "bre.txt")
        with open(f1, "w", encoding="utf-8") as f:
            f.write("foo+bar\nfoobar\nfoo(bar)\n")

        # In BRE, foo+bar matches literal "foo+bar"
        res_bre = self.run_cmd(["-G", "foo+bar", f1])
        self.assertEqual(res_bre.returncode, 0)
        self.assertIn("foo+bar", res_bre.stdout)

        # In BRE, foo\(bar\) matches "foobar" or "foo(bar)" depending on group/literal
        res_bre_group = self.run_cmd(["-G", r"foo\(bar\)", f1])
        self.assertEqual(res_bre_group.returncode, 0)

    def test_excel_sheet_filter(self):
        wb = openpyxl.Workbook()
        ws1 = wb.active
        ws1.title = "Summary"
        ws1["A1"] = "TargetData"
        ws2 = wb.create_sheet(title="Draft")
        ws2["A1"] = "TargetData"

        xlsx_path = os.path.join(self.dir_path, "data.xlsx")
        wb.save(xlsx_path)

        res_include = self.run_cmd(["TargetData", xlsx_path, "--sheet", "Summary"])
        self.assertEqual(res_include.returncode, 0)
        self.assertIn("Summary", res_include.stdout)
        self.assertNotIn("Draft", res_include.stdout)

        res_exclude = self.run_cmd(["TargetData", xlsx_path, "--exclude-sheet", "*Draft*"])
        self.assertEqual(res_exclude.returncode, 0)
        self.assertIn("Summary", res_exclude.stdout)
        self.assertNotIn("Draft", res_exclude.stdout)

if __name__ == "__main__":
    unittest.main()
