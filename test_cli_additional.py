import os
import sys
import subprocess
import tempfile
import unittest

class TestAdditionalCompatibilityFeatures(unittest.TestCase):
    def setUp(self):
        self.td = tempfile.TemporaryDirectory()
        self.dir_path = self.td.name

    def tearDown(self):
        self.td.cleanup()

    def run_cmd(self, args, input_str=None):
        cmd = [sys.executable, "main.py"] + args
        proc = subprocess.run(cmd, cwd=os.getcwd(), input=input_str, text=True, capture_output=True)
        return proc

    def test_gitignore_exclusion(self):
        sub_dir = os.path.join(self.dir_path, "repo")
        os.makedirs(sub_dir, exist_ok=True)
        
        gi_path = os.path.join(sub_dir, ".gitignore")
        with open(gi_path, "w", encoding="utf-8") as f:
            f.write("ignored.txt\n*.log\n!keep.log\n")

        f1 = os.path.join(sub_dir, "ignored.txt")
        f2 = os.path.join(sub_dir, "test.log")
        f3 = os.path.join(sub_dir, "keep.log")
        f4 = os.path.join(sub_dir, "normal.txt")

        for f in (f1, f2, f3, f4):
            with open(f, "w", encoding="utf-8") as fp:
                fp.write("TARGET_KEYWORD\n")

        # With git-ignore (default enabled)
        res_gi = self.run_cmd(["-r", "TARGET_KEYWORD", sub_dir])
        self.assertEqual(res_gi.returncode, 0)
        self.assertNotIn("ignored.txt", res_gi.stdout)
        self.assertNotIn("test.log", res_gi.stdout)
        self.assertIn("keep.log", res_gi.stdout)
        self.assertIn("normal.txt", res_gi.stdout)

        # With --no-git-ignore
        res_no_gi = self.run_cmd(["-r", "TARGET_KEYWORD", sub_dir, "--no-git-ignore"])
        self.assertEqual(res_no_gi.returncode, 0)
        self.assertIn("ignored.txt", res_no_gi.stdout)
        self.assertIn("test.log", res_no_gi.stdout)

    def test_max_depth(self):
        d1 = os.path.join(self.dir_path, "level1")
        d2 = os.path.join(d1, "level2")
        d3 = os.path.join(d2, "level3")
        os.makedirs(d3, exist_ok=True)

        f1 = os.path.join(d1, "file1.txt")
        f2 = os.path.join(d2, "file2.txt")
        f3 = os.path.join(d3, "file3.txt")

        for f in (f1, f2, f3):
            with open(f, "w", encoding="utf-8") as fp:
                fp.write("DEPTH_SEARCH_KEYWORD\n")

        # max-depth 1 -> only level1
        res1 = self.run_cmd(["-r", "-H", "DEPTH_SEARCH_KEYWORD", d1, "--max-depth", "1"])
        self.assertEqual(res1.returncode, 0)
        self.assertIn("file1.txt", res1.stdout)
        self.assertNotIn("file2.txt", res1.stdout)
        self.assertNotIn("file3.txt", res1.stdout)

        # max-depth 2 -> level1 and level2
        res2 = self.run_cmd(["-r", "-H", "DEPTH_SEARCH_KEYWORD", d1, "--max-depth", "2"])
        self.assertEqual(res2.returncode, 0)
        self.assertIn("file1.txt", res2.stdout)
        self.assertIn("file2.txt", res2.stdout)
        self.assertNotIn("file3.txt", res2.stdout)

    def test_utf8_bom_and_auto_encoding(self):
        bom_file = os.path.join(self.dir_path, "bom.txt")
        with open(bom_file, "wb") as f:
            f.write(b"\xef\xbb\xbfSTART_BOM_MATCH content\n")

        res_bom = self.run_cmd(["^START_BOM_MATCH", bom_file, "-E"])
        self.assertEqual(res_bom.returncode, 0)
        self.assertIn("START_BOM_MATCH", res_bom.stdout)

        res_auto = self.run_cmd(["--encoding=auto", "START_BOM_MATCH", bom_file])
        self.assertEqual(res_auto.returncode, 0)

    def test_relative_and_absolute_paths(self):
        f1 = os.path.join(self.dir_path, "path_test.txt")
        with open(f1, "w", encoding="utf-8") as f:
            f.write("PATH_KEYWORD\n")

        # Relative path
        res_rel = self.run_cmd(["-H", "--relative", "PATH_KEYWORD", f1])
        self.assertEqual(res_rel.returncode, 0)
        rel_expected = os.path.relpath(f1)
        self.assertIn(rel_expected, res_rel.stdout)

        # Absolute path
        res_abs = self.run_cmd(["-H", "--absolute", "PATH_KEYWORD", f1])
        self.assertEqual(res_abs.returncode, 0)
        abs_expected = os.path.abspath(f1)
        self.assertIn(abs_expected, res_abs.stdout)

    def test_stdin_label(self):
        res = self.run_cmd(["--label", "my_custom_stream.log", "-H", "STDIN_DATA"], input_str="STDIN_DATA line 1\n")
        self.assertEqual(res.returncode, 0)
        self.assertIn("my_custom_stream.log", res.stdout)
        self.assertNotIn("(standard input)", res.stdout)

    def test_null_data(self):
        f1 = os.path.join(self.dir_path, "null_data.txt")
        with open(f1, "wb") as f:
            f.write(b"first record\x00second RECORD match\x00third record\x00")

        res = self.run_cmd(["-z", "-i", "RECORD match", f1])
        self.assertEqual(res.returncode, 0)
        self.assertIn("second RECORD match", res.stdout)
        self.assertNotIn("third record", res.stdout)

if __name__ == "__main__":
    unittest.main()
