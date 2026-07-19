import os
import sys
import subprocess
import tempfile
import unittest

class TestConfigFileSupport(unittest.TestCase):
    def setUp(self):
        self.td = tempfile.TemporaryDirectory()
        self.dir_path = self.td.name

    def tearDown(self):
        self.td.cleanup()

    def run_cmd(self, args, cwd=None, input_str=None):
        cmd = [sys.executable, os.path.join(os.getcwd(), "main.py")] + args
        work_dir = cwd if cwd else os.getcwd()
        proc = subprocess.run(cmd, cwd=work_dir, input=input_str, text=True, capture_output=True)
        return proc

    def test_explicit_config_file(self):
        # Create a custom config file
        cfg_path = os.path.join(self.dir_path, "custom.conf")
        with open(cfg_path, "w", encoding="utf-8") as f:
            f.write("ignore-case = true\n")

        f1 = os.path.join(self.dir_path, "test.txt")
        with open(f1, "w", encoding="utf-8") as f:
            f.write("UPPERCASE_MATCH\n")

        # Without -i and without config, searching lowercase pattern fails
        res_no_cfg = self.run_cmd(["uppercase_match", f1])
        self.assertEqual(res_no_cfg.returncode, 1)

        # With --config custom.conf, searching lowercase pattern succeeds due to ignore-case=true
        res_cfg = self.run_cmd(["--config", cfg_path, "uppercase_match", f1])
        self.assertEqual(res_cfg.returncode, 0)
        self.assertIn("UPPERCASE_MATCH", res_cfg.stdout)

    def test_default_officegreprc_in_cwd(self):
        # Create .officegreprc in temp directory
        rc_path = os.path.join(self.dir_path, ".officegreprc")
        with open(rc_path, "w", encoding="utf-8") as f:
            f.write("ignore-case = true\npath-separator = slash\n")

        f1 = os.path.join(self.dir_path, "sample.txt")
        with open(f1, "w", encoding="utf-8") as f:
            f.write("DEFAULT_RC_MATCH\n")

        # Run command from self.dir_path as working directory
        res = self.run_cmd(["-H", "default_rc_match", "sample.txt"], cwd=self.dir_path)
        self.assertEqual(res.returncode, 0)
        self.assertIn("DEFAULT_RC_MATCH", res.stdout)
        self.assertIn("sample.txt", res.stdout)

    def test_config_file_exclude_patterns(self):
        cfg_path = os.path.join(self.dir_path, "exclude.conf")
        with open(cfg_path, "w", encoding="utf-8") as f:
            f.write("exclude = *.skip\n")

        f_normal = os.path.join(self.dir_path, "keep.txt")
        f_skip = os.path.join(self.dir_path, "test.skip")
        with open(f_normal, "w", encoding="utf-8") as f:
            f.write("KEYWORD\n")
        with open(f_skip, "w", encoding="utf-8") as f:
            f.write("KEYWORD\n")

        res = self.run_cmd(["--config", cfg_path, "-r", "KEYWORD", self.dir_path])
        self.assertEqual(res.returncode, 0)
        self.assertIn("keep.txt", res.stdout)
        self.assertNotIn("test.skip", res.stdout)

if __name__ == "__main__":
    unittest.main()
