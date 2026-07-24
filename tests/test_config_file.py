import os
import pytest

class TestConfigFileSupport:

    def test_explicit_config_file(self, cli_runner, tmp_path):
        """Test explicit --config option specifying a custom configuration file."""
        cfg_path = tmp_path / "custom.conf"
        cfg_path.write_text("ignore-case = true\n", encoding="utf-8")

        f1 = tmp_path / "test.txt"
        f1.write_text("UPPERCASE_MATCH\n", encoding="utf-8")

        # Without --config and without -i, searching lowercase pattern fails (exit code 1)
        res_no_cfg = cli_runner(["uppercase_match", str(f1)])
        assert res_no_cfg.returncode == 1

        # With --config custom.conf, searching lowercase pattern succeeds due to ignore-case=true
        res_cfg = cli_runner(["--config", str(cfg_path), "uppercase_match", str(f1)])
        assert res_cfg.returncode == 0
        assert "UPPERCASE_MATCH" in res_cfg.stdout

    def test_default_officegreprc_in_cwd(self, cli_runner, tmp_path):
        """Verify that default .officegreprc in current working directory is NOT automatically loaded due to security reasons."""
        rc_path = tmp_path / ".officegreprc"
        rc_path.write_text("ignore-case = true\npath-separator = slash\n", encoding="utf-8")
    
        f1 = tmp_path / "sample.txt"
        f1.write_text("DEFAULT_RC_MATCH\n", encoding="utf-8")
    
        # Run command using tmp_path as cwd without explicit config. It should fail to match (exit code 1)
        # because CWD configuration file is no longer automatically loaded.
        res = cli_runner(["-H", "default_rc_match", "sample.txt"], cwd=str(tmp_path))
        assert res.returncode == 1
        assert "DEFAULT_RC_MATCH" not in res.stdout

    def test_config_file_exclude_patterns(self, cli_runner, tmp_path):
        """Test exclude patterns specified inside configuration file."""
        cfg_path = tmp_path / "exclude.conf"
        cfg_path.write_text("exclude = *.skip\n", encoding="utf-8")

        f_normal = tmp_path / "keep.txt"
        f_skip = tmp_path / "test.skip"
        f_normal.write_text("KEYWORD\n", encoding="utf-8")
        f_skip.write_text("KEYWORD\n", encoding="utf-8")

        res = cli_runner(["--config", str(cfg_path), "-r", "KEYWORD", str(tmp_path)])
        assert res.returncode == 0
        assert "keep.txt" in res.stdout
        assert "test.skip" not in res.stdout
