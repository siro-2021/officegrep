import os
import sys
import pytest
import openpyxl
from unittest.mock import patch

class TestSecurityFixes:

    def test_redos_protection(self, cli_runner, tmp_path):
        """Test that potentially dangerous regex (ReDoS) is blocked by default and allowed with force flag."""
        f1 = tmp_path / "test.txt"
        f1.write_text("aaaaa\n", encoding="utf-8")
        
        # Dangerous regex should be blocked by default
        res = cli_runner(["-E", "(a+)+", str(f1)])
        assert res.returncode == 1
        assert "is identified as potentially unsafe" in res.stderr
        
        # Bypassed with --force-unsafe-regex
        res_forced = cli_runner(["--force-unsafe-regex", "-E", "(a+)+", str(f1)])
        assert res_forced.returncode == 0

    def test_excel_size_limitation(self, cli_runner, tmp_path):
        """Test that Excel files larger than 50MB are skipped unless --allow-large-files is set."""
        xlsx_path = tmp_path / "large.xlsx"
        
        # Create a sparse file larger than 50MB (50MB + 1024 bytes)
        with open(xlsx_path, "wb") as f:
            f.seek(50 * 1024 * 1024 + 1024)
            f.write(b"\0")
            
        # By default, it should be skipped
        res = cli_runner(["match_me", str(xlsx_path)])
        assert res.returncode == 1  # Skipped, exit code 1 because no matches
        assert "Skipped because the file is large" in res.stderr
        
        # Bypassed with --allow-large-files (will try to parse and fail because it is not a valid zip/xlsx)
        res_allowed = cli_runner(["--allow-large-files", "match_me", str(xlsx_path)])
        assert "Skipped because the file is large" not in res_allowed.stderr
        assert res_allowed.returncode == 1  # Catches exception gracefully and returns False (exit code 1)

    def test_sandbox_mode_env_expansion(self, cli_runner, tmp_path):
        """Test that sandbox mode disables environment variable expansion."""
        # Set a dummy env var
        os.environ["OFFICEGREP_TEST_ENV"] = "expanded_val"
        
        # Create a file inside tmp_path containing the expanded value
        f_dir = tmp_path / "expanded_val"
        os.makedirs(f_dir, exist_ok=True)
        f = f_dir / "target.txt"
        f.write_text("secret_data\n", encoding="utf-8")
        
        # Without sandbox: should resolve $OFFICEGREP_TEST_ENV to "expanded_val" and find the file
        res_normal = cli_runner(["secret_data", "./$OFFICEGREP_TEST_ENV/target.txt"], cwd=str(tmp_path))
        assert res_normal.returncode == 0
        
        # With sandbox: should NOT resolve environment variable, and thus fail to find the file
        res_sandbox = cli_runner(["--sandbox", "secret_data", "./$OFFICEGREP_TEST_ENV/target.txt"], cwd=str(tmp_path))
        assert res_sandbox.returncode == 2  # Error exit code for file not found
        assert "No such file or directory" in res_sandbox.stderr

    def test_sandbox_mode_path_traversal(self, cli_runner, tmp_path):
        """Test that sandbox mode restricts search paths to descendants of current working directory."""
        # Create a file outside the simulated CWD
        external_dir = tmp_path / "external"
        os.makedirs(external_dir, exist_ok=True)
        f_ext = external_dir / "secret.txt"
        f_ext.write_text("external_secret\n", encoding="utf-8")
        
        # Simulated CWD inside tmp_path
        cwd_dir = tmp_path / "cwd"
        os.makedirs(cwd_dir, exist_ok=True)
        
        # Try to access external file with sandbox enabled
        res = cli_runner(["external_secret", str(f_ext)], cwd=str(cwd_dir))
        # Normally this would work because we didn't specify --sandbox
        assert res.returncode == 0
        
        # With --sandbox, this traversal outside CWD should be blocked
        res_sandbox = cli_runner(["--sandbox", "external_secret", str(f_ext)], cwd=str(cwd_dir))
        assert res_sandbox.returncode == 2  # Glob / path resolution error
        assert "Access denied in sandbox mode" in res_sandbox.stderr

    def test_sandbox_mode_symlink_traversal(self, cli_runner, tmp_path):
        """Test that sandbox mode prevents accessing external files via symbolic links in CWD."""
        # Create an external file
        external_file = tmp_path / "external.txt"
        external_file.write_text("symlink_target_data\n", encoding="utf-8")
        
        # Simulated CWD inside tmp_path
        cwd_dir = tmp_path / "cwd"
        os.makedirs(cwd_dir, exist_ok=True)
        
        # Create a symlink inside cwd pointing to external file
        link_path = cwd_dir / "symlink.txt"
        try:
            os.symlink(str(external_file), str(link_path))
        except (OSError, PermissionError):
            pytest.skip("Environment does not support symlink creation without admin rights")
            
        # Without sandbox: should successfully follow the symlink and find the data
        res_normal = cli_runner(["symlink_target_data", "symlink.txt"], cwd=str(cwd_dir))
        assert res_normal.returncode == 0
        assert "symlink_target_data" in res_normal.stdout
        
        # With sandbox: should resolve the symlink target (external) and block access (Access denied)
        res_sandbox = cli_runner(["--sandbox", "symlink_target_data", "symlink.txt"], cwd=str(cwd_dir))
        assert res_sandbox.returncode == 2
        assert "Access denied in sandbox mode" in res_sandbox.stderr

    def test_excel_sparse_sheet_limitation(self, cli_runner, tmp_path):
        """Test that Excel files with too many rows or columns (sparse sheets) are skipped unless --allow-large-files is set."""
        xlsx_path = tmp_path / "sparse.xlsx"
        
        # Create a sparse workbook with 100,001 rows
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "SparseSheet"
        # Write a value to the 100,005th row to force max_row > 100000
        ws.cell(row=100005, column=1, value="sparse_match")
        wb.save(xlsx_path)
        
        # By default, should skip because of extreme row count
        res = cli_runner(["sparse_match", str(xlsx_path)])
        assert res.returncode == 1  # Skipped, no matches
        assert "dimensions are too large" in res.stderr
        
        # Allowed with --allow-large-files (will successfully find the value)
        res_allowed = cli_runner(["--allow-large-files", "sparse_match", str(xlsx_path)])
        assert res_allowed.returncode == 0
        assert "SparseSheet" in res_allowed.stdout
