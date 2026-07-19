import pytest

class TestOptionCombinations:

    def test_text_comb_ignore_invert_count(self, cli_runner, sample_text_files):
        """Combination 1: -i + -v + -c (Ignore case + Invert match + Count only)."""
        std_file = str(sample_text_files / "sample.txt")

        # Total 5 lines. 3 lines contain "apple" (apple pie, Apple crumble, PINEAPPLE SURPRISE).
        # Invert match should yield 2 non-matching lines (banana splits, cherry tart).
        res = cli_runner(["-i", "-v", "-c", "apple", std_file])
        assert res.returncode == 0
        assert "2" in res.stdout

    def test_text_comb_line_num_only_matching_with_filename(self, cli_runner, sample_text_files):
        """Combination 2: -n + -o + -H (Line number + Only matching + With filename)."""
        std_file = str(sample_text_files / "sample.txt")

        res = cli_runner(["-n", "-o", "-H", "-i", "apple", std_file])
        assert res.returncode == 0
        lines = [line for line in res.stdout.splitlines() if line.strip()]
        assert len(lines) >= 3
        for line in lines:
            assert "sample.txt" in line
            assert "apple" in line.lower()

    def test_text_comb_word_icase_context(self, cli_runner, sample_text_files):
        """Combination 3: -w + -i + -C 1 (Word match + Ignore case + Context)."""
        ctx_file = str(sample_text_files / "context.txt")

        res = cli_runner(["-w", "-i", "-C", "1", "match_ctx", ctx_file])
        assert res.returncode == 0
        assert "line 1" in res.stdout
        assert "line 2 MATCH_CTX" in res.stdout
        assert "line 3" in res.stdout

    def test_excel_comb_sheet_icase_row_context(self, cli_runner, sample_excel_files):
        """Combination 4: --sheet + -i + -C 1 (Excel sheet filter + Ignore case + Row context)."""
        excel_path = str(sample_excel_files / "sample.xlsx")

        res = cli_runner(["--sheet", "Summary", "-i", "-C", "1", "cherry", excel_path])
        assert res.returncode == 0
        assert "Summary" in res.stdout
        assert "Draft" not in res.stdout
        assert "cherry tart" in res.stdout.lower()
        assert "banana splits" in res.stdout.lower() or "apple crumble" in res.stdout.lower()

    def test_excel_comb_sheet_icase_col_context(self, cli_runner, sample_excel_files):
        """Combination 5: --sheet + -i + --col-context 1 (Excel sheet filter + Column context)."""
        excel_path = str(sample_excel_files / "sample.xlsx")

        res = cli_runner(["--sheet", "ContextSheet", "-i", "--col-context", "1", "excel_match", excel_path])
        assert res.returncode == 0
        assert "R2C1" in res.stdout
        assert "EXCEL_MATCH" in res.stdout
        assert "R2C3" in res.stdout

    def test_excel_comb_no_sheetname_only_matching_location(self, cli_runner, sample_excel_files):
        """Combination 6: --no-sheetname + -o + -i (No sheetname + Only matching + Ignore case)."""
        excel_path = str(sample_excel_files / "sample.xlsx")

        res = cli_runner(["--no-sheetname", "-o", "-i", "apple", excel_path])
        assert res.returncode == 0
        assert "Summary" not in res.stdout
        lines = [line.strip() for line in res.stdout.splitlines() if line.strip()]
        for line in lines:
            val = line.split(":")[-1].strip() if ":" in line else line.strip()
            assert val.lower() == "apple"

    def test_excel_comb_invert_maxcount_files(self, cli_runner, sample_excel_files):
        """Combination 7: -v + -m 1 + -l (Invert match + Max count 1 + Files with matches)."""
        excel_path = str(sample_excel_files / "sample.xlsx")

        res = cli_runner(["-v", "-m", "1", "-l", "nonexistent_pattern", excel_path])
        assert res.returncode == 0
        assert excel_path in res.stdout or "sample." in res.stdout
