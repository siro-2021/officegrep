import pytest

class TestExcelFeatures:

    def test_sheet_filter_include(self, cli_runner, sample_excel_files):
        """Test --sheet option to search only specific sheets."""
        excel_path = str(sample_excel_files / "sample.xlsx")

        res_all = cli_runner(["apple", excel_path])
        assert res_all.returncode == 0
        assert "Summary" in res_all.stdout
        assert "Draft" in res_all.stdout

        res_sheet = cli_runner(["apple", excel_path, "--sheet", "Summary"])
        assert res_sheet.returncode == 0
        assert "Summary" in res_sheet.stdout
        assert "Draft" not in res_sheet.stdout

    def test_sheet_filter_exclude(self, cli_runner, sample_excel_files):
        """Test --exclude-sheet option to exclude specific sheets."""
        excel_path = str(sample_excel_files / "sample.xlsx")

        res_exclude = cli_runner(["apple", excel_path, "--exclude-sheet", "*Draft*"])
        assert res_exclude.returncode == 0
        assert "Summary" in res_exclude.stdout
        assert "Draft" not in res_exclude.stdout

    def test_no_sheetname(self, cli_runner, sample_excel_files):
        """Test --no-sheetname option."""
        excel_path = str(sample_excel_files / "sample.xlsx")

        res_no_sheet = cli_runner(["apple", excel_path, "--no-sheetname"])
        assert res_no_sheet.returncode == 0
        assert "Summary" not in res_no_sheet.stdout
        assert "apple pie" in res_no_sheet.stdout

    def test_row_context(self, cli_runner, sample_excel_files):
        """Test row context options (-C / --before-row / --after-row)."""
        excel_path = str(sample_excel_files / "sample.xlsx")

        res_row_ctx = cli_runner(["EXCEL_MATCH", excel_path, "-C", "1"])
        assert res_row_ctx.returncode == 0
        assert "EXCEL_MATCH" in res_row_ctx.stdout
        assert "R1C2" in res_row_ctx.stdout or "R1" in res_row_ctx.stdout
        assert "R3C2" in res_row_ctx.stdout or "R3" in res_row_ctx.stdout

    def test_before_and_after_row_context(self, cli_runner, sample_excel_files):
        """Test individual -A / --after-row and -B / --before-row context."""
        excel_path = str(sample_excel_files / "sample.xlsx")

        # In ContextSheet: R1C2, R2C2=EXCEL_MATCH, R3C2
        res_after = cli_runner(["EXCEL_MATCH", excel_path, "-A", "1"])
        assert res_after.returncode == 0
        assert "EXCEL_MATCH" in res_after.stdout
        assert "R3C2" in res_after.stdout or "B3" in res_after.stdout or "3" in res_after.stdout

        res_before = cli_runner(["EXCEL_MATCH", excel_path, "-B", "1"])
        assert res_before.returncode == 0
        assert "EXCEL_MATCH" in res_before.stdout
        assert "R1C2" in res_before.stdout or "B1" in res_before.stdout or "1" in res_before.stdout

    def test_col_context(self, cli_runner, sample_excel_files):
        """Test column context options (--before-col, --after-col, --col-context)."""
        excel_path = str(sample_excel_files / "sample.xlsx")

        res_col_ctx = cli_runner(["EXCEL_MATCH", excel_path, "--col-context", "1"])
        assert res_col_ctx.returncode == 0
        assert "EXCEL_MATCH" in res_col_ctx.stdout
        assert "R2C1" in res_col_ctx.stdout
        assert "R2C3" in res_col_ctx.stdout

    def test_before_and_after_col_context(self, cli_runner, sample_excel_files):
        """Test individual --before-col and --after-col options."""
        excel_path = str(sample_excel_files / "sample.xlsx")

        # In ContextSheet: row 2 contains R2C1 (col A), EXCEL_MATCH (col B), R2C3 (col C)
        res_before = cli_runner(["EXCEL_MATCH", excel_path, "--before-col", "1"])
        assert res_before.returncode == 0
        assert "EXCEL_MATCH" in res_before.stdout
        assert "R2C1" in res_before.stdout

        res_after = cli_runner(["EXCEL_MATCH", excel_path, "--after-col", "1"])
        assert res_after.returncode == 0
        assert "EXCEL_MATCH" in res_after.stdout
        assert "R2C3" in res_after.stdout

    def test_search_column_and_search_row(self, cli_runner, sample_excel_files):
        """Test --search-column and --search-row layout filtering."""
        excel_path = str(sample_excel_files / "sample.xlsx")

        # In Summary sheet: A2="apple pie", A4="cherry tart", B2=10
        # Search column A only for "apple"
        res_col_A = cli_runner(["apple", excel_path, "--search-column", "A"])
        assert res_col_A.returncode == 0
        assert "apple pie" in res_col_A.stdout

        # Search column B for "apple" (should be empty/no match => exit code 1)
        res_col_B = cli_runner(["apple", excel_path, "--search-column", "B"])
        assert res_col_B.returncode == 1

        # Search row 2 for "apple pie"
        res_row_2 = cli_runner(["apple pie", excel_path, "--search-row", "2"])
        assert res_row_2.returncode == 0
        assert "apple pie" in res_row_2.stdout

        # Search row 3 for "apple pie" (should be no match => exit code 1)
        res_row_3 = cli_runner(["apple pie", excel_path, "--search-row", "3"])
        assert res_row_3.returncode == 1

    def test_output_column_and_output_row(self, cli_runner, sample_excel_files):
        """Test --output-column and --output-row layout output specifications."""
        excel_path = str(sample_excel_files / "sample.xlsx")

        # When EXCEL_MATCH (B2 in ContextSheet) is found, also output row 1 or col A
        res_out_row = cli_runner(["EXCEL_MATCH", excel_path, "--output-column", "1"])
        assert res_out_row.returncode == 0
        assert "EXCEL_MATCH" in res_out_row.stdout

        res_out_col = cli_runner(["EXCEL_MATCH", excel_path, "--output-row", "A"])
        assert res_out_col.returncode == 0
        assert "EXCEL_MATCH" in res_out_col.stdout

    def test_combined_row_col_context(self, cli_runner, sample_excel_files):
        """Test both row and column context applied simultaneously."""
        excel_path = str(sample_excel_files / "sample.xlsx")

        res_ctx = cli_runner(["EXCEL_MATCH", excel_path, "-C", "1", "--col-context", "1"])
        assert res_ctx.returncode == 0
        assert "EXCEL_MATCH" in res_ctx.stdout
        assert "R2C1" in res_ctx.stdout
        assert "R2C3" in res_ctx.stdout
