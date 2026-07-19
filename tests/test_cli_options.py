import pytest

def get_file_and_patterns(file_type, sample_text_files, sample_excel_files):
    if file_type == "text":
        path = str(sample_text_files / "sample.txt")
        return path, "apple", "APPLE", "pie", "nonexistent_pattern"
    else:
        path = str(sample_excel_files / "sample.xlsx")
        return path, "apple", "APPLE", "pie", "nonexistent_pattern"


@pytest.mark.parametrize("file_type", ["text", "excel"])
class TestCommonCLIOptions:

    def test_ignore_case(self, cli_runner, sample_text_files, sample_excel_files, file_type):
        """Test -i / --ignore-case option."""
        target_path, pattern_lower, pattern_upper, _, _ = get_file_and_patterns(
            file_type, sample_text_files, sample_excel_files
        )

        res_default = cli_runner([pattern_upper, target_path])
        assert res_default.returncode in (0, 1)

        res_icase = cli_runner(["-i", pattern_upper, target_path])
        assert res_icase.returncode == 0
        assert "apple pie" in res_icase.stdout.lower()
        assert "pineapple surprise" in res_icase.stdout.lower()

    def test_invert_match(self, cli_runner, sample_text_files, sample_excel_files, file_type):
        """Test -v / --invert-match option."""
        target_path, pattern_lower, _, _, _ = get_file_and_patterns(
            file_type, sample_text_files, sample_excel_files
        )

        res_v = cli_runner(["-v", "-i", pattern_lower, target_path])
        assert res_v.returncode == 0
        assert "cherry tart" in res_v.stdout.lower()
        assert "banana splits" in res_v.stdout.lower()
        assert "apple pie" not in res_v.stdout.lower()

    def test_count_only(self, cli_runner, sample_text_files, sample_excel_files, file_type):
        """Test -c / --count option."""
        target_path, pattern_lower, _, _, _ = get_file_and_patterns(
            file_type, sample_text_files, sample_excel_files
        )

        res_count = cli_runner(["-c", "-i", pattern_lower, target_path])
        assert res_count.returncode == 0
        # Output should contain count digits
        assert any(char.isdigit() for char in res_count.stdout)

    def test_files_with_matches(self, cli_runner, sample_text_files, sample_excel_files, file_type):
        """Test -l / --files-with-matches option."""
        target_path, pattern_lower, _, _, _ = get_file_and_patterns(
            file_type, sample_text_files, sample_excel_files
        )

        res_l = cli_runner(["-l", "-i", pattern_lower, target_path])
        assert res_l.returncode == 0
        assert target_path in res_l.stdout or "sample." in res_l.stdout
        assert "apple pie" not in res_l.stdout

    def test_files_without_match(self, cli_runner, sample_text_files, sample_excel_files, file_type):
        """Test -L / --files-without-match option."""
        target_path, _, _, _, nonexistent = get_file_and_patterns(
            file_type, sample_text_files, sample_excel_files
        )

        res_L = cli_runner(["-L", nonexistent, target_path])
        # Return code is 1 when no matches found, but -L prints the filename
        assert res_L.returncode == 1
        assert target_path in res_L.stdout or "sample." in res_L.stdout

    def test_word_regexp(self, cli_runner, sample_text_files, sample_excel_files, file_type):
        """Test -w / --word-regexp option."""
        target_path, _, _, _, _ = get_file_and_patterns(
            file_type, sample_text_files, sample_excel_files
        )

        res_w = cli_runner(["-w", "-i", "apple", target_path])
        assert res_w.returncode == 0
        assert "apple pie" in res_w.stdout.lower()
        assert "pineapple" not in res_w.stdout.lower()

    def test_line_regexp(self, cli_runner, sample_text_files, sample_excel_files, file_type):
        """Test -x / --line-regexp option."""
        target_path, _, _, _, _ = get_file_and_patterns(
            file_type, sample_text_files, sample_excel_files
        )

        # "apple pie" with -x matches exact line/cell "apple pie"
        res_x_full = cli_runner(["-x", "apple pie", target_path])
        assert res_x_full.returncode == 0
        assert "apple pie" in res_x_full.stdout

        # "apple" with -x matches nothing (return code 1)
        res_x_partial = cli_runner(["-x", "apple", target_path])
        assert res_x_partial.returncode == 1
        assert "apple pie" not in res_x_partial.stdout

    def test_only_matching(self, cli_runner, sample_text_files, sample_excel_files, file_type):
        """Test -o / --only-matching option."""
        target_path, _, _, _, _ = get_file_and_patterns(
            file_type, sample_text_files, sample_excel_files
        )

        res_o = cli_runner(["-o", "-i", "apple", target_path])
        assert res_o.returncode == 0
        lines = [line.strip() for line in res_o.stdout.strip().splitlines() if line.strip()]
        for line in lines:
            val = line.split(":")[-1].strip() if ":" in line else line.strip()
            assert val.lower() == "apple"

    def test_fixed_strings(self, cli_runner, sample_text_files, sample_excel_files, file_type):
        """Test -F / --fixed-strings option."""
        target_path, _, _, _, _ = get_file_and_patterns(
            file_type, sample_text_files, sample_excel_files
        )

        # Literal "apple.*" does not exist in target files -> returncode 1
        res_fixed = cli_runner(["-F", "apple.*", target_path])
        assert res_fixed.returncode == 1
        assert "apple pie" not in res_fixed.stdout

    def test_filename_headers(self, cli_runner, sample_text_files, sample_excel_files, file_type):
        """Test -h (no-filename) vs -H (with-filename)."""
        target_path, _, _, _, _ = get_file_and_patterns(
            file_type, sample_text_files, sample_excel_files
        )

        res_h = cli_runner(["-h", "cherry", target_path])
        assert res_h.returncode == 0
        assert target_path not in res_h.stdout

        res_H = cli_runner(["-H", "cherry", target_path])
        assert res_H.returncode == 0
        assert target_path in res_H.stdout or "sample." in res_H.stdout

    def test_location_controls(self, cli_runner, sample_text_files, sample_excel_files, file_type):
        """Test --no-location and --location-only."""
        target_path, _, _, _, _ = get_file_and_patterns(
            file_type, sample_text_files, sample_excel_files
        )

        res_no_loc = cli_runner(["--no-location", "cherry", target_path])
        assert res_no_loc.returncode == 0
        assert "cherry tart" in res_no_loc.stdout

        res_loc_only = cli_runner(["--location-only", "cherry", target_path])
        assert res_loc_only.returncode == 0
        assert "cherry tart" not in res_loc_only.stdout
