import os
import pytest

class TestTextFeatures:

    def test_bom_file_reading(self, cli_runner, sample_text_files):
        """Test reading UTF-8 file with BOM header."""
        bom_file = str(sample_text_files / "bom.txt")

        res_bom = cli_runner(["START_BOM_MATCH", bom_file])
        assert res_bom.returncode == 0
        assert "START_BOM_MATCH" in res_bom.stdout

    def test_auto_encoding(self, cli_runner, sample_text_files):
        """Test --encoding=auto option."""
        bom_file = str(sample_text_files / "bom.txt")

        res_auto = cli_runner(["--encoding=auto", "START_BOM_MATCH", bom_file])
        assert res_auto.returncode == 0
        assert "START_BOM_MATCH" in res_auto.stdout

    def test_null_data(self, cli_runner, sample_text_files):
        """Test -z / --null-data option for zero-byte record separator."""
        null_file = str(sample_text_files / "null_data.txt")

        res_null = cli_runner(["-z", "-i", "RECORD match", null_file])
        assert res_null.returncode == 0
        assert "second RECORD match" in res_null.stdout
        assert "third record" not in res_null.stdout

    def test_text_only(self, cli_runner, sample_text_files):
        """Test -I / --text-only / --text-files option."""
        std_file = str(sample_text_files / "sample.txt")

        res_text_only = cli_runner(["-I", "apple", std_file])
        assert res_text_only.returncode == 0
        assert "apple pie" in res_text_only.stdout

    def test_context_lines_text(self, cli_runner, sample_text_files):
        """Test line context (-A, -B, -C) on text files."""
        ctx_file = str(sample_text_files / "context.txt")

        res_ctx = cli_runner(["MATCH_CTX", ctx_file, "-C", "1"])
        assert res_ctx.returncode == 0
        assert "line 1" in res_ctx.stdout
        assert "line 2 MATCH_CTX" in res_ctx.stdout
        assert "line 3" in res_ctx.stdout

    def test_after_context_text(self, cli_runner, tmp_path):
        """Test -A / --after-context option on text files."""
        f = tmp_path / "after.txt"
        f.write_text("line 1\nline 2 MATCH_A\nline 3\nline 4\n", encoding="utf-8")

        res = cli_runner(["MATCH_A", str(f), "-A", "1"])
        assert res.returncode == 0
        assert "line 2 MATCH_A" in res.stdout
        assert "line 3" in res.stdout
        assert "line 1" not in res.stdout
        assert "line 4" not in res.stdout

    def test_before_context_text(self, cli_runner, tmp_path):
        """Test -B / --before-context option on text files."""
        f = tmp_path / "before.txt"
        f.write_text("line 1\nline 2 MATCH_B\nline 3\nline 4\n", encoding="utf-8")

        res = cli_runner(["MATCH_B", str(f), "-B", "1"])
        assert res.returncode == 0
        assert "line 1" in res.stdout
        assert "line 2 MATCH_B" in res.stdout
        assert "line 3" not in res.stdout
        assert "line 4" not in res.stdout

    def test_include_exclude_file_filters(self, cli_runner, tmp_path):
        """Test --include and --exclude options."""
        sub = tmp_path / "flt"
        sub.mkdir()
        (sub / "test1.txt").write_text("FIND_ME\n", encoding="utf-8")
        (sub / "test2.log").write_text("FIND_ME\n", encoding="utf-8")
        (sub / "skip.txt").write_text("FIND_ME\n", encoding="utf-8")

        res_inc = cli_runner(["-r", "-H", "FIND_ME", str(sub), "--include", "*.txt"])
        assert res_inc.returncode == 0
        assert "test1.txt" in res_inc.stdout
        assert "skip.txt" in res_inc.stdout
        assert "test2.log" not in res_inc.stdout

        res_exc = cli_runner(["-r", "-H", "FIND_ME", str(sub), "--include", "*.txt", "--exclude", "skip.txt"])
        assert res_exc.returncode == 0
        assert "test1.txt" in res_exc.stdout
        assert "skip.txt" not in res_exc.stdout

    def test_exclude_dir_filter(self, cli_runner, tmp_path):
        """Test --exclude-dir option."""
        d1 = tmp_path / "dir_a"
        d2 = tmp_path / "dir_b"
        d1.mkdir()
        d2.mkdir()
        (d1 / "f1.txt").write_text("DIR_KEYWORD\n", encoding="utf-8")
        (d2 / "f2.txt").write_text("DIR_KEYWORD\n", encoding="utf-8")

        res_ex_dir = cli_runner(["-r", "-H", "DIR_KEYWORD", str(tmp_path), "--exclude-dir", "dir_b"])
        assert res_ex_dir.returncode == 0
        assert "dir_a" in res_ex_dir.stdout
        assert "dir_b" not in res_ex_dir.stdout

    def test_color_options(self, cli_runner, sample_text_files):
        """Test --color / --colour (always, never) options."""
        std_file = str(sample_text_files / "sample.txt")

        # --color=always should include ANSI escape codes (\x1b[)
        res_always = cli_runner(["--color=always", "apple", std_file])
        assert res_always.returncode == 0
        assert "\x1b[" in res_always.stdout

        # --color=never should NOT include ANSI escape codes
        res_never = cli_runner(["--color=never", "apple", std_file])
        assert res_never.returncode == 0
        assert "\x1b[" not in res_never.stdout

    def test_quiet_silent_options(self, cli_runner, sample_text_files):
        """Test -q / --quiet / --silent option."""
        std_file = str(sample_text_files / "sample.txt")

        # Match found -> return code 0, empty stdout
        res_q_match = cli_runner(["-q", "apple", std_file])
        assert res_q_match.returncode == 0
        assert res_q_match.stdout == ""

        # Match not found -> return code 1, empty stdout
        res_q_nomatch = cli_runner(["--silent", "nonexistent", std_file])
        assert res_q_nomatch.returncode == 1
        assert res_q_nomatch.stdout == ""

    def test_no_messages_option(self, cli_runner, tmp_path):
        """Test -s / --no-messages option for error message suppression."""
        non_existent_file = str(tmp_path / "missing_file.txt")

        # Without -s: stderr should contain error message
        res_default = cli_runner(["pattern", non_existent_file])
        assert res_default.returncode != 0
        assert "officegrep:" in res_default.stderr or "No such file" in res_default.stderr

        # With -s / --no-messages: stderr error message should be suppressed
        res_no_msg = cli_runner(["-s", "pattern", non_existent_file])
        assert res_no_msg.returncode != 0
        assert res_no_msg.stderr == ""

    def test_files_from(self, cli_runner, tmp_path):
        """Test --files-from option."""
        f1 = tmp_path / "a.txt"
        f2 = tmp_path / "b.txt"
        f1.write_text("target line 1\n", encoding="utf-8")
        f2.write_text("target line 2\n", encoding="utf-8")

        list_file = tmp_path / "list.txt"
        list_file.write_text(f"{f1}\n{f2}\n", encoding="utf-8")

        res = cli_runner(["target", "--files-from", str(list_file)])
        assert res.returncode == 0
        assert "a.txt" in res.stdout
        assert "b.txt" in res.stdout

    def test_max_line_length(self, cli_runner, sample_text_files):
        """Test -M / --max-line-length option."""
        long_file = str(sample_text_files / "long.txt")

        res = cli_runner(["MATCH_LONG", long_file, "-M", "20"])
        assert res.returncode == 0
        assert "..." in res.stdout
        assert "A" * 50 not in res.stdout

    def test_group_separator(self, cli_runner, tmp_path):
        """Test --group-separator and --no-group-separator options."""
        sep_file = tmp_path / "sep.txt"
        sep_file.write_text("line 1 MATCH\nline 2\nline 3\nline 4\nline 5 MATCH\n", encoding="utf-8")

        res_custom = cli_runner(["MATCH", str(sep_file), "-C", "1", "--group-separator", "===SEP==="])
        assert res_custom.returncode == 0
        assert "===SEP===" in res_custom.stdout

        res_no = cli_runner(["MATCH", str(sep_file), "-C", "1", "--no-group-separator"])
        assert res_no.returncode == 0
        assert "--" not in res_no.stdout
        assert "===SEP===" not in res_no.stdout

    def test_basic_regexp(self, cli_runner, tmp_path):
        """Test -G / --basic-regexp option."""
        f1 = tmp_path / "bre.txt"
        f1.write_text("foo+bar\nfoobar\nfoo(bar)\n", encoding="utf-8")

        res_bre = cli_runner(["-G", "foo+bar", str(f1)])
        assert res_bre.returncode == 0
        assert "foo+bar" in res_bre.stdout

    def test_gitignore_exclusion(self, cli_runner, tmp_path):
        """Test .gitignore exclusion and --no-git-ignore."""
        sub_dir = tmp_path / "repo"
        sub_dir.mkdir()

        (sub_dir / ".gitignore").write_text("ignored.txt\n*.log\n!keep.log\n", encoding="utf-8")
        (sub_dir / "ignored.txt").write_text("TARGET_KEYWORD\n", encoding="utf-8")
        (sub_dir / "test.log").write_text("TARGET_KEYWORD\n", encoding="utf-8")
        (sub_dir / "keep.log").write_text("TARGET_KEYWORD\n", encoding="utf-8")
        (sub_dir / "normal.txt").write_text("TARGET_KEYWORD\n", encoding="utf-8")

        res_gi = cli_runner(["-r", "TARGET_KEYWORD", str(sub_dir)])
        assert res_gi.returncode == 0
        assert "ignored.txt" not in res_gi.stdout
        assert "test.log" not in res_gi.stdout
        assert "keep.log" in res_gi.stdout
        assert "normal.txt" in res_gi.stdout

        res_no_gi = cli_runner(["-r", "TARGET_KEYWORD", str(sub_dir), "--no-git-ignore"])
        assert res_no_gi.returncode == 0
        assert "ignored.txt" in res_no_gi.stdout
        assert "test.log" in res_no_gi.stdout

    def test_max_depth(self, cli_runner, tmp_path):
        """Test --max-depth option."""
        d1 = tmp_path / "level1"
        d2 = d1 / "level2"
        d3 = d2 / "level3"
        d3.mkdir(parents=True)

        f1 = d1 / "file1.txt"
        f2 = d2 / "file2.txt"
        f3 = d3 / "file3.txt"

        for f in (f1, f2, f3):
            f.write_text("DEPTH_SEARCH_KEYWORD\n", encoding="utf-8")

        res1 = cli_runner(["-r", "-H", "DEPTH_SEARCH_KEYWORD", str(d1), "--max-depth", "1"])
        assert res1.returncode == 0
        assert "file1.txt" in res1.stdout
        assert "file2.txt" not in res1.stdout
        assert "file3.txt" not in res1.stdout

        res2 = cli_runner(["-r", "-H", "DEPTH_SEARCH_KEYWORD", str(d1), "--max-depth", "2"])
        assert res2.returncode == 0
        assert "file1.txt" in res2.stdout
        assert "file2.txt" in res2.stdout
        assert "file3.txt" not in res2.stdout

    def test_relative_and_absolute_paths(self, cli_runner, tmp_path):
        """Test --relative and --absolute path options."""
        f1 = tmp_path / "path_test.txt"
        f1.write_text("PATH_KEYWORD\n", encoding="utf-8")

        res_rel = cli_runner(["-H", "--relative", "PATH_KEYWORD", str(f1)])
        assert res_rel.returncode == 0
        rel_expected = os.path.relpath(str(f1))
        assert rel_expected in res_rel.stdout

        res_abs = cli_runner(["-H", "--absolute", "PATH_KEYWORD", str(f1)])
        assert res_abs.returncode == 0
        abs_expected = os.path.abspath(str(f1))
        assert abs_expected in res_abs.stdout

    def test_stdin_label(self, cli_runner):
        """Test --label option for stdin."""
        res = cli_runner(["--label", "my_custom_stream.log", "-H", "STDIN_DATA"], input_str="STDIN_DATA line 1\n")
        assert res.returncode == 0
        assert "my_custom_stream.log" in res.stdout
        assert "(standard input)" not in res.stdout
