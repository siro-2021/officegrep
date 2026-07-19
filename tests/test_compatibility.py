import os
import pytest

from main import (
    convert_bre_to_python_regex,
    truncate_text,
    to_windows_long_path,
    should_use_color,
    should_exclude_sheet,
)

class TestCompatibilityFeatures:

    def test_bre_conversion(self):
        """Test conversion of Basic Regular Expressions (BRE) to Python regex."""
        assert convert_bre_to_python_regex(r"foo+bar") == r"foo\+bar"
        assert convert_bre_to_python_regex(r"foo\(bar\)") == r"foo(bar)"
        assert convert_bre_to_python_regex(r"a\|b") == r"a|b"

    def test_truncate_text(self):
        """Test line/text truncation helper."""
        assert truncate_text("Hello World", 5) == "Hello..."
        assert truncate_text("Hello World", 0) == "Hello World"
        assert truncate_text("Hi", 10) == "Hi"

    def test_force_color_env(self):
        """Test environment variables for color forcing."""
        os.environ["FORCE_COLOR"] = "1"
        assert should_use_color("auto") is True
        del os.environ["FORCE_COLOR"]

        os.environ["CLICOLOR_FORCE"] = "1"
        assert should_use_color("auto") is True
        del os.environ["CLICOLOR_FORCE"]

    def test_sheet_filtering_logic(self):
        """Test sheet filtering utility logic."""
        assert should_exclude_sheet("Sheet2", ["Sheet1"], []) is True
        assert should_exclude_sheet("Sheet1", ["Sheet1"], []) is False
        assert should_exclude_sheet("Draft_1", [], ["*Draft*"]) is True
        assert should_exclude_sheet("Data_1", [], ["*Draft*"]) is False

    def test_windows_long_path(self):
        """Test Windows long path prefixing utility."""
        short_path = "C:\\foo\\bar.txt"
        assert to_windows_long_path(short_path) == short_path
        long_path = "C:\\" + "a" * 250 + "\\file.txt"
        if os.name == "nt":
            assert to_windows_long_path(long_path).startswith("\\\\?\\")
