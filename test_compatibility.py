import os
import sys
import tempfile
import unittest
import openpyxl

from main import (
    get_parser, convert_bre_to_python_regex, truncate_text,
    to_windows_long_path, should_use_color, should_exclude_sheet
)

class TestCompatibilityFeatures(unittest.TestCase):
    def test_bre_conversion(self):
        # In BRE: + ? | ( ) { } are literal unless escaped with \
        # Escaped \+ \? \| \( \) \{ \} become special
        self.assertEqual(convert_bre_to_python_regex(r"foo+bar"), r"foo\+bar")
        self.assertEqual(convert_bre_to_python_regex(r"foo\(bar\)"), r"foo(bar)")
        self.assertEqual(convert_bre_to_python_regex(r"a\|b"), r"a|b")

    def test_truncate_text(self):
        self.assertEqual(truncate_text("Hello World", 5), "Hello...")
        self.assertEqual(truncate_text("Hello World", 0), "Hello World")
        self.assertEqual(truncate_text("Hi", 10), "Hi")

    def test_force_color_env(self):
        os.environ["FORCE_COLOR"] = "1"
        self.assertTrue(should_use_color("auto"))
        del os.environ["FORCE_COLOR"]

        os.environ["CLICOLOR_FORCE"] = "1"
        self.assertTrue(should_use_color("auto"))
        del os.environ["CLICOLOR_FORCE"]

    def test_sheet_filtering(self):
        self.assertTrue(should_exclude_sheet("Sheet2", ["Sheet1"], []))
        self.assertFalse(should_exclude_sheet("Sheet1", ["Sheet1"], []))
        self.assertTrue(should_exclude_sheet("Draft_1", [], ["*Draft*"]))
        self.assertFalse(should_exclude_sheet("Data_1", [], ["*Draft*"]))

    def test_windows_long_path(self):
        short_path = "C:\\foo\\bar.txt"
        self.assertEqual(to_windows_long_path(short_path), short_path)
        long_path = "C:\\" + "a" * 250 + "\\file.txt"
        if os.name == "nt":
            self.assertTrue(to_windows_long_path(long_path).startswith("\\\\?\\"))

if __name__ == "__main__":
    unittest.main()
