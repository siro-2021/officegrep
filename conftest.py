import os
import sys
import subprocess
import tempfile
import pytest
import openpyxl

MAIN_PY_PATH = os.path.abspath("main.py")

@pytest.fixture
def cli_runner():
    """Helper fixture to run main.py with specified CLI arguments."""
    def _run(args, input_str=None, cwd=None):
        cmd = [sys.executable, MAIN_PY_PATH] + args
        work_dir = cwd if cwd else os.getcwd()
        proc = subprocess.run(
            cmd,
            cwd=work_dir,
            input=input_str,
            text=True,
            capture_output=True,
            encoding="utf-8",
            errors="replace"
        )
        return proc
    return _run

@pytest.fixture
def sample_text_files(tmp_path):
    """Fixture providing sample text files in a temporary directory."""
    # 1. Standard text file
    std_file = tmp_path / "sample.txt"
    std_file.write_text(
        "apple pie\n"
        "banana splits\n"
        "cherry tart\n"
        "Apple crumble\n"
        "PINEAPPLE SURPRISE\n",
        encoding="utf-8"
    )

    # 2. Long line file
    long_file = tmp_path / "long.txt"
    long_file.write_text(
        "A" * 100 + "MATCH_LONG" + "B" * 100 + "\n",
        encoding="utf-8"
    )

    # 3. Context test file
    ctx_file = tmp_path / "context.txt"
    ctx_file.write_text(
        "line 1\n"
        "line 2 MATCH_CTX\n"
        "line 3\n"
        "line 4\n"
        "line 5 MATCH_CTX\n"
        "line 6\n",
        encoding="utf-8"
    )

    # 4. UTF-8 BOM file
    bom_file = tmp_path / "bom.txt"
    with open(bom_file, "wb") as f:
        f.write(b"\xef\xbb\xbfSTART_BOM_MATCH content\n")

    # 5. Null data file
    null_file = tmp_path / "null_data.txt"
    with open(null_file, "wb") as f:
        f.write(b"first record\x00second RECORD match\x00third record\x00")

    return tmp_path

@pytest.fixture
def sample_excel_files(tmp_path):
    """Fixture providing sample Excel (.xlsx) files in a temporary directory."""
    wb = openpyxl.Workbook()
    
    # Sheet 1: Summary
    ws1 = wb.active
    ws1.title = "Summary"
    data_ws1 = [
        ["Header1", "Header2", "Header3"],
        ["apple pie", 10, "Red fruit"],
        ["banana splits", 20, "Yellow fruit"],
        ["cherry tart", 15, "Red fruit"],
        ["Apple crumble", 30, "Baked dessert"],
        ["PINEAPPLE SURPRISE", 50, "Tropical fruit"]
    ]
    for row in data_ws1:
        ws1.append(row)

    # Sheet 2: Draft
    ws2 = wb.create_sheet(title="Draft")
    data_ws2 = [
        ["Draft Data"],
        ["apple crisp"],
        ["secret notes"]
    ]
    for row in data_ws2:
        ws2.append(row)

    # Sheet 3: ContextSheet (for row/col context testing)
    ws3 = wb.create_sheet(title="ContextSheet")
    data_ws3 = [
        ["R1C1", "R1C2", "R1C3"],
        ["R2C1", "EXCEL_MATCH", "R2C3"],
        ["R3C1", "R3C2", "R3C3"],
    ]
    for row in data_ws3:
        ws3.append(row)

    xlsx_path = tmp_path / "sample.xlsx"
    wb.save(xlsx_path)

    return tmp_path
