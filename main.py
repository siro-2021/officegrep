#!/usr/bin/env python3
import os
import sys
import re
import fnmatch
import glob

import locale
from pathlib import Path, PurePath
from importlib.metadata import version, PackageNotFoundError
import configargparse
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string

def get_version() -> str:
    # 1. Try to get version from installed package metadata
    try:
        return version("officegrep")
    except PackageNotFoundError:
        pass

    # 2. Try to get version from source tree's pyproject.toml when running uninstalled
    try:
        pyproject_path = Path(__file__).parent / "pyproject.toml"
        if pyproject_path.exists():
            import tomllib
            with open(pyproject_path, "rb") as f:
                data = tomllib.load(f)
                return data.get("project", {}).get("version", "unknown")
    except Exception:
        pass

    return "unknown"

VERSION = get_version()

class Colors:
    MATCH = "\033[1;31m"      # Bold Red
    FILENAME = "\033[35m"     # Magenta
    LOCATION = "\033[32m"     # Green
    SEPARATOR = "\033[36m"    # Cyan
    RESET = "\033[0m"

def enable_windows_ansi_support():
    if os.name == "nt":
        try:
            import ctypes
            kernel32 = ctypes.windll.kernel32
            handle = kernel32.GetStdHandle(-11)
            mode = ctypes.c_ulong()
            if kernel32.GetConsoleMode(handle, ctypes.byref(mode)):
                kernel32.SetConsoleMode(handle, mode.value | 0x0004)
        except Exception:
            pass

def init_colors_from_env():
    grep_colors = os.environ.get("GREP_COLORS")
    grep_color = os.environ.get("GREP_COLOR")

    if grep_colors:
        parts = grep_colors.split(":")
        for part in parts:
            if "=" in part:
                k, v = part.split("=", 1)
                k = k.strip()
                v = v.strip()
                if v:
                    code = f"\033[{v}m"
                    if k in ("ms", "mt", "cx", "rv"):
                        Colors.MATCH = code
                    elif k == "fn":
                        Colors.FILENAME = code
                    elif k == "ln":
                        Colors.LOCATION = code
                    elif k == "se":
                        Colors.SEPARATOR = code
    elif grep_color:
        v = grep_color.strip()
        if v:
            Colors.MATCH = f"\033[{v}m"

def should_use_color(color_arg):
    if color_arg == "never":
        return False
    if color_arg == "always":
        return True
    if os.environ.get("NO_COLOR"):
        return False
    if os.environ.get("FORCE_COLOR") not in (None, "", "0", "false", "FALSE") or \
       os.environ.get("CLICOLOR_FORCE") not in (None, "", "0", "false", "FALSE"):
        return True
    return sys.stdout.isatty()

def colorize(text, color_code, use_color):
    if not use_color or not text:
        return text
    return f"{color_code}{text}{Colors.RESET}"

def configure_output_newline(newline_option):
    if newline_option == "native":
        return
    newline_char = "\n" if newline_option == "lf" else "\r\n"
    try:
        if hasattr(sys.stdout, "reconfigure"):
            sys.stdout.reconfigure(newline=newline_char)
    except Exception:
        pass

def to_windows_long_path(path_str):
    if os.name != "nt" or not path_str or path_str == "-":
        return path_str
    if path_str.startswith("\\\\?\\") or path_str.startswith("//?/"):
        return path_str
    try:
        abs_p = os.path.abspath(path_str)
        if len(abs_p) >= 240:
            if abs_p.startswith("\\\\"):
                return "\\\\?\\UNC\\" + abs_p[2:]
            else:
                return "\\\\?\\" + abs_p
    except Exception:
        pass
    return path_str

def truncate_text(text, max_len):
    if max_len > 0 and text and len(text) > max_len:
        return text[:max_len] + "..."
    return text

def convert_bre_to_python_regex(pat):
    result = []
    i = 0
    n = len(pat)
    while i < n:
        c = pat[i]
        if c == "\\":
            if i + 1 < n:
                nxt = pat[i+1]
                if nxt in ("+", "?", "|", "(", ")", "{", "}"):
                    result.append(nxt)
                    i += 2
                    continue
                else:
                    result.append("\\" + nxt)
                    i += 2
                    continue
            else:
                result.append("\\\\")
                i += 1
                continue
        elif c in ("+", "?", "|", "(", ")", "{", "}"):
            result.append("\\" + c)
            i += 1
        else:
            result.append(c)
            i += 1
    return "".join(result)

def should_exclude_sheet(sheet_name, include_sheets, exclude_sheets, glob_case="os"):
    for pat in exclude_sheets:
        if match_glob(sheet_name, pat, glob_case):
            return True
    if include_sheets:
        matched = False
        for pat in include_sheets:
            if match_glob(sheet_name, pat, glob_case):
                matched = True
                break
        if not matched:
            return True
    return False

class GitIgnoreMatcher:
    def __init__(self, root_dir, rules):
        self.root_dir = normalize_path(os.path.abspath(root_dir))
        self.rules = rules  # list of (pattern, is_negation, is_dir_only)

    @classmethod
    def parse_file(cls, gitignore_path):
        rules = []
        try:
            with open(gitignore_path, "r", encoding="utf-8", errors="replace") as f:
                for line in f:
                    line = line.strip()
                    if not line or line.startswith("#"):
                        continue
                    is_negation = False
                    if line.startswith("!"):
                        is_negation = True
                        line = line[1:].strip()
                    if not line:
                        continue
                    is_dir_only = line.endswith("/")
                    if is_dir_only:
                        line = line[:-1]
                    rules.append((line, is_negation, is_dir_only))
        except Exception:
            pass
        return cls(os.path.dirname(gitignore_path), rules)

    def matches(self, filepath, is_dir=False):
        norm_fp = normalize_path(os.path.abspath(filepath))
        if not norm_fp.startswith(self.root_dir):
            return None
        rel_p = norm_fp[len(self.root_dir):].lstrip("/")
        if not rel_p:
            return None
        
        ignored = None
        base_name = os.path.basename(rel_p)
        for pattern, is_negation, is_dir_only in self.rules:
            if is_dir_only and not is_dir:
                continue
            matched = False
            if "/" in pattern:
                norm_pat = pattern.lstrip("/")
                if match_glob(rel_p, norm_pat, sensitivity="os") or match_glob(rel_p, f"*/{norm_pat}", sensitivity="os"):
                    matched = True
            else:
                if match_glob(base_name, pattern, sensitivity="os") or match_glob(rel_p, pattern, sensitivity="os"):
                    matched = True
            if matched:
                ignored = not is_negation
        return ignored

def format_path_separator(path_str, sep_choice="native", relative=False, absolute=False):
    if not path_str or path_str == "-" or path_str.startswith("("):
        return path_str
    if relative:
        try:
            path_str = os.path.relpath(path_str)
        except Exception:
            pass
    elif absolute:
        try:
            path_str = os.path.abspath(path_str)
        except Exception:
            pass
    if sep_choice == "native":
        return path_str
    if path_str.startswith("\\\\") or path_str.startswith("//"):
        if sep_choice in ("slash", "/"):
            return "//" + path_str[2:].replace("\\", "/")
        elif sep_choice in ("backslash", "\\"):
            return "\\\\" + path_str[2:].replace("/", "\\")
    if sep_choice in ("slash", "/"):
        return path_str.replace("\\", "/")
    elif sep_choice in ("backslash", "\\"):
        return path_str.replace("/", "\\")
    return path_str

def format_display_path(path_str, args):
    if not args:
        return format_path_separator(path_str)
    sep_choice = getattr(args, "path_separator", "native")
    relative = getattr(args, "relative", False) or getattr(args, "relative_path", False)
    absolute = getattr(args, "absolute", False) or getattr(args, "absolute_path", False)
    return format_path_separator(path_str, sep_choice=sep_choice, relative=relative, absolute=absolute)

def normalize_path(path_str):
    if not path_str:
        return path_str
    if path_str.startswith("\\\\") or path_str.startswith("//"):
        return "//" + path_str[2:].replace("\\", "/")
    return path_str.replace("\\", "/")

def match_glob(name, pattern, sensitivity="os"):
    norm_name = normalize_path(name)
    norm_pattern = normalize_path(pattern)
    if sensitivity == "sensitive":
        return fnmatch.fnmatchcase(norm_name, norm_pattern)
    elif sensitivity == "insensitive":
        return fnmatch.fnmatchcase(norm_name.lower(), norm_pattern.lower())
    else:
        if os.name == 'nt':
            return fnmatch.fnmatch(norm_name.lower(), norm_pattern.lower())
        return fnmatch.fnmatch(norm_name, norm_pattern)

def expand_path_entry(path_entry, glob_case="os", include_hidden=False, sandbox=False):
    if path_entry == "-":
        return ["-"]
    if sandbox:
        expanded_entry = os.path.expanduser(path_entry)
    else:
        expanded_entry = os.path.expanduser(os.path.expandvars(path_entry))
    if glob.has_magic(expanded_entry) or not os.path.exists(expanded_entry):

        kwargs = {"recursive": True}
        if sys.version_info >= (3, 11):
            kwargs["include_hidden"] = include_hidden
        matched = glob.glob(expanded_entry, **kwargs)
        if not matched:
            return []
        matched.sort()
        return matched
    else:
        return [expanded_entry]

def classify_file(filepath):
    _, ext = os.path.splitext(filepath.lower())
    if ext in [".xlsx", ".xlsm"]:
        return "EXCEL"
    try:
        with open(filepath, "rb") as f:
            chunk = f.read(8192)
            if b"\x00" in chunk:
                return "BINARY"
            return "TEXT"
    except Exception:
        return "BINARY"





def highlight_matches(line, patterns, use_color):
    if not use_color or not patterns:
        return line
    ranges = []
    for pat in patterns:
        for m in pat.finditer(line):
            ranges.append((m.start(), m.end()))
    if not ranges:
        return line
    ranges.sort(key=lambda r: r[0])
    merged = []
    for start, end in ranges:
        if not merged or start > merged[-1][1]:
            merged.append([start, end])
        else:
            merged[-1][1] = max(merged[-1][1], end)
    result = []
    last_idx = 0
    for start, end in merged:
        result.append(line[last_idx:start])
        result.append(colorize(line[start:end], Colors.MATCH, True))
        last_idx = end
    result.append(line[last_idx:])
    return "".join(result)

def get_parser():
    parser = configargparse.ArgumentParser(
        prog="officegrep",
        description="Search text and Excel files for a pattern, like grep, with location info.",
        formatter_class=configargparse.ArgumentDefaultsHelpFormatter,
        add_help=False,
        default_config_files=["~/.officegreprc", "~/.config/officegrep/config"],
        ignore_unknown_config_file_keys=True
    )

    parser.add_argument("--config", "--config-file", is_config_file=True, help="Path to a configuration file.")
    parser.add_argument("--help", action="help", help="show this help message and exit")
    parser.add_argument("pattern", metavar="PATTERN", nargs="?", default=None,
                        help="The string or regex pattern to search for. Can specify multiple patterns for OR search wrapped in brackets, e.g. '[pattern1,pattern2]'.")
    parser.add_argument("path", nargs="*", default=[], help="The file or directory paths to search in (use '-' or omit for standard input).")

    parser.add_argument("--version", action="version", version=f"officegrep {VERSION}")
    parser.add_argument("--verbose", action="store_true", help="Display verbose run execution details.")
    parser.add_argument("-i", "--ignore-case", action="store_true", help="Ignore case distinctions.")
    parser.add_argument("-r", "--recursive", action="store_true", help="Search directories recursively, without following symbolic links.")
    parser.add_argument("-R", "--dereference-recursive", action="store_true", help="Search directories recursively, following all symbolic links.")
    parser.add_argument("--dereference", action="store_true", help="Follow symbolic links when performing recursive directory search.")
    parser.add_argument("-d", "--directories", choices=["read", "recurse", "skip"], default=None,
                        help="Analyze directories: 'read' (treat directory as file), 'recurse' (recursively search), 'skip' (silently skip directories).")
    parser.add_argument("-T", "--initial-tab", action="store_true",
                        help="Make tabs line up (if needed) for visual alignment.")
    parser.add_argument("--encoding", default=None,
                        help="Specify text file encoding (e.g. utf-8, cp932, euc-jp). Overrides default encoding autodetection.")

    parser.add_argument("--regex", "-E", "--extended-regexp", "-P", "--perl-regexp", action="store_true",
                        help="Treat pattern as a regular expression.")
    parser.add_argument("-F", "--fixed-strings", action="store_true",
                        help="Interpret PATTERNS as fixed strings, not regular expressions.")
    parser.add_argument("-l", "--files-with-matches", action="store_true", help="Only print the names of files with matching lines/cells.")
    parser.add_argument("-L", "--files-without-match", action="store_true", help="Only print the names of files that contain no matches.")
    parser.add_argument("-Z", "--null", action="store_true",
                        help="Output a zero byte (NUL character) instead of the character that normally follows a file name.")

    parser.add_argument("-v", "--invert-match", action="store_true", help="Invert the sense of matching, to select non-matching lines/cells.")
    parser.add_argument("-x", "--line-regexp", action="store_true", help="Force PATTERN to match only whole lines/cell values.")
    parser.add_argument("-h", "--no-filename", action="store_true", help="Suppress the prefixing of file names on output.")
    parser.add_argument("-H", "--with-filename", action="store_true",
                        help="Print the file name for each match. This is the default when there is more than one file to search.")
    parser.add_argument("-c", "--count", action="store_true", help="Only print a count of matching lines/cells per file.")
    parser.add_argument("-w", "--word-regexp", action="store_true", help="Force PATTERN to match only whole words.")
    parser.add_argument("-o", "--only-matching", action="store_true", help="Show only the part of a line/cell that matches PATTERN.")
    parser.add_argument("-n", "--line-number", action="store_true",
                        help="Prefix each line of output with the 1-based line number (enabled by default).")
    parser.add_argument("--no-location", action="store_true", help="Suppress line numbers in text files, and sheet names/cell references in Excel files.")
    parser.add_argument("--location-only", action="store_true", help="Only print the locations of matches, omitting the contents.")
    parser.add_argument("--no-sheetname", action="store_true", help="Suppress sheet names in Excel output.")
    parser.add_argument("--color", "--colour", choices=["always", "never", "auto"], default="auto",
                        nargs="?", const="always",
                        help="Use markers to highlight the matching strings, file names, and line numbers; WHEN is 'always', 'never', or 'auto'.")
    parser.add_argument("-B", "--before-context", "--before-row", type=int, default=0,
                        help="Print NUM lines/rows of leading context before matching lines/cells.")
    parser.add_argument("-A", "--after-context", "--after-row", type=int, default=0,
                        help="Print NUM lines/rows of trailing context after matching lines/cells.")
    parser.add_argument("-C", "--context", "--row-context", type=int, default=0,
                        help="Print NUM lines/rows of output context.")
    parser.add_argument("--before-col", type=int, default=0,
                        help="Print NUM columns of leading context to the left of matching cells.")
    parser.add_argument("--after-col", type=int, default=0,
                        help="Print NUM columns of trailing context to the right of matching cells.")
    parser.add_argument("--col-context", type=int, default=0,
                        help="Print NUM columns of output context to the left and right of matching cells.")
    parser.add_argument("-q", "--quiet", "--silent", action="store_true",
                        help="Quiet mode. Do not write anything to standard output. Exit immediately with status 0 if any match is found.")
    parser.add_argument("-s", "--no-messages", action="store_true",
                        help="Suppress error messages about nonexistent or unreadable files.")

    parser.add_argument("-m", "--max-count", type=int, default=0,
                        help="Stop reading a file after NUM matching lines/cells.")
    parser.add_argument("-f", "--file", action="append", default=[],
                        help="Obtain PATTERNS from FILE, one per line. Can be specified multiple times.")
    parser.add_argument("-e", "--regexp", action="append", default=[], dest="regexp",
                        help="Use PATTERN as the pattern to search for. Can be specified multiple times for OR search.")
    parser.add_argument("--regex-e", action="append", default=[], dest="regex_e",
                        help="Use PATTERN as a regex pattern, regardless of the global --regex flag. Can be specified multiple times.")
    parser.add_argument("--include", action="append", default=[],
                        help="Search only files whose base name matches PATTERN (using glob wildcards like * or ?). Can be specified multiple times.")
    parser.add_argument("--exclude", action="append", default=[],
                        help="Skip files whose base name matches PATTERN (using glob wildcards like * or ?). Can be specified multiple times.")
    parser.add_argument("--exclude-dir", action="append", default=[],
                        help="Skip directories matching PATTERN. Can be specified multiple times.")
    parser.add_argument("--no-default-exclude", action="store_true",
                        help="Disable default exclusions (VCS/IDE directories and OS/Office metadata files).")
    parser.add_argument("--path-separator", "--path-sep", choices=["slash", "backslash", "native"], default="native",
                        help="Set path separator in output ('slash' for '/', 'backslash' for '\\', 'native' for OS default).")
    parser.add_argument("--newline", choices=["lf", "crlf", "native"], default="native",
                        help="Set line ending character for standard output ('lf' for '\\n', 'crlf' for '\\r\\n', 'native' for OS default).")

    parser.add_argument("--glob-case-sensitivity", "--glob-case", choices=["sensitive", "insensitive", "os"], default="os",
                        help="Set case sensitivity for glob patterns in --include, --exclude, and --exclude-dir ('sensitive', 'insensitive', or 'os').")
    parser.add_argument("--hidden", action="store_true",
                        help="Include hidden files (filenames starting with '.') in wildcard matching and directory searches.")
    parser.add_argument("--text-only", "--text-files", "-I", action="store_true",
                        help="Process only text files (skip Excel and binary files).")
    parser.add_argument("--excel-only", "--excel-files", action="store_true",
                        help="Process only Excel spreadsheets (.xlsx, .xlsm; skip text and binary files).")
    parser.add_argument("--line-buffered", action="store_true",
                        help="Use line buffering on output (flush output immediately after every line or match).")
    parser.add_argument("--stdin-encoding", default=None,
                        help="Specify text encoding for standard input (e.g. utf-8, cp932, utf-16le). Overrides default encoding autodetection.")
    parser.add_argument("--files-from", default=None,
                        help="Read target file list from FILE (use '-' for standard input).")
    parser.add_argument("-M", "--max-line-length", "--max-columns", type=int, default=0,
                        help="Truncate printed line/cell text if longer than NUM characters.")
    parser.add_argument("--group-separator", default="--",
                        help="Set group separator string for context lines (default: '--').")
    parser.add_argument("--no-group-separator", action="store_true",
                        help="Do not print group separators between context blocks.")
    parser.add_argument("-G", "--basic-regexp", action="store_true",
                        help="Interpret pattern as a POSIX Basic Regular Expression (BRE).")
    parser.add_argument("--sheet", action="append", default=[],
                        help="Search only Excel worksheets matching PATTERN (supports wildcards * and ?). Can be specified multiple times.")
    parser.add_argument("--exclude-sheet", action="append", default=[],
                        help="Skip Excel worksheets matching PATTERN (supports wildcards * and ?). Can be specified multiple times.")
    parser.add_argument("--relative", "--relative-path", action="store_true",
                        help="Format output file paths relative to current working directory.")
    parser.add_argument("--absolute", "--absolute-path", action="store_true",
                        help="Format output file paths as absolute paths.")
    parser.add_argument("--label", default=None,
                        help="Use LABEL as the display name for standard input.")
    parser.add_argument("-z", "--null-data", action="store_true",
                        help="Treat input data as a set of lines, each terminated by a NUL byte instead of a newline.")
    parser.add_argument("--max-depth", type=int, default=None,
                        help="Descend at most NUM levels of directories.")
    parser.add_argument("--git-ignore", action="store_true", dest="git_ignore", default=True,
                        help="Respect .gitignore files during directory search (enabled by default).")
    parser.add_argument("--no-git-ignore", action="store_false", dest="git_ignore",
                        help="Do not respect .gitignore files during directory search.")

    parser.add_argument("--output-column", default=None,
                        help="Output the column containing the match transposed (Excel xlsx/xlsm only). Takes rows (e.g. 5, 5,10, or 5:10).")
    parser.add_argument("--output-row", default=None,
                        help="Output the row containing the match (Excel xlsx/xlsm only). Takes columns (e.g. C, C,K, or C:K).")
    parser.add_argument("--order-by-column", "--col-order", action="store_true",
                        help="Order --output-row columns in natural A->Z order instead of placing target cell value first.")

    parser.add_argument("--search-column", help="Limit search to specified column(s) (Excel xlsx/xlsm only). Takes columns (e.g. K, C,K, or C:K).")
    parser.add_argument("--search-row", help="Limit search to specified row(s) (Excel xlsx/xlsm only). Takes rows (e.g. 3, 3,5, or 3:5).")
    parser.add_argument("--allow-large-files", action="store_true",
                        help="Allow processing of large Excel files (>50MB) without size limitation warning.")
    parser.add_argument("--force-unsafe-regex", action="store_true",
                        help="Force execution of potentially unsafe regular expressions (vulnerable to ReDoS).")
    parser.add_argument("--sandbox", action="store_true",
                        help="Run in sandbox mode (disables env variable expansion and restricts search to paths under current directory or specified root).")
    return parser

def parse_search_columns(col_str, arg_name="--search-column"):
    if not col_str:
        return None
    if col_str.startswith('[') and col_str.endswith(']'):
        col_str = col_str[1:-1]
    cols = set()
    for part in col_str.split(','):
        part_stripped = part.strip().upper()
        if not part_stripped:
            continue
        if ':' in part_stripped:
            subparts = part_stripped.split(':')
            if len(subparts) != 2:
                print(f"Error: Invalid range format '{part_stripped}' in {arg_name}", file=sys.stderr)
                sys.exit(1)
            try:
                start_idx = column_index_from_string(subparts[0].strip())
                end_idx = column_index_from_string(subparts[1].strip())
                if start_idx > end_idx:
                    start_idx, end_idx = end_idx, start_idx
                cols.update(range(start_idx, end_idx + 1))
            except ValueError:
                print(f"Error: Invalid column identifier in range '{part_stripped}' in {arg_name}", file=sys.stderr)
                sys.exit(1)
        else:
            try:
                cols.add(column_index_from_string(part_stripped))
            except ValueError:
                print(f"Error: Invalid column identifier '{part_stripped}' in {arg_name}", file=sys.stderr)
                sys.exit(1)
    return cols

def parse_search_rows(row_str, arg_name="--search-row"):
    if not row_str:
        return None
    if row_str.startswith('[') and row_str.endswith(']'):
        row_str = row_str[1:-1]
    rows = set()
    for part in row_str.split(','):
        part_stripped = part.strip()
        if not part_stripped:
            continue
        if ':' in part_stripped:
            subparts = part_stripped.split(':')
            if len(subparts) != 2:
                print(f"Error: Invalid range format '{part_stripped}' in {arg_name}", file=sys.stderr)
                sys.exit(1)
            try:
                start = int(subparts[0].strip())
                end = int(subparts[1].strip())
                if start > end:
                    start, end = end, start
                rows.update(range(start, end + 1))
            except ValueError:
                print(f"Error: Invalid row number in range '{part_stripped}' in {arg_name}", file=sys.stderr)
                sys.exit(1)
        else:
            try:
                rows.add(int(part_stripped))
            except ValueError:
                print(f"Error: Invalid row number '{part_stripped}' in {arg_name}", file=sys.stderr)
                sys.exit(1)
    return rows

def is_potentially_unsafe_regex(pattern):
    # Check for nested quantifiers like (a+)+, (a*)*, (a|b+)+, or repeating groups
    nested_quantifiers = [
        r"\([^)]*[\*\+\{\}][^)]*\)[\*\+\{\}]",  # e.g., (a+)+ or (a*)*
        r"\[[^\]]*[\*\+\{\}][^\]]*\][\*\+\{\}]",  # e.g., [a-z+]+
        r"(\.\*){2,}",                            # e.g., .*.*
        r"(\.\+){2,}",                            # e.g., .+.+
    ]
    for nq in nested_quantifiers:
        if re.search(nq, pattern):
            return True
            
    try:
        depth = 0
        has_quantifier_at_depth = {}
        for idx, char in enumerate(pattern):
            if char == '\\':
                continue
            elif char == '(':
                depth += 1
                has_quantifier_at_depth[depth] = False
            elif char == ')':
                if depth > 0:
                    inner_has_q = has_quantifier_at_depth.get(depth, False)
                    is_outer_q = False
                    if idx + 1 < len(pattern) and pattern[idx + 1] in ('*', '+', '?'):
                        is_outer_q = True
                    elif idx + 1 < len(pattern) and pattern[idx + 1] == '{':
                        is_outer_q = True
                    
                    if inner_has_q and is_outer_q:
                        return True
                    
                    if inner_has_q and depth - 1 > 0:
                        has_quantifier_at_depth[depth - 1] = True
                    depth -= 1
            elif char in ('*', '+', '{'):
                if depth > 0:
                    has_quantifier_at_depth[depth] = True
    except Exception:
        pass
        
    return False

def compile_patterns(pattern_input, is_regex, ignore_case, line_regexp=False, word_regexp=False, is_bre=False, args=None):
    if isinstance(pattern_input, list):
        raw_patterns = pattern_input
    else:
        if not is_regex and not is_bre and pattern_input.startswith('[') and pattern_input.endswith(']'):
            raw_patterns = pattern_input[1:-1].split(',')
        else:
            raw_patterns = [pattern_input]
        
    patterns = []
    flags = re.IGNORECASE if ignore_case else 0
    for p in raw_patterns:
        p_stripped = p.strip()
        if is_bre:
            pattern_str = convert_bre_to_python_regex(p_stripped)
        elif is_regex:
            pattern_str = p_stripped
        else:
            pattern_str = re.escape(p_stripped)
            
        if line_regexp:
            pattern_str = f"^{pattern_str}$"
            
        if word_regexp and p_stripped:
            lead_b = r"\b" if re.match(r"^\w", p_stripped) else ""
            trail_b = r"\b" if re.search(r"\w$", p_stripped) else ""
            pattern_str = f"{lead_b}{pattern_str}{trail_b}"
            
        if is_regex and not getattr(args, "force_unsafe_regex", False):
            if is_potentially_unsafe_regex(pattern_str):
                print(f"Error: The pattern '{p_stripped}' is identified as potentially unsafe (could cause ReDoS). "
                      f"Use --force-unsafe-regex to run it anyway.", file=sys.stderr)
                sys.exit(1)
            
        try:
            patterns.append(re.compile(pattern_str, flags))
        except re.error as e:
            print(f"Error: Invalid regular expression '{p_stripped}': {e}", file=sys.stderr)
            sys.exit(1)
    return patterns

def search_text_lines(content, display_name, patterns, args):
    disp_filepath = format_display_path(display_name, args)
    match_count = 0
    matched_indices = []
    line_matches = {}
    max_len = getattr(args, "max_line_length", 0)
    
    for line_num, line in enumerate(content, start=1):
        clean_line = line.rstrip("\r\n\0")
        
        if args.only_matching:
            matches = []
            for pat in patterns:
                for match in pat.finditer(clean_line):
                    matches.append((match.start(), match.group()))
            
            if args.invert_match:
                matches = []
                
            if matches:
                matches.sort(key=lambda x: x[0])
                matched_indices.append(line_num)
                line_matches[line_num] = [m[1] for m in matches]
                match_count += len(matches)
        else:
            is_match = any(pat.search(clean_line) for pat in patterns)
            if args.invert_match:
                is_match = not is_match
                
            if is_match:
                matched_indices.append(line_num)
                line_matches[line_num] = True
                match_count += 1
                
        if args.max_count > 0 and len(matched_indices) >= args.max_count:
            break

    if args.files_output_mode in ["with_matches", "without_match"] and match_count > 0:
        return True

    if not args.count and args.files_output_mode == "normal":
        before_ctx = max(args.before_context, args.context)
        after_ctx = max(args.after_context, args.context)
        
        filepath_colored = colorize(disp_filepath, Colors.FILENAME, args.use_color)
        sep_colon_str = ":\t" if getattr(args, "initial_tab", False) else ":"
        sep_dash_str = "-\t" if getattr(args, "initial_tab", False) else "-"
        sep_colon = colorize(sep_colon_str, Colors.SEPARATOR, args.use_color)
        sep_dash = colorize(sep_dash_str, Colors.SEPARATOR, args.use_color)

        
        if before_ctx > 0 or after_ctx > 0:
            to_print = {}
            for m_idx in matched_indices:
                start_b = max(1, m_idx - before_ctx)
                for b_idx in range(start_b, m_idx):
                    if b_idx not in to_print:
                        to_print[b_idx] = False
                to_print[m_idx] = True
                end_a = min(len(content), m_idx + after_ctx)
                for a_idx in range(m_idx + 1, end_a + 1):
                    if a_idx not in to_print:
                        to_print[a_idx] = False
                        
            last_printed = 0
            sorted_indices = sorted(to_print.keys())
            for idx in sorted_indices:
                if last_printed > 0 and idx > last_printed + 1:
                    if not getattr(args, "no_group_separator", False):
                        group_sep = getattr(args, "group_separator", "--")
                        print(colorize(group_sep, Colors.SEPARATOR, args.use_color))
                    
                is_match_line = to_print[idx]
                clean_line = truncate_text(content[idx - 1].rstrip("\r\n\0"), max_len)
                
                sep = sep_colon if is_match_line else sep_dash
                parts = []
                if args.show_filename:
                    parts.append(filepath_colored)
                if args.show_location:
                    parts.append(colorize(str(idx), Colors.LOCATION, args.use_color))
                prefix = sep.join(parts) + sep if parts else ""
                
                if is_match_line:
                    if args.only_matching:
                        for matched_text in line_matches[idx]:
                            matched_text = truncate_text(matched_text, max_len)
                            matched_colored = colorize(matched_text, Colors.MATCH, args.use_color)
                            if args.location_only:
                                print(prefix.rstrip(":-\t"))
                            else:
                                print(f"{prefix}{matched_colored}")
                    else:
                        line_disp = highlight_matches(clean_line, patterns, args.use_color)
                        if args.location_only:
                            print(prefix.rstrip(":-\t"))
                        else:
                            print(f"{prefix}{line_disp}")
                else:
                    if args.location_only:
                        print(prefix.rstrip(":-\t"))
                    else:
                        print(f"{prefix}{clean_line}")
                last_printed = idx
        else:
            for idx in matched_indices:
                parts = []
                if args.show_filename:
                    parts.append(filepath_colored)
                if args.show_location:
                    parts.append(colorize(str(idx), Colors.LOCATION, args.use_color))
                prefix = sep_colon.join(parts) + sep_colon if parts else ""
                
                clean_line = truncate_text(content[idx - 1].rstrip("\r\n\0"), max_len)
                if args.only_matching:
                    for matched_text in line_matches[idx]:
                        matched_text = truncate_text(matched_text, max_len)
                        matched_colored = colorize(matched_text, Colors.MATCH, args.use_color)
                        if args.location_only:
                            print(prefix.rstrip(":"))
                        else:
                            print(f"{prefix}{matched_colored}")
                else:
                    line_disp = highlight_matches(clean_line, patterns, args.use_color)
                    if args.location_only:
                        print(prefix.rstrip(":"))
                    else:
                        print(f"{prefix}{line_disp}")

    limit_reached = args.max_count > 0 and len(matched_indices) >= args.max_count
    if args.count and limit_reached and args.verbose:
        print(f"[Verbose] Match count reached max-count limit ({args.max_count}) in: {disp_filepath}", file=sys.stderr)

    if args.count:
        filepath_colored = colorize(disp_filepath, Colors.FILENAME, args.use_color)
        sep_colon_str = ":\t" if getattr(args, "initial_tab", False) else ":"
        sep_colon = colorize(sep_colon_str, Colors.SEPARATOR, args.use_color)
        if not args.show_filename:
            print(f"{match_count}")
        else:
            print(f"{filepath_colored}{sep_colon}{match_count}")

    if getattr(args, "line_buffered", False):
        sys.stdout.flush()

    return match_count > 0


def search_text_file(filepath, patterns, args):
    disp_filepath = format_display_path(filepath, args)
    if args.verbose:
        print(f"[Verbose] Searching text file: {disp_filepath}", file=sys.stderr)
        
    if getattr(args, "encoding", None) and args.encoding != "auto":
        encodings = [args.encoding]
    else:
        preferred = locale.getpreferredencoding(False) if hasattr(locale, "getpreferredencoding") else None
        encodings = ["utf-8-sig", "utf-8", "utf-16", "cp932", "euc-jp", "shift_jis"]
        if preferred and preferred.lower() not in [e.lower() for e in encodings]:
            encodings.append(preferred)

    content = None
    used_encoding = None
    
    for enc in encodings:
        try:
            with open(filepath, "r", encoding=enc) as f:
                if getattr(args, "null_data", False):
                    text = f.read()
                    content = text.split("\0")
                else:
                    content = f.readlines()
                used_encoding = enc
                break
        except UnicodeDecodeError:
            continue
            
    if content is None:
        try:
            with open(filepath, "r", encoding="utf-8-sig", errors="replace") as f:
                if getattr(args, "null_data", False):
                    text = f.read()
                    content = text.split("\0")
                else:
                    content = f.readlines()
                used_encoding = "utf-8-sig (fallback)"
        except Exception as e:
            if not args.no_messages:
                if args.verbose:
                    print(f"[Verbose] Failed to read {filepath}: {e}", file=sys.stderr)
                else:
                    err_str = getattr(e, "strerror", str(e))
                    print(f"officegrep: {filepath}: {err_str}", file=sys.stderr)
            return False

    if args.verbose and used_encoding:
        print(f"[Verbose] Decoded {filepath} using {used_encoding}", file=sys.stderr)

    return search_text_lines(content, filepath, patterns, args)

def search_stdin(patterns, args):
    stdin_label = getattr(args, "label", None) or "(standard input)"
    if args.verbose:
        print(f"[Verbose] Searching standard input ({stdin_label})", file=sys.stderr)
    raw_data = None
    try:
        if hasattr(sys.stdin, "buffer"):
            raw_data = sys.stdin.buffer.read()
    except Exception:
        raw_data = None

    if raw_data is not None and len(raw_data) > 0:
        if getattr(args, "stdin_encoding", None):
            encodings = [args.stdin_encoding]
        elif getattr(args, "encoding", None) and args.encoding != "auto":
            encodings = [args.encoding]
        else:
            encodings = ["utf-8-sig", "utf-8", "utf-16", "cp932", "euc-jp", "shift_jis"]

        content = None
        for enc in encodings:
            try:
                text = raw_data.decode(enc)
                if getattr(args, "null_data", False):
                    content = text.split("\0")
                else:
                    content = text.splitlines(keepends=True)
                break
            except UnicodeDecodeError:
                continue
        if content is None:
            text = raw_data.decode("utf-8-sig", errors="replace")
            if getattr(args, "null_data", False):
                content = text.split("\0")
            else:
                content = text.splitlines(keepends=True)
    else:
        try:
            if hasattr(sys.stdin, "reconfigure"):
                sys.stdin.reconfigure(errors="replace")
            if getattr(args, "null_data", False):
                text = sys.stdin.read()
                content = text.split("\0")
            else:
                content = sys.stdin.readlines()
        except Exception as e:
            if args.verbose:
                print(f"[Verbose] Failed to read standard input: {e}", file=sys.stderr)
            return False

    return search_text_lines(content, stdin_label, patterns, args)


def format_value(val):
    return str(val) if val is not None else ""

def format_range_values(vals):
    return ", ".join(format_value(v) for v in vals)

def build_excel_prefix(filepath, sheet_name, cell_ref, is_match=True, args=None):
    use_color = getattr(args, "use_color", False) if args else False
    show_filename = getattr(args, "show_filename", True) if args else True
    no_sheetname = getattr(args, "no_sheetname", False) if args else False
    show_location = getattr(args, "show_location", True) if args else True
    
    filepath_colored = colorize(filepath, Colors.FILENAME, use_color)
    sheet_colored = colorize(sheet_name, Colors.LOCATION, use_color)
    cell_colored = colorize(cell_ref, Colors.LOCATION, use_color)
    
    sep_char = ":" if is_match else "-"
    sep_colored = colorize(sep_char, Colors.SEPARATOR, use_color)
    
    parts = []
    if show_filename and filepath:
        parts.append(filepath_colored)
    if not no_sheetname and sheet_name:
        parts.append(sheet_colored)
        
    base_prefix = colorize(":", Colors.SEPARATOR, use_color).join(parts) if parts else ""
    
    if not show_location:
        return base_prefix
        
    if base_prefix:
        return f"{base_prefix}{sep_colored}{cell_colored}"
    else:
        return f"{cell_colored}"

def format_row_context(sheet, hit_r_idx, hit_c_idx, target_cols, hit_val_colored, patterns, args):
    order_by_column = getattr(args, "order_by_column", False) or getattr(args, "col_order", False)
    
    items = []
    for c in sorted(list(target_cols)):
        if c == hit_c_idx:
            continue
        cell_val = sheet.cell(row=hit_r_idx, column=c).value
        if cell_val is None:
            continue
        col_letter = get_column_letter(c)
        ref_str = colorize(f"{col_letter}{hit_r_idx}", Colors.LOCATION, args.use_color)
        val_str = str(cell_val)
        items.append((c, f"{ref_str}: {val_str}"))

    if not items:
        return hit_val_colored

    sep_pipe = colorize(" | ", Colors.SEPARATOR, args.use_color)

    if order_by_column:
        hit_col_letter = get_column_letter(hit_c_idx)
        hit_ref_str = colorize(f"{hit_col_letter}{hit_r_idx}", Colors.LOCATION, args.use_color)
        hit_item = (hit_c_idx, f"{hit_ref_str}: {hit_val_colored}")
        all_items = items + [hit_item]
        all_items.sort(key=lambda x: x[0])
        return sep_pipe.join(x[1] for x in all_items)
    else:
        extra_str = sep_pipe.join(x[1] for x in items)
        return f"{hit_val_colored}{sep_pipe}{extra_str}"

def search_excel_file(filepath, patterns, args):
    disp_filepath = format_display_path(filepath, args)
    if args.verbose:
        print(f"[Verbose] Searching Excel file: {disp_filepath}", file=sys.stderr)
        
    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
    except Exception as e:
        if not args.no_messages:
            if args.verbose:
                print(f"[Verbose] Failed to load Excel file {disp_filepath}: {e}", file=sys.stderr)
            else:
                err_str = getattr(e, "strerror", str(e))
                print(f"officegrep: {disp_filepath}: {err_str}", file=sys.stderr)
        return False
        
    # Check for sparse sheet DoS (extreme row/col counts)
    if not getattr(args, "allow_large_files", False):
        for sheet in wb.worksheets:
            max_r = sheet.max_row
            max_c = sheet.max_column
            if (max_r is not None and max_r > 100000) or (max_c is not None and max_c > 1000):
                if not args.no_messages:
                    print(f"officegrep: {filepath}: Skipped because worksheet '{sheet.title}' dimensions are too large ({max_r}x{max_c}). Use --allow-large-files to process it.", file=sys.stderr)
                return False
        
    output_rows = parse_search_rows(args.output_column, "--output-column") if args.output_column else None
    output_cols = parse_search_columns(args.output_row, "--output-row") if args.output_row else None
    search_cols = parse_search_columns(args.search_column, "--search-column")
    search_rows = parse_search_rows(args.search_row, "--search-row")
    
    before_r = max(args.before_context, args.context)
    after_r = max(args.after_context, args.context)
    before_c = max(args.before_col, args.col_context)
    after_c = max(args.after_col, args.col_context)

    search_cols = parse_search_columns(args.search_column, "--search-column")
    search_rows = parse_search_rows(args.search_row, "--search-row")

    before_r = max(args.before_context, args.context)
    after_r = max(args.after_context, args.context)
    before_c = max(args.before_col, args.col_context)
    after_c = max(args.after_col, args.col_context)

    limit_reached = False
    match_count = 0
    printed_block_count = 0

    for sheet in wb.worksheets:
        if limit_reached:
            break

        if should_exclude_sheet(sheet.title, getattr(args, "sheet", []), getattr(args, "exclude_sheet", []), args.glob_case_sensitivity):
            continue

        def get_cells_to_scan(s, s_rows, s_cols):
            if s_rows is not None:
                for r in sorted(s_rows):
                    if r > s.max_row:
                        continue
                    cols = sorted(s_cols) if s_cols is not None else range(1, s.max_column + 1)
                    for c in cols:
                        if c > s.max_column:
                            continue
                        yield r, c, s.cell(row=r, column=c)
            else:
                for r, row in enumerate(s.iter_rows(values_only=False), start=1):
                    for c, cell in enumerate(row, start=1):
                        if s_cols is not None and c not in s_cols:
                            continue
                        yield r, c, cell

        for r_idx, c_idx, cell in get_cells_to_scan(sheet, search_rows, search_cols):
            if limit_reached:
                break
            val = cell.value
            if val is None:
                continue
            val_str = str(val)
            
            matches = []
            if args.only_matching:
                for pat in patterns:
                    for match in pat.finditer(val_str):
                        matches.append((match.start(), match.group()))
                if args.invert_match:
                    matches = []
            else:
                is_match = any(pat.search(val_str) for pat in patterns)
                if args.invert_match:
                    is_match = not is_match
                if is_match:
                    matches = [(0, val_str)]

            if not matches:
                continue

            matches.sort(key=lambda x: x[0])
            for _, matched_text in matches:
                if args.files_output_mode in ["with_matches", "without_match"]:
                    return True

                match_count += 1
                if args.max_count > 0 and match_count >= args.max_count:
                    limit_reached = True

                if not args.count and args.files_output_mode == "normal":
                    col_letter = get_column_letter(c_idx)
                    cell_ref = f"{col_letter}{r_idx}"
                    
                    target_rows = set()
                    if output_rows is not None:
                        for r in sorted(output_rows):
                            if r != r_idx and r <= sheet.max_row:
                                target_rows.add(r)
                    elif before_r > 0 or after_r > 0:
                        start_r = max(1, r_idx - before_r)
                        end_r = min(sheet.max_row, r_idx + after_r)
                        for r in range(start_r, end_r + 1):
                            if r != r_idx:
                                target_rows.add(r)

                    target_cols = set()
                    if output_cols is not None:
                        for c in sorted(output_cols):
                            if c != c_idx and c <= sheet.max_column:
                                target_cols.add(c)
                    elif before_c > 0 or after_c > 0:
                        start_c = max(1, c_idx - before_c)
                        end_c = min(sheet.max_column, c_idx + after_c)
                        for c in range(start_c, end_c + 1):
                            if c != c_idx:
                                target_cols.add(c)

                    if target_rows and printed_block_count > 0:
                        print(colorize("--", Colors.SEPARATOR, args.use_color))
                    printed_block_count += 1

                    prefix_str = build_excel_prefix(disp_filepath, sheet.title, cell_ref, is_match=True, args=args)
                    sep_colon = colorize(":", Colors.SEPARATOR, args.use_color)
                    
                    matched_text_colored = colorize(matched_text, Colors.MATCH, args.use_color) if args.only_matching else highlight_matches(val_str, patterns, args.use_color)
                    
                    if target_cols and not args.location_only:
                        final_val_str = format_row_context(sheet, r_idx, c_idx, target_cols, matched_text_colored, patterns, args)
                    else:
                        final_val_str = matched_text_colored

                    if not args.show_location:
                        if args.location_only:
                            if prefix_str:
                                print(prefix_str)
                        else:
                            print(f"{prefix_str}{sep_colon} {final_val_str}" if prefix_str else final_val_str)
                    else:
                        if args.location_only:
                            print(prefix_str)
                        else:
                            print(f"{prefix_str}{sep_colon} {final_val_str}")

                    if target_rows and not args.location_only:
                        for ctx_r in sorted(list(target_rows)):
                            ctx_cell = sheet.cell(row=ctx_r, column=c_idx)
                            ctx_val = ctx_cell.value
                            if ctx_val is None:
                                continue
                            ctx_ref = f"{col_letter}{ctx_r}"
                            ctx_prefix = build_excel_prefix(disp_filepath, sheet.title, ctx_ref, is_match=False, args=args)
                            sep_dash = colorize("-", Colors.SEPARATOR, args.use_color)
                            ctx_val_str = str(ctx_val)
                            
                            if not args.show_location:
                                print(f"{ctx_prefix}{sep_dash} {ctx_val_str}" if ctx_prefix else ctx_val_str)
                            else:
                                print(f"{ctx_prefix}{sep_dash} {ctx_val_str}")

                if limit_reached:
                    break

    if args.count:
        filepath_colored = colorize(disp_filepath, Colors.FILENAME, args.use_color)
        sep_colon = colorize(":", Colors.SEPARATOR, args.use_color)
        if not args.show_filename:
            print(f"{match_count}")
        else:
            print(f"{filepath_colored}{sep_colon}{match_count}")

    return match_count > 0

def is_path_matched(norm_full_path, norm_base_name, pattern, sensitivity="os"):
    norm_pat = normalize_path(pattern)
    if "/" in norm_pat:
        if norm_pat.startswith("/"):
            return match_glob(norm_full_path, norm_pat, sensitivity)
        else:
            return (match_glob(norm_full_path, norm_pat, sensitivity) or
                    match_glob(norm_full_path, f"*/{norm_pat}", sensitivity) or
                    match_glob(norm_full_path, f"*{norm_pat}", sensitivity))
    else:
        return match_glob(norm_base_name, norm_pat, sensitivity)

def should_exclude(filepath, filename, exclude_patterns, include_patterns, no_default_exclude=False, glob_case="os", include_hidden=False):
    norm_filename = normalize_path(filename)
    norm_filepath = normalize_path(filepath)

    if not include_hidden and norm_filename.startswith(".") and not no_default_exclude:
        return True

    if os.name == "nt" and not include_hidden and not no_default_exclude:
        try:
            long_p = to_windows_long_path(filepath)
            st = os.stat(long_p)
            attrs = getattr(st, "st_file_attributes", 0)
            if attrs & 0x6:  # FILE_ATTRIBUTE_HIDDEN (0x2) | FILE_ATTRIBUTE_SYSTEM (0x4)
                return True
        except Exception:
            pass

    if not no_default_exclude:

        lower_name = norm_filename.lower()
        if (norm_filename.startswith("~$") or lower_name.endswith(".tmp") or
            norm_filename.endswith("~") or lower_name.endswith(".swp") or
            lower_name.endswith(".swo") or norm_filename.startswith(".#")):
            return True
            
        if lower_name in [".ds_store", "thumbs.db", "desktop.ini"]:
            return True
            
        path_parts = PurePath(filepath).parts
        if any(part in [".git", ".svn", ".idea", ".zed"] for part in path_parts):
            return True
            
    for pattern in exclude_patterns:
        if is_path_matched(norm_filepath, norm_filename, pattern, glob_case):
            return True
            
    if include_patterns:
        matched_include = False
        for pattern in include_patterns:
            if is_path_matched(norm_filepath, norm_filename, pattern, glob_case):
                matched_include = True
                break
        if not matched_include:
            return True
            
    return False


def load_patterns_from_files(files):
    patterns = []
    encodings = ["utf-8", "euc-jp", "cp932", "shift_jis"]
    
    for raw_filepath in files:
        filepath = os.path.expanduser(os.path.expandvars(raw_filepath))
        if not os.path.exists(filepath):
            print(f"Error: Pattern file not found: {filepath}", file=sys.stderr)
            sys.exit(2)
            
        content = None
        for enc in encodings:
            try:
                with open(filepath, "r", encoding=enc) as f:
                    content = f.readlines()
                    break
            except UnicodeDecodeError:
                continue
                
        if content is None:
            print(f"Error: Could not decode pattern file {filepath}. Please use UTF-8, EUC-JP, or Shift_JIS/CP932.", file=sys.stderr)
            sys.exit(2)
            
        for line in content:
            clean_line = line.rstrip("\r\n")
            if clean_line:
                patterns.append(clean_line)
                
    return patterns

def determine_files_output_mode(args):
    l_idx = -1
    L_idx = -1
    for idx, arg in enumerate(sys.argv):
        if arg in ["-l", "--files-with-matches"] or (arg.startswith("-") and not arg.startswith("--") and "l" in arg):
            l_idx = idx
        elif arg in ["-L", "--files-without-match"] or (arg.startswith("-") and not arg.startswith("--") and "L" in arg):
            L_idx = idx
            
    if l_idx != -1 or L_idx != -1:
        return "without_match" if L_idx > l_idx else "with_matches"

    if getattr(args, "files_with_matches", False):
        return "with_matches"
    if getattr(args, "files_without_match", False):
        return "without_match"

    return "normal"


def determine_is_regex(args):
    regex_flags = ["-E", "--extended-regexp", "-P", "--perl-regexp", "--regex", "-G", "--basic-regexp"]
    fixed_flags = ["-F", "--fixed-strings"]
    
    last_regex_idx = -1
    last_fixed_idx = -1
    
    for idx, arg in enumerate(sys.argv):
        if arg in regex_flags:
            last_regex_idx = idx
        elif arg in fixed_flags:
            last_fixed_idx = idx
            
    if last_regex_idx == -1 and last_fixed_idx == -1:
        return args.regex or getattr(args, "basic_regexp", False)
        
    return last_regex_idx > last_fixed_idx

def determine_show_location(args):
    location_flags = ["-n", "--line-number"]
    no_location_flags = ["--no-location"]
    
    last_location_idx = -1
    last_no_location_idx = -1
    
    for idx, arg in enumerate(sys.argv):
        if arg in location_flags:
            last_location_idx = idx
        elif arg in no_location_flags:
            last_no_location_idx = idx
            
    if last_location_idx == -1 and last_no_location_idx == -1:
        return not args.no_location
        
    return last_location_idx > last_no_location_idx

def determine_show_filename(is_multi_file):
    h_idx = -1
    H_idx = -1
    for idx, arg in enumerate(sys.argv):
        if arg in ["-h", "--no-filename"]:
            h_idx = idx
        elif arg in ["-H", "--with-filename"]:
            H_idx = idx
            
    if h_idx != -1 or H_idx != -1:
        return H_idx > h_idx
        
    return is_multi_file

def main():
    enable_windows_ansi_support()
    init_colors_from_env()

    parser = get_parser()
    args = parser.parse_args()
    configure_output_newline(args.newline)

    if args.files_from:
        if args.files_from == "-":
            raw = sys.stdin.read()
        else:
            if getattr(args, "sandbox", False):
                ff_file = os.path.expanduser(args.files_from)
            else:
                ff_file = os.path.expanduser(os.path.expandvars(args.files_from))
            ff_file = to_windows_long_path(ff_file)
            if not os.path.exists(ff_file):
                if not args.no_messages and not args.quiet:
                    print(f"officegrep: {args.files_from}: No such file or directory", file=sys.stderr)
                sys.exit(2)
            with open(ff_file, "r", encoding="utf-8", errors="replace") as f:
                raw = f.read()
        if "\0" in raw:
            entries = [e.strip() for e in raw.split("\0") if e.strip()]
        else:
            entries = [e.strip() for e in raw.splitlines() if e.strip()]
        args.path.extend(entries)

    if (args.file or args.regexp or args.regex_e) and args.pattern is not None:
        args.path.insert(0, args.pattern)
        args.pattern = None

    args.regex = determine_is_regex(args)
    args.show_location = determine_show_location(args)
    args.use_color = should_use_color(args.color)

    if args.line_buffered:
        try:
            if hasattr(sys.stdout, "reconfigure"):
                sys.stdout.reconfigure(line_buffering=True)
        except Exception:
            pass

    if not args.path:
        args.path = ["-"]

    if args.directories:
        dir_action = args.directories
    elif args.recursive or args.dereference_recursive:
        dir_action = "recurse"
    else:
        dir_action = "read"

    if args.pattern is None and not args.regexp and not args.regex_e and not args.file:
        parser.error("PATTERN is required when -e/--regexp, --regex-e, and -f/--file are not specified.")

    if args.quiet:
        sys.stdout = open(os.devnull, "w")
        sys.stderr = open(os.devnull, "w")
        
    file_patterns = load_patterns_from_files(args.file)
    patterns = []
    is_bre = getattr(args, "basic_regexp", False)
    if args.pattern is not None and args.pattern != "":
        patterns = compile_patterns(args.pattern, args.regex, args.ignore_case, args.line_regexp, args.word_regexp, is_bre=is_bre, args=args)
        
    if args.regexp:
        compiled_regexp = compile_patterns(args.regexp, args.regex, args.ignore_case, args.line_regexp, args.word_regexp, is_bre=is_bre, args=args)
        patterns.extend(compiled_regexp)

    if args.regex_e:
        compiled_regex_e = compile_patterns(args.regex_e, True, args.ignore_case, args.line_regexp, args.word_regexp, args=args)
        patterns.extend(compiled_regex_e)

    if file_patterns:
        compiled_file_patterns = compile_patterns(file_patterns, args.regex, args.ignore_case, args.line_regexp, args.word_regexp, is_bre=is_bre, args=args)
        patterns.extend(compiled_file_patterns)
        
    if not patterns:
        if not args.quiet:
            print("Error: No search pattern specified. Please provide PATTERN, -e/--regexp, --regex-e, or -f/--file.", file=sys.stderr)
        sys.exit(2)

    def process_file(filepath):
        file_type = classify_file(filepath)
        
        if args.text_only and file_type != "TEXT":
            if args.verbose:
                print(f"[Verbose] Skipped non-text file (--text-only): {filepath}", file=sys.stderr)
            return False
            
        if args.excel_only and file_type != "EXCEL":
            if args.verbose:
                print(f"[Verbose] Skipped non-Excel file (--excel-only): {filepath}", file=sys.stderr)
            return False

        if file_type == "TEXT" or (file_type == "BINARY" and getattr(args, "null_data", False)):
            return search_text_file(filepath, patterns, args)
        elif file_type == "EXCEL":
            if not getattr(args, "allow_large_files", False):
                try:
                    actual_path = to_windows_long_path(filepath)
                    file_size = os.path.getsize(actual_path)
                    if file_size > 50 * 1024 * 1024:  # 50MB
                        if not args.no_messages:
                            print(f"officegrep: {filepath}: Skipped because the file is large ({file_size / (1024*1024):.1f}MB). Use --allow-large-files to process it.", file=sys.stderr)
                        return False
                except Exception as e:
                    if args.verbose:
                        print(f"[Verbose] Failed to check file size for {filepath}: {e}", file=sys.stderr)
            return search_excel_file(filepath, patterns, args)
        else:
            if args.verbose:
                print(f"[Verbose] Skipped binary file: {filepath}", file=sys.stderr)
            return False

    gitignore_cache = {}
    files_to_search = []
    def is_safe_path(path_str):
        if not getattr(args, "sandbox", False):
            return True
        if path_str == "-":
            return True
        try:
            cwd_abs = os.path.realpath(os.getcwd())
            path_abs = os.path.realpath(path_str)
            common = os.path.commonpath([cwd_abs, path_abs])
            return common == cwd_abs
        except Exception:
            return False

    has_glob_error = False
    for path_entry in args.path:
        if getattr(args, "sandbox", False) and not is_safe_path(path_entry):
            if not args.no_messages and not args.quiet:
                print(f"officegrep: {path_entry}: Access denied in sandbox mode", file=sys.stderr)
            has_glob_error = True
            continue

        matched_paths = expand_path_entry(path_entry, glob_case=args.glob_case_sensitivity, include_hidden=args.hidden, sandbox=args.sandbox)
            
        if not matched_paths:
            if not args.quiet and not args.no_messages:
                disp_entry = format_path_separator(path_entry, getattr(args, "path_separator", "native"))
                print(f"officegrep: {disp_entry}: No such file or directory", file=sys.stderr)
            has_glob_error = True
            continue

            
        for p in matched_paths:
            if p == "-":
                files_to_search.append("-")
                continue
            if getattr(args, "sandbox", False) and not is_safe_path(p):
                if not args.no_messages and not args.quiet:
                    print(f"officegrep: {p}: Access denied in sandbox mode", file=sys.stderr)
                has_glob_error = True
                continue
            norm_p = os.path.normpath(p)

            if os.path.isfile(norm_p):
                if not should_exclude(norm_p, os.path.basename(norm_p), args.exclude, args.include, args.no_default_exclude, args.glob_case_sensitivity, args.hidden):
                    files_to_search.append(norm_p)
            elif os.path.isdir(norm_p):
                dir_name = os.path.basename(norm_p)
                norm_dir_path = normalize_path(norm_p)
                
                matched_exclude_dir = False
                for pattern in args.exclude_dir:
                    if is_path_matched(norm_dir_path, dir_name, pattern, args.glob_case_sensitivity):
                        matched_exclude_dir = True
                        break
                if matched_exclude_dir:
                    continue

                if dir_action == "skip":
                    continue
                elif dir_action == "recurse":
                    follow_links = args.dereference_recursive or args.dereference
                    visited_dirs = set()
                    
                    for root, dirs, files in os.walk(norm_p, followlinks=follow_links):
                        try:
                            real_root = os.path.realpath(root)
                        except Exception:
                            real_root = os.path.abspath(root)
                            
                        if real_root in visited_dirs:
                            dirs.clear()
                            continue
                        visited_dirs.add(real_root)

                        try:
                            rel_from_start = os.path.relpath(root, norm_p)
                        except Exception:
                            rel_from_start = "."
                        depth = 0 if rel_from_start == "." else len(PurePath(rel_from_start).parts)

                        if getattr(args, "max_depth", None) is not None and depth >= args.max_depth:
                            dirs.clear()
                            if depth > 0:
                                continue

                        gitignore_matchers = []
                        if getattr(args, "git_ignore", True):
                            curr = os.path.abspath(root)
                            start_abs = os.path.abspath(norm_p)
                            check_dir = curr
                            while True:
                                gi_file = os.path.join(check_dir, ".gitignore")
                                if os.path.isfile(gi_file):
                                    if gi_file not in gitignore_cache:
                                        gitignore_cache[gi_file] = GitIgnoreMatcher.parse_file(gi_file)
                                    gitignore_matchers.append(gitignore_cache[gi_file])
                                parent_dir = os.path.dirname(check_dir)
                                if check_dir == start_abs or parent_dir == check_dir:
                                    break
                                check_dir = parent_dir

                        pruned_dirs = []
                        for d in dirs:
                            full_d = os.path.join(root, d)
                            norm_d_path = normalize_path(full_d)
                            if not args.no_default_exclude and d in [".git", ".svn", ".idea", ".zed"]:
                                continue
                            matched_exclude = False
                            for pattern in args.exclude_dir:
                                if is_path_matched(norm_d_path, d, pattern, args.glob_case_sensitivity):
                                    matched_exclude = True
                                    break
                            if matched_exclude:
                                continue
                                
                            if gitignore_matchers:
                                gi_ignored = False
                                for m in gitignore_matchers:
                                    res = m.matches(full_d, is_dir=True)
                                    if res is not None:
                                        gi_ignored = res
                                        break
                                if gi_ignored:
                                    continue

                            pruned_dirs.append(d)
                        
                        dirs[:] = pruned_dirs
                        
                        for file in files:
                            full_path = os.path.join(root, file)
                            if gitignore_matchers:
                                gi_ignored = False
                                for m in gitignore_matchers:
                                    res = m.matches(full_path, is_dir=False)
                                    if res is not None:
                                        gi_ignored = res
                                        break
                                if gi_ignored:
                                    continue

                            if not should_exclude(full_path, file, args.exclude, args.include, args.no_default_exclude, args.glob_case_sensitivity, args.hidden):
                                files_to_search.append(full_path)
                elif dir_action == "read":
                    if not args.no_messages and not args.quiet:
                        disp_p = format_display_path(p, args)
                        print(f"officegrep: {disp_p}: Is a directory", file=sys.stderr)
                    for entry in os.scandir(norm_p):
                        if entry.is_file():
                            if not should_exclude(entry.path, entry.name, args.exclude, args.include, args.no_default_exclude, args.glob_case_sensitivity, args.hidden):
                                files_to_search.append(entry.path)

    files_to_search.sort()



    if not files_to_search:
        if has_glob_error:
            sys.exit(2)
        else:
            sys.exit(1)

    is_multi_file = len(files_to_search) > 1
    args.show_filename = determine_show_filename(is_multi_file)
    args.files_output_mode = determine_files_output_mode(args)


    has_any_match = False
    for fp in files_to_search:
        if fp == "-":
            matched = search_stdin(patterns, args)
        else:
            matched = process_file(fp)

        if matched:
            has_any_match = True
            
        if args.quiet:
            if matched:
                sys.exit(0)
            continue
            
        end_char = "\0" if args.null else "\n"
        if args.files_output_mode == "with_matches":
            if matched:
                disp_fp = format_display_path(fp, args)
                print(colorize(disp_fp, Colors.FILENAME, args.use_color), end=end_char)
                if args.null:
                    sys.stdout.flush()
        elif args.files_output_mode == "without_match":
            if not matched:
                disp_fp = format_display_path(fp, args)
                print(colorize(disp_fp, Colors.FILENAME, args.use_color), end=end_char)
                if args.null:
                    sys.stdout.flush()


                                
    if has_glob_error:
        sys.exit(2)

    if has_any_match:
        sys.exit(0)
    else:
        sys.exit(1)

if __name__ == "__main__":
    main()
