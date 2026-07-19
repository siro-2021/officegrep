#!/usr/bin/env python3
import os
import sys
import re
import fnmatch
import glob

from pathlib import PurePath
import configargparse
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string

VERSION = "0.1.0"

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
    return sys.stdout.isatty()

def colorize(text, color_code, use_color):
    if not use_color or not text:
        return text
    return f"{color_code}{text}{Colors.RESET}"

def format_path_separator(path_str, sep_choice):
    if not path_str or sep_choice == "native":
        return path_str
    if sep_choice in ("slash", "/"):
        return path_str.replace("\\", "/")
    elif sep_choice in ("backslash", "\\"):
        return path_str.replace("/", "\\")
    return path_str

def normalize_path(path_str):
    if not path_str:
        return path_str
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

def expand_path_entry(path_entry, glob_case="os", include_hidden=False):
    if path_entry == "-":
        return ["-"]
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
        add_help=False
    )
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
    parser.add_argument("--glob-case-sensitivity", "--glob-case", choices=["sensitive", "insensitive", "os"], default="os",
                        help="Set case sensitivity for glob patterns in --include, --exclude, and --exclude-dir ('sensitive', 'insensitive', or 'os').")
    parser.add_argument("--hidden", action="store_true",
                        help="Include hidden files (filenames starting with '.') in wildcard matching and directory searches.")
    parser.add_argument("--text-only", "--text-files", "-I", action="store_true",
                        help="Process only text files (skip Excel and binary files).")
    parser.add_argument("--excel-only", "--excel-files", action="store_true",
                        help="Process only Excel spreadsheets (.xlsx, .xlsm; skip text and binary files).")




    
    parser.add_argument("--output-column", default=None,
                        help="Output the column containing the match transposed (Excel xlsx/xlsm only). Takes rows (e.g. 5, 5,10, or 5:10).")
    parser.add_argument("--output-row", default=None,
                        help="Output the row containing the match (Excel xlsx/xlsm only). Takes columns (e.g. C, C,K, or C:K).")
    parser.add_argument("--search-column", help="Limit search to specified column(s) (Excel xlsx/xlsm only). Takes columns (e.g. K, C,K, or C:K).")
    parser.add_argument("--search-row", help="Limit search to specified row(s) (Excel xlsx/xlsm only). Takes rows (e.g. 3, 3,5, or 3:5).")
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

def compile_patterns(pattern_input, is_regex, ignore_case, line_regexp=False, word_regexp=False):
    if isinstance(pattern_input, list):
        raw_patterns = pattern_input
    else:
        if not is_regex and pattern_input.startswith('[') and pattern_input.endswith(']'):
            raw_patterns = pattern_input[1:-1].split(',')
        else:
            raw_patterns = [pattern_input]
        
    patterns = []
    flags = re.IGNORECASE if ignore_case else 0
    for p in raw_patterns:
        p_stripped = p.strip()
        if is_regex:
            pattern_str = p_stripped
        else:
            pattern_str = re.escape(p_stripped)
            
        if line_regexp:
            pattern_str = f"^{pattern_str}$"
            
        if word_regexp and p_stripped:
            lead_b = r"\b" if re.match(r"^\w", p_stripped) else ""
            trail_b = r"\b" if re.search(r"\w$", p_stripped) else ""
            pattern_str = f"{lead_b}{pattern_str}{trail_b}"
            
        try:
            patterns.append(re.compile(pattern_str, flags))
        except re.error as e:
            print(f"Error: Invalid regular expression '{p_stripped}': {e}", file=sys.stderr)
            sys.exit(1)
    return patterns

def search_text_lines(content, display_name, patterns, args):
    disp_filepath = format_path_separator(display_name, getattr(args, "path_separator", "native"))
    match_count = 0
    matched_indices = []
    line_matches = {}
    
    for line_num, line in enumerate(content, start=1):
        clean_line = line.rstrip("\r\n")
        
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
                    print(colorize("--", Colors.SEPARATOR, args.use_color))
                    
                is_match_line = to_print[idx]
                clean_line = content[idx - 1].rstrip("\r\n")
                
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
                
                if args.only_matching:
                    for matched_text in line_matches[idx]:
                        matched_colored = colorize(matched_text, Colors.MATCH, args.use_color)
                        if args.location_only:
                            print(prefix.rstrip(":"))
                        else:
                            print(f"{prefix}{matched_colored}")
                else:
                    clean_line = content[idx - 1].rstrip("\r\n")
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

    if args.verbose and match_count == 0:
        print(f"[Verbose] No matches found in: {disp_filepath}", file=sys.stderr)


    return match_count > 0

def search_text_file(filepath, patterns, args):
    disp_filepath = format_path_separator(filepath, getattr(args, "path_separator", "native"))
    if args.verbose:
        print(f"[Verbose] Searching text file: {disp_filepath}", file=sys.stderr)
        
    if getattr(args, "encoding", None):
        encodings = [args.encoding]
    else:
        encodings = ["utf-8", "euc-jp", "cp932", "shift_jis"]
    content = None
    used_encoding = None
    
    for enc in encodings:
        try:
            with open(filepath, "r", encoding=enc) as f:
                content = f.readlines()
                used_encoding = enc
                break
        except UnicodeDecodeError:
            continue
            
    if content is None:
        try:
            with open(filepath, "r", encoding="utf-8", errors="replace") as f:
                content = f.readlines()
                used_encoding = "utf-8 (fallback)"
        except Exception as e:
            if args.verbose:
                print(f"[Verbose] Failed to read {filepath}: {e}", file=sys.stderr)
            return False

    if args.verbose and used_encoding:
        print(f"[Verbose] Decoded {filepath} using {used_encoding}", file=sys.stderr)

    return search_text_lines(content, filepath, patterns, args)

def search_stdin(patterns, args):
    if args.verbose:
        print("[Verbose] Searching standard input", file=sys.stderr)
    try:
        if hasattr(sys.stdin, "reconfigure"):
            sys.stdin.reconfigure(errors="replace")
    except Exception:
        pass

    try:
        content = sys.stdin.readlines()
    except Exception as e:
        if args.verbose:
            print(f"[Verbose] Failed to read standard input: {e}", file=sys.stderr)
        return False

    return search_text_lines(content, "(standard input)", patterns, args)


def format_value(val):
    return str(val) if val is not None else ""

def format_range_values(vals):
    return ", ".join(format_value(v) for v in vals)

def handle_output_column(sheet, col_idx, hit_row_idx, output_rows, filepath, sheet_name, cell_ref, hit_val, patterns, args):
    col_letter = get_column_letter(col_idx)
    sorted_rows = sorted(list(output_rows))
    
    left_rows = [r for r in sorted_rows if r < hit_row_idx]
    right_rows = [r for r in sorted_rows if r > hit_row_idx]
    
    def get_range_label(rows):
        return ", ".join(str(r) for r in rows)
        
    left_part = ""
    if left_rows:
        left_vals = [sheet.cell(row=r, column=col_idx).value for r in left_rows]
        left_label = get_range_label(left_rows)
        left_part = f"Col {col_letter} ({left_label}): [{format_range_values(left_vals)}] | "
        
    right_part = ""
    if right_rows:
        right_vals = [sheet.cell(row=r, column=col_idx).value for r in right_rows]
        right_label = get_range_label(right_rows)
        right_part = f" | Col {col_letter} ({right_label}): [{format_range_values(right_vals)}]"
        
    parts = []
    if args.show_filename:
        parts.append(colorize(filepath, Colors.FILENAME, args.use_color))
    if not args.no_sheetname:
        parts.append(colorize(f"({sheet_name})", Colors.LOCATION, args.use_color))
    
    sep_colon_space = colorize(": ", Colors.SEPARATOR, args.use_color)
    prefix = " ".join(parts) + sep_colon_space if parts else ""
    cell_ref_colored = colorize(cell_ref, Colors.LOCATION, args.use_color)
    hit_val_colored = highlight_matches(hit_val, patterns, args.use_color) if not args.only_matching else colorize(hit_val, Colors.MATCH, args.use_color)
    print(f"{prefix}{left_part}{cell_ref_colored} -> {hit_val_colored}{right_part}")

def handle_output_row(sheet, hit_col_idx, row_idx, output_cols, filepath, sheet_name, cell_ref, hit_val, patterns, args):
    sorted_cols = sorted(list(output_cols))
    
    left_cols = [c for c in sorted_cols if c < hit_col_idx]
    right_cols = [c for c in sorted_cols if c > hit_col_idx]
    
    def get_range_label(cols):
        return ", ".join(get_column_letter(c) for c in cols)

    left_part = ""
    if left_cols:
        left_vals = [sheet.cell(row=row_idx, column=c).value for c in left_cols]
        left_label = get_range_label(left_cols)
        left_part = f"Row {row_idx} ({left_label}): [{format_range_values(left_vals)}] | "
        
    right_part = ""
    if right_cols:
        right_vals = [sheet.cell(row=row_idx, column=c).value for c in right_cols]
        right_label = get_range_label(right_cols)
        right_part = f" | Row {row_idx} ({right_label}): [{format_range_values(right_vals)}]"
        
    parts = []
    if args.show_filename:
        parts.append(colorize(filepath, Colors.FILENAME, args.use_color))
    if not args.no_sheetname:
        parts.append(colorize(f"({sheet_name})", Colors.LOCATION, args.use_color))
    
    sep_colon_space = colorize(": ", Colors.SEPARATOR, args.use_color)
    prefix = " ".join(parts) + sep_colon_space if parts else ""
    cell_ref_colored = colorize(cell_ref, Colors.LOCATION, args.use_color)
    hit_val_colored = highlight_matches(hit_val, patterns, args.use_color) if not args.only_matching else colorize(hit_val, Colors.MATCH, args.use_color)
    print(f"{prefix}{left_part}{cell_ref_colored} -> {hit_val_colored}{right_part}")

def search_excel_file(filepath, patterns, args):
    disp_filepath = format_path_separator(filepath, getattr(args, "path_separator", "native"))
    if args.verbose:
        print(f"[Verbose] Searching Excel file: {disp_filepath}", file=sys.stderr)
        
    try:
        wb = openpyxl.load_workbook(filepath, data_only=True)
    except Exception as e:
        if args.verbose:
            print(f"[Verbose] Failed to load Excel file {disp_filepath}: {e}", file=sys.stderr)
        return False


    output_rows = None
    if args.output_column and args.output_column != "":
        output_rows = parse_search_rows(args.output_column, "--output-column")
        
    output_cols = None
    if args.output_row and args.output_row != "":
        output_cols = parse_search_columns(args.output_row, "--output-row")

    search_cols = parse_search_columns(args.search_column, "--search-column")
    search_rows = parse_search_rows(args.search_row, "--search-row")

    before_r = max(args.before_context, args.context)
    after_r = max(args.after_context, args.context)
    before_c = max(args.before_col, args.col_context)
    after_c = max(args.after_col, args.col_context)

    limit_reached = False
    match_count = 0
    filepath_colored = colorize(disp_filepath, Colors.FILENAME, args.use_color)


    for sheet in wb.worksheets:
        if limit_reached:
            break
        sheet_title_colored = colorize(f"({sheet.title})", Colors.LOCATION, args.use_color)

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
            
            if args.only_matching:
                matches = []
                for pat in patterns:
                    for match in pat.finditer(val_str):
                        matches.append((match.start(), match.group()))
                
                if args.invert_match:
                    matches = []
                    
                if matches:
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
                            cell_ref_colored = colorize(cell_ref, Colors.LOCATION, args.use_color)
                            matched_text_colored = colorize(matched_text, Colors.MATCH, args.use_color)
                            
                            target_rows = None
                            if output_rows is not None:
                                target_rows = output_rows
                            elif before_r > 0 or after_r > 0:
                                target_rows = set()
                                start_r = max(1, r_idx - before_r)
                                end_r = min(sheet.max_row, r_idx + after_r)
                                for r in range(start_r, end_r + 1):
                                    if r != r_idx:
                                        target_rows.add(r)
                                        
                            target_cols = None
                            if output_cols is not None:
                                target_cols = output_cols
                            elif before_c > 0 or after_c > 0:
                                target_cols = set()
                                start_c = max(1, c_idx - before_c)
                                end_c = min(sheet.max_column, c_idx + after_c)
                                for c in range(start_c, end_c + 1):
                                    if c != c_idx:
                                        target_cols.add(c)
                            
                            if not args.show_location:
                                prefix = f"{filepath_colored}: " if args.show_filename else ""
                                if args.location_only:
                                    print(prefix.rstrip(": "))
                                else:
                                    print(f"{prefix}{matched_text_colored}")
                            else:
                                parts = []
                                if args.show_filename:
                                    parts.append(filepath_colored)
                                if not args.no_sheetname:
                                    parts.append(sheet_title_colored)
                                prefix_base = " ".join(parts)
                                
                                if args.location_only:
                                    prefix = f"{prefix_base}: {cell_ref_colored}" if prefix_base else f"{cell_ref_colored}"
                                    print(prefix)
                                else:
                                    if target_rows:
                                        handle_output_column(
                                            sheet, c_idx, r_idx, target_rows,
                                            disp_filepath, sheet.title, cell_ref, matched_text, patterns, args
                                        )
                                    elif target_cols:
                                        handle_output_row(
                                            sheet, c_idx, r_idx, target_cols,
                                            disp_filepath, sheet.title, cell_ref, matched_text, patterns, args
                                        )
                                    else:
                                        prefix = f"{prefix_base}: {cell_ref_colored} -> " if prefix_base else f"{cell_ref_colored} -> "
                                        print(f"{prefix}{matched_text_colored}")
                        if limit_reached:
                            break
            else:
                is_match = any(pat.search(val_str) for pat in patterns)
                if args.invert_match:
                    is_match = not is_match
                    
                if is_match:
                    if args.files_output_mode in ["with_matches", "without_match"]:
                        return True
                    match_count += 1
                    
                    if args.max_count > 0 and match_count >= args.max_count:
                        limit_reached = True
                        
                    if not args.count and args.files_output_mode == "normal":
                        col_letter = get_column_letter(c_idx)
                        cell_ref = f"{col_letter}{r_idx}"
                        cell_ref_colored = colorize(cell_ref, Colors.LOCATION, args.use_color)
                        val_str_colored = highlight_matches(val_str, patterns, args.use_color)
                        
                        target_rows = None
                        if output_rows is not None:
                            target_rows = output_rows
                        elif before_r > 0 or after_r > 0:
                            target_rows = set()
                            start_r = max(1, r_idx - before_r)
                            end_r = min(sheet.max_row, r_idx + after_r)
                            for r in range(start_r, end_r + 1):
                                if r != r_idx:
                                    target_rows.add(r)
                                    
                        target_cols = None
                        if output_cols is not None:
                            target_cols = output_cols
                        elif before_c > 0 or after_c > 0:
                            target_cols = set()
                            start_c = max(1, c_idx - before_c)
                            end_c = min(sheet.max_column, c_idx + after_c)
                            for c in range(start_c, end_c + 1):
                                if c != c_idx:
                                    target_cols.add(c)
                        
                        if not args.show_location:
                            prefix = f"{filepath_colored}: " if args.show_filename else ""
                            if args.location_only:
                                print(prefix.rstrip(": "))
                            else:
                                print(f"{prefix}{val_str_colored}")
                        else:
                            parts = []
                            if args.show_filename:
                                parts.append(filepath_colored)
                            if not args.no_sheetname:
                                parts.append(sheet_title_colored)
                            prefix_base = " ".join(parts)
                            
                            if args.location_only:
                                prefix = f"{prefix_base}: {cell_ref_colored}" if prefix_base else f"{cell_ref_colored}"
                                print(prefix)
                            else:
                                if target_rows:
                                    handle_output_column(
                                        sheet, c_idx, r_idx, target_rows,
                                        disp_filepath, sheet.title, cell_ref, val_str, patterns, args
                                    )
                                elif target_cols:
                                    handle_output_row(
                                        sheet, c_idx, r_idx, target_cols,
                                        disp_filepath, sheet.title, cell_ref, val_str, patterns, args
                                    )
                                else:
                                    prefix = f"{prefix_base}: {cell_ref_colored} -> " if prefix_base else f"{cell_ref_colored} -> "
                                    print(f"{prefix}{val_str_colored}")

    limit_reached = args.max_count > 0 and match_count >= args.max_count
    if args.count and limit_reached and args.verbose:
        print(f"[Verbose] Match count reached max-count limit ({args.max_count}) in: {disp_filepath}", file=sys.stderr)

    if args.count:
        sep_colon = colorize(":", Colors.SEPARATOR, args.use_color)
        if not args.show_filename:
            print(f"{match_count}")
        else:
            print(f"{filepath_colored}{sep_colon}{match_count}")

    if args.verbose and match_count == 0:
        print(f"[Verbose] No matches found in: {disp_filepath}", file=sys.stderr)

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
    regex_flags = ["-E", "--extended-regexp", "-P", "--perl-regexp", "--regex"]
    fixed_flags = ["-F", "--fixed-strings"]
    
    last_regex_idx = -1
    last_fixed_idx = -1
    
    for idx, arg in enumerate(sys.argv):
        if arg in regex_flags:
            last_regex_idx = idx
        elif arg in fixed_flags:
            last_fixed_idx = idx
            
    if last_regex_idx == -1 and last_fixed_idx == -1:
        return args.regex
        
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
    
    if (args.file or args.regexp or args.regex_e) and args.pattern is not None:
        args.path.insert(0, args.pattern)
        args.pattern = None

    args.regex = determine_is_regex(args)
    args.show_location = determine_show_location(args)
    args.use_color = should_use_color(args.color)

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
    if args.pattern is not None and args.pattern != "":
        patterns = compile_patterns(args.pattern, args.regex, args.ignore_case, args.line_regexp, args.word_regexp)
        
    if args.regexp:
        compiled_regexp = compile_patterns(args.regexp, args.regex, args.ignore_case, args.line_regexp, args.word_regexp)
        patterns.extend(compiled_regexp)

    if args.regex_e:
        compiled_regex_e = compile_patterns(args.regex_e, True, args.ignore_case, args.line_regexp, args.word_regexp)
        patterns.extend(compiled_regex_e)

    if file_patterns:
        compiled_file_patterns = compile_patterns(file_patterns, args.regex, args.ignore_case, args.line_regexp, args.word_regexp)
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

        if file_type == "TEXT":
            return search_text_file(filepath, patterns, args)
        elif file_type == "EXCEL":
            return search_excel_file(filepath, patterns, args)
        else:
            if args.verbose:
                print(f"[Verbose] Skipped binary file: {filepath}", file=sys.stderr)
            return False


    files_to_search = []
    has_glob_error = False
    for path_entry in args.path:
        matched_paths = expand_path_entry(path_entry, glob_case=args.glob_case_sensitivity, include_hidden=args.hidden)
            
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
                    for root, dirs, files in os.walk(norm_p, followlinks=follow_links):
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
                            pruned_dirs.append(d)
                        
                        dirs[:] = pruned_dirs
                        
                        for file in files:
                            full_path = os.path.join(root, file)
                            if not should_exclude(full_path, file, args.exclude, args.include, args.no_default_exclude, args.glob_case_sensitivity, args.hidden):
                                files_to_search.append(full_path)
                elif dir_action == "read":
                    if not args.no_messages and not args.quiet:
                        disp_p = format_path_separator(p, getattr(args, "path_separator", "native"))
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
                disp_fp = format_path_separator(fp, args.path_separator)
                print(colorize(disp_fp, Colors.FILENAME, args.use_color), end=end_char)
                if args.null:
                    sys.stdout.flush()
        elif args.files_output_mode == "without_match":
            if not matched:
                disp_fp = format_path_separator(fp, args.path_separator)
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
