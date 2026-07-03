import os
import sys
import re
import configargparse
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string

VERSION = "0.1.0"

def get_parser():
    parser = configargparse.ArgumentParser(
        prog="officegrep",
        description="Search text and Excel files for a query, like grep, with location info.",
        formatter_class=configargparse.ArgumentDefaultsHelpFormatter,
        add_help=False
    )
    parser.add_argument("--help", action="help", help="show this help message and exit")
    parser.add_argument("query", help="The string or regex pattern to search for. Can specify multiple queries for OR search wrapped in brackets, e.g. '[query1,query2]'.")
    parser.add_argument("path", help="The file or directory path to search in.")
    parser.add_argument("--version", action="version", version=f"officegrep {VERSION}")
    parser.add_argument("--verbose", action="store_true", help="Display verbose run execution details.")
    parser.add_argument("-i", "--ignore-case", action="store_true", help="Ignore case distinctions.")
    parser.add_argument("-r", "--recursive", action="store_true", help="Search directories recursively.")
    parser.add_argument("--regex", action="store_true", help="Treat query as a regular expression.")
    parser.add_argument("-l", "--files-with-matches", action="store_true", help="Only print the names of files with matching lines/cells.")
    parser.add_argument("-v", "--invert-match", action="store_true", help="Invert the sense of matching, to select non-matching lines/cells.")
    parser.add_argument("-x", "--line-regexp", action="store_true", help="Force PATTERN to match only whole lines/cell values.")
    parser.add_argument("-h", "--no-filename", action="store_true", help="Suppress the prefixing of file names on output.")
    parser.add_argument("-c", "--count", action="store_true", help="Only print a count of matching lines/cells per file.")
    parser.add_argument("-w", "--word-regexp", action="store_true", help="Force PATTERN to match only whole words.")
    parser.add_argument("-o", "--only-matching", action="store_true", help="Show only the part of a line/cell that matches PATTERN.")
    parser.add_argument("--no-location", action="store_true", help="Suppress line numbers in text files, and sheet names/cell references in Excel files.")
    parser.add_argument("--location-only", action="store_true", help="Only print the locations of matches, omitting the contents.")
    parser.add_argument("--no-sheetname", action="store_true", help="Suppress sheet names in Excel output.")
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

def compile_queries(query_str, is_regex, ignore_case, line_regexp=False, word_regexp=False):
    # Check if queries are wrapped in brackets (e.g., [gemini,openai])
    if query_str.startswith('[') and query_str.endswith(']'):
        raw_queries = query_str[1:-1].split(',')
    else:
        raw_queries = [query_str]
        
    patterns = []
    flags = re.IGNORECASE if ignore_case else 0
    for q in raw_queries:
        q_stripped = q.strip()
        if is_regex:
            pattern_str = q_stripped
        else:
            pattern_str = re.escape(q_stripped)
            
        if line_regexp:
            pattern_str = f"^{pattern_str}$"
            
        if word_regexp and q_stripped:
            lead_b = r"\b" if re.match(r"^\w", q_stripped) else ""
            trail_b = r"\b" if re.search(r"\w$", q_stripped) else ""
            pattern_str = f"{lead_b}{pattern_str}{trail_b}"
            
        try:
            patterns.append(re.compile(pattern_str, flags))
        except re.error as e:
            print(f"Error: Invalid regular expression '{q_stripped}': {e}", file=sys.stderr)
            sys.exit(1)
    return patterns

def search_text_file(filepath, patterns, args):
    if args.verbose:
        print(f"[Verbose] Searching text file: {filepath}", file=sys.stderr)
        
    encodings = ["utf-8", "cp932", "shift_jis"]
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
        # Fallback to ignore errors if none of the encodings worked
        try:
            with open(filepath, "r", encoding="utf-8", errors="replace") as f:
                content = f.readlines()
                used_encoding = "utf-8 (fallback)"
        except Exception as e:
            if args.verbose:
                print(f"[Verbose] Failed to read {filepath}: {e}", file=sys.stderr)
            return

    if args.verbose and used_encoding:
        print(f"[Verbose] Decoded {filepath} using {used_encoding}", file=sys.stderr)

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

    if args.files_with_matches and match_count > 0:
        print(filepath)
        return True

    if not args.count:
        before_ctx = max(args.before_context, args.context)
        after_ctx = max(args.after_context, args.context)
        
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
                    print("--")
                    
                is_match_line = to_print[idx]
                clean_line = content[idx - 1].rstrip("\r\n")
                
                sep = ":" if is_match_line else "-"
                parts = []
                if not args.no_filename:
                    parts.append(filepath)
                if not args.no_location:
                    parts.append(str(idx))
                prefix = sep.join(parts) + sep if parts else ""
                
                if is_match_line:
                    if args.only_matching:
                        for matched_text in line_matches[idx]:
                            if args.location_only:
                                print(prefix.rstrip(":-"))
                            else:
                                print(f"{prefix}{matched_text}")
                    else:
                        if args.location_only:
                            print(prefix.rstrip(":-"))
                        else:
                            print(f"{prefix}{clean_line}")
                else:
                    if args.location_only:
                        print(prefix.rstrip(":-"))
                    else:
                        print(f"{prefix}{clean_line}")
                last_printed = idx
        else:
            for idx in matched_indices:
                parts = []
                if not args.no_filename:
                    parts.append(filepath)
                if not args.no_location:
                    parts.append(str(idx))
                prefix = ":".join(parts) + ":" if parts else ""
                
                if args.only_matching:
                    for matched_text in line_matches[idx]:
                        if args.location_only:
                            print(prefix.rstrip(":"))
                        else:
                            print(f"{prefix}{matched_text}")
                else:
                    clean_line = content[idx - 1].rstrip("\r\n")
                    if args.location_only:
                        print(prefix.rstrip(":"))
                    else:
                        print(f"{prefix}{clean_line}")

    if args.count:
        if args.no_filename:
            print(f"{match_count}")
        else:
            print(f"{filepath}:{match_count}")

    if args.verbose and match_count == 0:
        print(f"[Verbose] No matches found in: {filepath}", file=sys.stderr)

    return match_count > 0



def format_value(val):
    return str(val) if val is not None else ""

def format_range_values(vals):
    return ", ".join(format_value(v) for v in vals)

def handle_output_column(sheet, col_idx, hit_row_idx, output_rows, filepath, sheet_name, cell_ref, hit_val, args):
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
    if not args.no_filename:
        parts.append(filepath)
    if not args.no_sheetname:
        parts.append(f"({sheet_name})")
    
    prefix = " ".join(parts) + ": " if parts else ""
    print(f"{prefix}{left_part}{cell_ref} -> {hit_val}{right_part}")

def handle_output_row(sheet, hit_col_idx, row_idx, output_cols, filepath, sheet_name, cell_ref, hit_val, args):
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
    if not args.no_filename:
        parts.append(filepath)
    if not args.no_sheetname:
        parts.append(f"({sheet_name})")
    
    prefix = " ".join(parts) + ": " if parts else ""
    print(f"{prefix}{left_part}{cell_ref} -> {hit_val}{right_part}")

def search_excel_file(filepath, patterns, args):
    if args.verbose:
        print(f"[Verbose] Searching Excel file: {filepath}", file=sys.stderr)
        
    try:
        # data_only=True to get evaluated formula values
        wb = openpyxl.load_workbook(filepath, data_only=True)
    except Exception as e:
        if args.verbose:
            print(f"[Verbose] Failed to load Excel file {filepath}: {e}", file=sys.stderr)
        return False

    # Parse output columns/rows if provided and valid
    output_rows = None
    if args.output_column and args.output_column != "":
        output_rows = parse_search_rows(args.output_column, "--output-column")
        
    output_cols = None
    if args.output_row and args.output_row != "":
        output_cols = parse_search_columns(args.output_row, "--output-row")

    # Parse search scope limits (column and row filters)
    search_cols = parse_search_columns(args.search_column, "--search-column")
    search_rows = parse_search_rows(args.search_row, "--search-row")

    # Resolve relative contexts
    before_r = max(args.before_context, args.context)
    after_r = max(args.after_context, args.context)
    before_c = max(args.before_col, args.col_context)
    after_c = max(args.after_col, args.col_context)

    match_count = 0
    for sheet in wb.worksheets:
        # Generator helper to iterate through matching target cells efficiently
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

        # Scan target cells
        for r_idx, c_idx, cell in get_cells_to_scan(sheet, search_rows, search_cols):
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
                        if args.files_with_matches:
                            print(filepath)
                            return True
                        match_count += 1
                        
                        if not args.count:
                            col_letter = get_column_letter(c_idx)
                            cell_ref = f"{col_letter}{r_idx}"
                            
                            # Resolve target rows and columns for context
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
                            
                            if args.no_location:
                                prefix = "" if args.no_filename else f"{filepath}: "
                                if args.location_only:
                                    print(prefix.rstrip(": "))
                                else:
                                    print(f"{prefix}{matched_text}")
                            else:
                                parts = []
                                if not args.no_filename:
                                    parts.append(filepath)
                                if not args.no_sheetname:
                                    parts.append(f"({sheet.title})")
                                prefix_base = " ".join(parts)
                                
                                if args.location_only:
                                    prefix = f"{prefix_base}: {cell_ref}" if prefix_base else f"{cell_ref}"
                                    print(prefix)
                                else:
                                    if target_rows:
                                        handle_output_column(
                                            sheet, c_idx, r_idx, target_rows,
                                            filepath, sheet.title, cell_ref, matched_text, args
                                        )
                                    elif target_cols:
                                        handle_output_row(
                                            sheet, c_idx, r_idx, target_cols,
                                            filepath, sheet.title, cell_ref, matched_text, args
                                        )
                                    else:
                                        prefix = f"{prefix_base}: {cell_ref} -> " if prefix_base else f"{cell_ref} -> "
                                        print(f"{prefix}{matched_text}")
            else:
                is_match = any(pat.search(val_str) for pat in patterns)
                if args.invert_match:
                    is_match = not is_match
                    
                if is_match:
                    if args.files_with_matches:
                        print(filepath)
                        return True
                    match_count += 1
                    if not args.count:
                        col_letter = get_column_letter(c_idx)
                        cell_ref = f"{col_letter}{r_idx}"
                        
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
                        
                        if args.no_location:
                            prefix = "" if args.no_filename else f"{filepath}: "
                            if args.location_only:
                                print(prefix.rstrip(": "))
                            else:
                                print(f"{prefix}{val_str}")
                        else:
                            parts = []
                            if not args.no_filename:
                                parts.append(filepath)
                            if not args.no_sheetname:
                                parts.append(f"({sheet.title})")
                            prefix_base = " ".join(parts)
                            
                            if args.location_only:
                                prefix = f"{prefix_base}: {cell_ref}" if prefix_base else f"{cell_ref}"
                                print(prefix)
                            else:
                                if target_rows:
                                    handle_output_column(
                                        sheet, c_idx, r_idx, target_rows,
                                        filepath, sheet.title, cell_ref, val_str, args
                                    )
                                elif target_cols:
                                    handle_output_row(
                                        sheet, c_idx, r_idx, target_cols,
                                        filepath, sheet.title, cell_ref, val_str, args
                                    )
                                else:
                                    prefix = f"{prefix_base}: {cell_ref} -> " if prefix_base else f"{cell_ref} -> "
                                    print(f"{prefix}{val_str}")

    if args.count:
        if args.no_filename:
            print(f"{match_count}")
        else:
            print(f"{filepath}:{match_count}")

    if args.verbose and match_count == 0:
        print(f"[Verbose] No matches found in: {filepath}", file=sys.stderr)

    return match_count > 0


def main():
    parser = get_parser()
    args = parser.parse_args()
    
    # quiet mode redirection
    if args.quiet:
        sys.stdout = open(os.devnull, "w")
        sys.stderr = open(os.devnull, "w")
        
    patterns = compile_queries(args.query, args.regex, args.ignore_case, args.line_regexp, args.word_regexp)
    
    target_path = args.path
    import glob
    
    # Expand wildcards (supports recursion if ** is used)
    matched_paths = glob.glob(target_path, recursive=True)
    
    if not matched_paths:
        # Exit with status 2 if path match failed (Error)
        if not args.quiet:
            print(f"Error: No files or directories matched the path/pattern: {target_path}", file=sys.stderr)
        sys.exit(2)
        
    # Helper to route files by extension
    def process_file(filepath):
        _, ext = os.path.splitext(filepath.lower())
        if ext in [".md", ".txt", ".csv", ".tsv"]:
            return search_text_file(filepath, patterns, args)
        elif ext in [".xlsx", ".xlsm"]:
            return search_excel_file(filepath, patterns, args)
        else:
            if args.verbose:
                print(f"[Verbose] Skipped unsupported file: {filepath}", file=sys.stderr)
            return False

    has_any_match = False
    
    for p in matched_paths:
        if os.path.isfile(p):
            if process_file(p):
                has_any_match = True
                if args.quiet:
                    sys.exit(0)
        elif os.path.isdir(p):
            if args.recursive:
                for root, _, files in os.walk(p):
                    for file in files:
                        if process_file(os.path.join(root, file)):
                            has_any_match = True
                            if args.quiet:
                                sys.exit(0)
            else:
                for entry in os.scandir(p):
                    if entry.is_file():
                        if process_file(entry.path):
                            has_any_match = True
                            if args.quiet:
                                sys.exit(0)
                                
    if has_any_match:
        sys.exit(0)
    else:
        sys.exit(1)



if __name__ == "__main__":
    main()
