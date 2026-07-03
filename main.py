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
        formatter_class=configargparse.ArgumentDefaultsHelpFormatter
    )
    parser.add_argument("query", help="The string or regex pattern to search for. Can specify multiple queries for OR search wrapped in brackets, e.g. '[query1,query2]'.")
    parser.add_argument("path", help="The file or directory path to search in.")
    parser.add_argument("--version", action="version", version=f"officegrep {VERSION}")
    parser.add_argument("--verbose", action="store_true", help="Display verbose run execution details.")
    parser.add_argument("-i", "--ignore-case", action="store_true", help="Ignore case distinctions.")
    parser.add_argument("-r", "--recursive", action="store_true", help="Search directories recursively.")
    parser.add_argument("--regex", action="store_true", help="Treat query as a regular expression.")
    
    # We use nargs='?' with const='' to distinguish between:
    # 1. Option not provided: None
    # 2. Option provided without arguments: ''
    # 3. Option provided with arguments: '5,10' or 'C,K'
    parser.add_argument("--output-column", nargs="?", const="", default=None,
                        help="Output the column containing the match transposed. Takes [start_row],[end_row].")
    parser.add_argument("--output-row", nargs="?", const="", default=None,
                        help="Output the row containing the match. Takes [start_col],[end_col].")
    parser.add_argument("--search-column", help="Limit search to specified column(s). Can be a single column (e.g. K) or a list (e.g. [C,F,K] or C,F,K).")
    parser.add_argument("--search-row", help="Limit search to specified row(s). Can be a single row (e.g. 3) or a list (e.g. [3,5,10] or 3,5,10).")
    return parser

def parse_search_columns(col_str):
    if not col_str:
        return None
    if col_str.startswith('[') and col_str.endswith(']'):
        col_str = col_str[1:-1]
    cols = set()
    for c in col_str.split(','):
        c_stripped = c.strip().upper()
        if c_stripped:
            try:
                cols.add(column_index_from_string(c_stripped))
            except ValueError:
                print(f"Error: Invalid column identifier '{c_stripped}' in --search-column", file=sys.stderr)
                sys.exit(1)
    return cols

def parse_search_rows(row_str):
    if not row_str:
        return None
    if row_str.startswith('[') and row_str.endswith(']'):
        row_str = row_str[1:-1]
    rows = set()
    for r in row_str.split(','):
        r_stripped = r.strip()
        if r_stripped:
            try:
                rows.add(int(r_stripped))
            except ValueError:
                print(f"Error: Invalid row number '{r_stripped}' in --search-row", file=sys.stderr)
                sys.exit(1)
    return rows

def compile_queries(query_str, is_regex, ignore_case):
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
            try:
                patterns.append(re.compile(q_stripped, flags))
            except re.error as e:
                print(f"Error: Invalid regular expression '{q_stripped}': {e}", file=sys.stderr)
                sys.exit(1)
        else:
            escaped = re.escape(q_stripped)
            patterns.append(re.compile(escaped, flags))
    return patterns

def search_text_file(filepath, patterns, verbose):
    if verbose:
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
            if verbose:
                print(f"[Verbose] Failed to read {filepath}: {e}", file=sys.stderr)
            return

    if verbose and used_encoding:
        print(f"[Verbose] Decoded {filepath} using {used_encoding}", file=sys.stderr)

    match_count = 0
    for line_num, line in enumerate(content, start=1):
        # strip trailing newline for presentation but keep text for match
        clean_line = line.rstrip("\r\n")
        if any(pat.search(clean_line) for pat in patterns):
            print(f"{filepath}:{line_num}:{clean_line}")
            match_count += 1

    if verbose and match_count == 0:
        print(f"[Verbose] No matches found in: {filepath}", file=sys.stderr)



def format_value(val):
    return str(val) if val is not None else ""

def format_range_values(vals):
    return ", ".join(format_value(v) for v in vals)

def handle_output_column(sheet, col_idx, hit_row_idx, start_row, end_row, filepath, sheet_name, cell_ref, hit_val):
    col_letter = get_column_letter(col_idx)
    
    # Define range label helper
    def get_range_label(s, e):
        return f"{s}" if s == e else f"{s}-{e}"
        
    # Check if the hit cell is inside the specified range
    if start_row <= hit_row_idx <= end_row:
        # Sandwich format
        left_part = ""
        if hit_row_idx > start_row:
            left_vals = [sheet.cell(row=r, column=col_idx).value for r in range(start_row, hit_row_idx)]
            left_label = get_range_label(start_row, hit_row_idx - 1)
            left_part = f"Col {col_letter} ({left_label}): [{format_range_values(left_vals)}] | "
            
        right_part = ""
        if hit_row_idx < end_row:
            right_vals = [sheet.cell(row=r, column=col_idx).value for r in range(hit_row_idx + 1, end_row + 1)]
            right_label = get_range_label(hit_row_idx + 1, end_row)
            right_part = f" | Col {col_letter} ({right_label}): [{format_range_values(right_vals)}]"
            
        print(f"{filepath} ({sheet_name}): {left_part}{cell_ref} -> {hit_val}{right_part}")
        
    elif hit_row_idx < start_row:
        # Hit is to the left (above) the range
        vals = [sheet.cell(row=r, column=col_idx).value for r in range(start_row, end_row + 1)]
        label = get_range_label(start_row, end_row)
        print(f"{filepath} ({sheet_name}): {cell_ref} -> {hit_val} | Col {col_letter} ({label}): [{format_range_values(vals)}]")
        
    else:
        # Hit is to the right (below) the range
        vals = [sheet.cell(row=r, column=col_idx).value for r in range(start_row, end_row + 1)]
        label = get_range_label(start_row, end_row)
        print(f"{filepath} ({sheet_name}): Col {col_letter} ({label}): [{format_range_values(vals)}] | {cell_ref} -> {hit_val}")

def handle_output_row(sheet, hit_col_idx, row_idx, start_col, end_col, filepath, sheet_name, cell_ref, hit_val):
    # Define range label helper
    def get_range_label(s, e):
        s_letter = get_column_letter(s)
        e_letter = get_column_letter(e)
        return f"{s_letter}" if s == e else f"{s_letter}-{e_letter}"

    if start_col <= hit_col_idx <= end_col:
        # Sandwich format
        left_part = ""
        if hit_col_idx > start_col:
            left_vals = [sheet.cell(row=row_idx, column=c).value for c in range(start_col, hit_col_idx)]
            left_label = get_range_label(start_col, hit_col_idx - 1)
            left_part = f"Row {row_idx} ({left_label}): [{format_range_values(left_vals)}] | "
            
        right_part = ""
        if hit_col_idx < end_col:
            right_vals = [sheet.cell(row=row_idx, column=c).value for c in range(hit_col_idx + 1, end_col + 1)]
            right_label = get_range_label(hit_col_idx + 1, end_col)
            right_part = f" | Row {row_idx} ({right_label}): [{format_range_values(right_vals)}]"
            
        print(f"{filepath} ({sheet_name}): {left_part}{cell_ref} -> {hit_val}{right_part}")
        
    elif hit_col_idx < start_col:
        # Hit is to the left of the range
        vals = [sheet.cell(row=row_idx, column=c).value for c in range(start_col, end_col + 1)]
        label = get_range_label(start_col, end_col)
        print(f"{filepath} ({sheet_name}): {cell_ref} -> {hit_val} | Row {row_idx} ({label}): [{format_range_values(vals)}]")
        
    else:
        # Hit is to the right of the range
        vals = [sheet.cell(row=row_idx, column=c).value for c in range(start_col, end_col + 1)]
        label = get_range_label(start_col, end_col)
        print(f"{filepath} ({sheet_name}): Row {row_idx} ({label}): [{format_range_values(vals)}] | {cell_ref} -> {hit_val}")

def search_excel_file(filepath, patterns, args):
    if args.verbose:
        print(f"[Verbose] Searching Excel file: {filepath}", file=sys.stderr)
        
    try:
        # data_only=True to get evaluated formula values
        wb = openpyxl.load_workbook(filepath, data_only=True)
    except Exception as e:
        if args.verbose:
            print(f"[Verbose] Failed to load Excel file {filepath}: {e}", file=sys.stderr)
        return

    # Parse column range if provided and valid
    col_range = None
    if args.output_column and args.output_column != "":
        try:
            start_row, end_row = map(int, args.output_column.split(','))
            col_range = (start_row, end_row)
        except ValueError:
            print(f"Error: Invalid --output-column range '{args.output_column}'. Expected format: [start_row],[end_row] (e.g. 5,10)", file=sys.stderr)
            sys.exit(1)

    # Parse row range if provided and valid
    row_range = None
    if args.output_row and args.output_row != "":
        try:
            start_col_letter, end_col_letter = args.output_row.split(',')
            start_col = column_index_from_string(start_col_letter)
            end_col = column_index_from_string(end_col_letter)
            row_range = (start_col, end_col)
        except ValueError:
            print(f"Error: Invalid --output-row range '{args.output_row}'. Expected format: [start_col],[end_col] (e.g. C,K)", file=sys.stderr)
            sys.exit(1)

    # Parse search scope limits (column and row filters)
    search_cols = parse_search_columns(args.search_column)
    search_rows = parse_search_rows(args.search_row)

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
            if any(pat.search(val_str) for pat in patterns):
                match_count += 1
                col_letter = get_column_letter(c_idx)
                cell_ref = f"{col_letter}{r_idx}"
                
                # Determine formatting based on arguments
                if col_range is not None:
                    handle_output_column(
                        sheet, c_idx, r_idx, col_range[0], col_range[1],
                        filepath, sheet.title, cell_ref, val_str
                    )
                elif row_range is not None:
                    handle_output_row(
                        sheet, c_idx, r_idx, row_range[0], row_range[1],
                        filepath, sheet.title, cell_ref, val_str
                    )
                else:
                    # Default format
                    print(f"{filepath} ({sheet.title}): {cell_ref} -> {val_str}")

    if args.verbose and match_count == 0:
        print(f"[Verbose] No matches found in: {filepath}", file=sys.stderr)


def main():
    parser = get_parser()
    args = parser.parse_args()
    
    patterns = compile_queries(args.query, args.regex, args.ignore_case)
    
    target_path = args.path
    import glob
    
    # Expand wildcards (supports recursion if ** is used)
    matched_paths = glob.glob(target_path, recursive=True)
    
    if not matched_paths:
        print(f"Error: No files or directories matched the path/pattern: {target_path}", file=sys.stderr)
        sys.exit(1)
        
    # Helper to route files by extension
    def process_file(filepath):
        _, ext = os.path.splitext(filepath.lower())
        if ext in [".md", ".txt", ".csv", ".tsv"]:
            search_text_file(filepath, patterns, args.verbose)
        elif ext in [".xlsx", ".xlsm"]:
            search_excel_file(filepath, patterns, args)
        else:
            if args.verbose:
                print(f"[Verbose] Skipped unsupported file: {filepath}", file=sys.stderr)

            
    for p in matched_paths:
        if os.path.isfile(p):
            process_file(p)
        elif os.path.isdir(p):
            if args.recursive:
                for root, _, files in os.walk(p):
                    for file in files:
                        process_file(os.path.join(root, file))
            else:
                for entry in os.scandir(p):
                    if entry.is_file():
                        process_file(entry.path)



if __name__ == "__main__":
    main()
