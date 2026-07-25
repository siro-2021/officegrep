# officegrep

## App Name
officegrep

## About This App
A CLI tool that searches both text files and Office files lightly, accurately, and with location information, similar to grep.
* Supports multi-platform execution on Linux / macOS / Windows (PowerShell, Command Prompt, WSL).

## Usage
```commandline
officegrep search_string target_path1 [target_path2 ...]
officegrep [search_string1,search_string2,...] target_path
officegrep search_string *.xlsx *.txt
```
* To accommodate shell limitations in environments like Windows, the program itself supports path wildcard expansion (Globbing: `*` and `?`) as needed.
* When a folder name is specified as the target path, by default, it only searches files directly under that folder. To search recursively including subfolders, you must specify the `-r` / `--recursive` option.
* When multiple search query patterns are enclosed in brackets and separated by commas, e.g., `[query1,query2,...]`, it performs an OR search (matching any of the queries). However, when the `--regex` option is enabled, this bracket expansion is disabled to prevent conflicts with regex character classes (such as `[a-z]`) (bracket expansion is never performed on patterns loaded via `-e` or `-f`, regardless of the `--regex` specification).

## Supported Formats
.md
.txt
.csv
.tsv
.xlsx
.xlsm

## Search Target
.md, .txt, .csv, .tsv: Text within files
.xlsx, .xlsm: Evaluated cell values (calculated results. Formulas themselves are not searched)

## Key Differences from Traditional grep

| Item | Traditional `grep` | `officegrep` |
| :--- | :--- | :--- |
| **Default Pattern Matching** | Basic Regular Expression (BRE) | **Fixed string (literal)** (*Regex can be enabled via `-E` / `--regex`*) |
| **Supported File Formats** | Plain text files only | **Text (`.txt`, `.md`, `.csv`, `.tsv`) + Excel (`.xlsx`, `.xlsm`)** |
| **Output Format** | `filename:line_number:text` | **Text**: `filename:line_number:text`<br>**Excel**: `filename (sheet_name): cell_position -> cell_value` |
| **Bracket OR Search** | Requires `-e pat1 -e pat2` or regex `\|` | **Intuitive multiple OR searches with `[pat1,pat2]` bracket expansion** |
| **Excel 2D (Row/Col) Extraction** | Not supported | **Search range restriction (`--search-column/row`), transposed row/col output (`--output-row/col`)** |
| **Folder Specification (without `-r`)** | Exits with error (`Is a directory`) | **Automatically scans files directly under the folder** (*`-r` is only required for subfolder recursion*) |
| **Default Automatic Exclusion** | None (searches everything) | **Automatically excludes VCS/IDE settings (`.git` etc.) and OS/Office/editor temporary files (`~$*`, `*.tmp`, `*~`, `.DS_Store` etc.)** |
| **Encoding Auto-detection** | Depends on system locale (`LANG`) | **Automatically attempts `UTF-8` -> `EUC-JP` -> `CP932` -> `Shift_JIS`** |

## Options
### General
--version : Show version information
--help : Show help message
--verbose : Display detailed execution information (start/end of search, skipped files that didn't match or were unsupported, encoding used for decoding, etc.) to standard error output.
--ignore-case / -i : Ignore case distinctions.
--recursive / -r : Search directories recursively.
--regex / -E / --extended-regexp / -P / --perl-regexp : Treat pattern as a regular expression.
-F / --fixed-strings : Treat pattern as a fixed string (literal). (If it conflicts with `--regex` etc., the last specified option on the command line wins. This is the default behavior.)
-l / --files-with-matches : Only print the names of files with matches.
-L / --files-without-match : Only print the names of files without any matches. (If it conflicts with `-l`, the last specified option on the command line wins.)
-v / --invert-match : Invert the match, printing only lines/cells that do not match.
-x / --line-regexp : Only print lines/cells that match the pattern completely.
-h / --no-filename : Suppress the prefixing of file names on output.
-H / --with-filename : Print the file name for each match. (This is the default when there are two or more files to search. If there is only one file, it is suppressed by default.)
-c / --count : Only print the count of matching lines/cells.
-w / --word-regexp : Only print lines/cells containing matches that form whole words.
-o / --only-matching : Print only the matched parts of a line/cell.
-n / --line-number : Prefix each line of output with the location information (line number for text, sheet name and cell position for Excel). (Enabled by default. If it conflicts with `--no-location`, the last specified option on the command line wins.)
--no-location : Suppress the location information (line number for text, sheet name and cell position for Excel) from the output.
--color[=WHEN] / --colour : Colorize matched parts, filenames, and location information (always / never / auto, default: auto).

--location-only : Exclude content (text content, cell values) and only print location information.
-B / --before-context / --before-row : Print NUM lines/cells of leading context before (above) matching lines/cells.
-A / --after-context / --after-row : Print NUM lines/cells of trailing context after (below) matching lines/cells.
-C / --context / --row-context : Print NUM lines/cells of output context before and after (above and below) matching lines/cells.
-q / --quiet / --silent : Quiet mode. Do not write anything to standard output or error. Exit with status 0 if any match is found, 1 if no match is found, and 2 if an error occurs.
-m / --max-count=NUM : Stop reading a file after NUM matching lines/cells. (For text, matching lines; for Excel, matching cells). If the limit is reached when `-c` is enabled, a warning message is sent to standard error output when `--verbose` is specified.
-f / --file=FILE : Load search patterns from a file, one per line (can be specified multiple times). The file is automatically decoded in the order of UTF-8 / EUC-JP / CP932 / Shift_JIS.
-e / --regexp=PATTERN : Use PATTERN as the search pattern. Can be specified multiple times. If used alongside positional argument PATTERN or `-f`, it performs an OR search (note that patterns specified here are not subject to bracket expansion).
--regex-e=PATTERN : Always interpret PATTERN as a regular expression, regardless of the global `--regex` setting. Can be specified multiple times.

--include :
    Only search files that match the specified pattern (wildcards `*` and `?` can be used). Can be specified multiple times.
    * If a file matches both `--include` and `--exclude`, the `--exclude` rule takes precedence.
    * If `--include` is specified, any file that does not match any of the patterns is excluded from the search.

--exclude :
    Exclude files that match the specified pattern (wildcards `*` and `?` can be used). Can be specified multiple times.
    * The following files and folders are always excluded by default without any option specified:
      - Temporary / OS metadata files: `~$*` (Office temp files), `*.tmp`, `*~`, `*.swp`, `*.swo`, `.#*` (editor temp/swap files), `.DS_Store`, `Thumbs.db`, `desktop.ini`
      - Repository / IDE settings folders: `.git`, `.svn`, `.idea`, `.zed`
--exclude-dir :
    Exclude directories that match the specified folder name (directory name, wildcards `*` and `?` can be used) during recursive searches. Can be specified multiple times.
--no-default-exclude :
    Disable all default automatic exclusion rules (e.g., `.git` folder, `~$*` temporary files).

### For xlsx, xlsm
--no-sheetname :
    Exclude the Excel sheet name from the output prefix.
--before-col :
    Print NUM columns to the left of the matching cell.
--after-col :
    Print NUM columns to the right of the matching cell.
--col-context :
    Print NUM columns to the left and right of the matching cell.
--output-column : 
    Specify the target rows to output as arguments. You can specify a single row, a list of rows, or a range (slice) using `:` (e.g., `5`, `5,10`, `[5,10]`, `5:10`).
    If no argument is specified, display the location (e.g., `K3`) and value of the cell containing the search string.
    If an argument is specified, transpose and display the values of the specified rows in the column containing the search string.
    * Even if the cell containing the search string itself is not in the specified rows, both the matched cell's location/value and the values of the specified rows are displayed separately.
    
--output-row : 
    Specify the target columns to output as arguments. You can specify a single column, a list of columns, or a range (slice) using `:` (e.g., `C`, `C,K`, `[C,K]`, `C:K`).
    If no argument is specified, display the location (e.g., `B1`) and value of the cell containing the search string.
    If an argument is specified, display the values of the specified columns in the row containing the search string.
    * Even if the cell containing the search string itself is not in the specified columns, both the matched cell's location/value and the values of the specified columns are displayed separately.

--search-column : 
    Specify the column range to search. Supports single specification, list specification (comma-separated), and range specification using `:` (e.g., `C:K`).
--search-row : 
    Specify the row range to search. Supports single specification, list specification (comma-separated), and range specification using `:` (e.g., `5:10`).

## Output Format Specification (Excel Files)

### 1. No Option Specified (or No Argument)
Displays the location and value of the matched cell.
The location format is the standard **"Column Letter + Row Number"**.
```text
[File Path] ([Sheet Name]): [Cell Position] -> [Cell Value]
Example:
C:\work\dir\data.xlsx (Sheet1): K3 -> string_to_search
```

### 2. When `--output-column [Specified Rows]` is specified
* **When the matched cell is located between the specified list (e.g., `K6` matches, specified rows are `5,10`)**
  The specified rows are divided into those above the matched cell (displayed on the left) and those below (displayed on the right), sandwiching the matched cell's location and value.
  ```text
  [File Path] ([Sheet Name]): Col K (5): [Value 5] | K6 -> string_to_search | Col K (10): [Value 10]
  ```
* **When the matched cell itself is in the specified rows and is at the boundary (e.g., `K5` matches, specified rows are `5,10`)**
  The side that would be empty (left side in this case) is not displayed, and the pipe character is not output.
  ```text
  [File Path] ([Sheet Name]): K5 -> string_to_search | Col K (10): [Value 10]
  ```
* **When the matched cell is outside the range of the specified rows (e.g., specified rows are `5,10`)**
  The matched cell is placed on the left if it is out-of-range above, and on the right if it is out-of-range below.
  *Example (matched cell `K3` is out-of-range above):*
  ```text
  [File Path] ([Sheet Name]): K3 -> string_to_search | Col K (5, 10): [Value 5, Value 10]
  ```
  *Example (matched cell `K12` is out-of-range below):*
  ```text
  [File Path] ([Sheet Name]): Col K (5, 10): [Value 5, Value 10] | K12 -> string_to_search
  ```

### 3. When `--output-row [Specified Columns]` is specified
* **When the matched cell is located between the specified list (e.g., `F3` matches, specified columns are `C,K`)**
  The specified columns are divided into those to the left of the matched cell (displayed on the left) and those to the right (displayed on the right), sandwiching the matched cell's location and value.
  ```text
  [File Path] ([Sheet Name]): Row 3 (C): [Value C] | F3 -> string_to_search | Row 3 (K): [Value K]
  ```
* **When the matched cell itself is in the specified columns and is at the boundary (e.g., `C3` matches, specified columns are `C,K`)**
  The side that would be empty (left side in this case) is not displayed, and the pipe character is not output.
  ```text
  [File Path] ([Sheet Name]): C3 -> string_to_search | Row 3 (K): [Value K]
  ```
* **When the matched cell is outside the range of the specified columns (e.g., specified columns are `C,K`)**
  The matched cell is placed on the left if it is out-of-range to the left, and on the right if it is out-of-range to the right.
  *Example (matched cell `A3` is out-of-range to the left):*
  ```text
  [File Path] ([Sheet Name]): A3 -> string_to_search | Row 3 (C, K): [Value C, Value K]
  ```
  *Example (matched cell `M3` is out-of-range to the right):*
  ```text
  [File Path] ([Sheet Name]): Row 3 (C, K): [Value C, Value K] | M3 -> string_to_search
  ```

## Exit Status
* **`0`**: One or more matching lines/cells are found in the target files.
* **`1`**: No matches are found (or search paths existed but all files were excluded by filters, etc.).
* **`2`**: A path parsing error occurs (e.g., specified files/directories do not exist, no files match wildcards, etc.), or an argument/regular expression syntax error occurs.
* If `-q` / `--quiet` is specified, the command exits with status `0` immediately when the first match is found, regardless of any other errors.

## Development Environment
python (>=3.11)
uv
configargparse
openpyxl (for reading Excel files)
