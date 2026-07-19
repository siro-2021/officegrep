# officegrep

[![Python Version](https://img.shields.io/badge/python-%3E%3D%203.11-blue.svg)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)

`officegrep` is a lightweight, accurate, grep-like CLI tool that searches both text files and Excel files (`.xlsx`, `.xlsm`) with location details (such as line numbers, sheet names, and cell coordinates). 

It is cross-platform (Linux, macOS, Windows) and optimized for both Unix shells and Windows terminals (PowerShell / Command Prompt). It supports features like automatic wildcard expansion (Globbing) natively when needed.

---

## Key Features

- **Multi-format Support**:
  - Text-based: `.txt`, `.md`, `.csv`, `.tsv`
  - Excel-based: `.xlsx`, `.xlsm` (searches evaluated cell values/results; raw formulas are excluded).
- **Detailed Location Output**:
  - Displays **line numbers** for text files.
  - Displays **sheet names** and **cell coordinates** (e.g., `Sheet1: K3`) for Excel files.
- **Grep-like Options**:
  - Built-in support for recursive search (`-r`), case insensitivity (`-i`), regular expressions (`-E`/`-P`/`--regex`), displaying only the matching part (`-o`), files-with-matches/without-match (`-l`/`-L`), exclusions (`--exclude`/`--exclude-dir`), and more.
- **OR Search with Bracket Expansion**:
  - Wrap multiple search patterns in brackets like `[pattern1,pattern2]` to search for any match (not supported in regex mode).
- **Advanced Excel Context & Extraction Options**:
  - Restrict the search scope to specific rows/columns (`--search-row`, `--search-column`).
  - Output associated row/column context values transposed alongside the match (`--output-row`, `--output-column`).

---

## Differences from Traditional `grep`

While `officegrep` provides familiar `grep` CLI options (`-i`, `-r`, `-v`, `-n`, `-o`, `-w`, `-l`, `-L`, `-c`, `-A`, `-B`, `-C`), it differs from standard GNU `grep` in several key ways designed to optimize workflow across Office spreadsheets and text files:

| Feature / Behavior | Standard GNU `grep` | `officegrep` |
| :--- | :--- | :--- |
| **Default Pattern Matching** | Regular Expression (BRE) | **Fixed String / Literal** (use `-E`/`--regex` for regular expressions) |
| **Supported File Formats** | Plain text files only | **Text (`.txt`, `.md`, `.csv`, `.tsv`) AND Excel (`.xlsx`, `.xlsm`)** |
| **Output Location Format** | `filename:line_number:content` | **Text**: `filename:line_number:content`<br>**Excel**: `filename:sheetname:cellref: cell_value` |

| **Multi-Keyword OR Search** | Requires `-e pat1 -e pat2` or regex OR | **Native bracket expansion** `[pat1,pat2]` for multi-keyword search |
| **Excel 2D Context & Extraction**| None | **Filter scope (`--search-column/row`), transpose row/col context (`--output-row/col`)** |
| **Directory Input (without `-r`)** | Errors (`Is a directory`) | **Prints warning (`Is a directory`) & searches top-level files** (use `-r` / `-d recurse` for subdirectories) |
| **Default File Exclusions** | None (searches all files) | **Auto-excludes VCS/IDE folders (`.git`, etc.), OS/Office/editor temp files, and `.gitignore` rules by default** |
| **Text Encoding Auto-detection**| Uses system locale (`LANG`) | **Auto-detects UTF-8 (with BOM) → UTF-16 → CP932 → EUC-JP → Shift_JIS per file** |

---

## Installation

### Recommended: Using `uv`

This project uses `uv` for dependency management.

1. Clone or download this repository.
2. In the project root directory, run:
   ```bash
   uv pip install -e .
   ```

### Using standard `pip`

Make sure Python 3.11+ is installed, then run:

```bash
pip install .
```

Once installed, the `officegrep` command will be globally available in your terminal.

---

## Basic Usage

### 1. Basic Text Search

```bash
# Search for a keyword in a specific file
officegrep "keyword" memo.txt

# Recursively search all text and Excel files in a folder
officegrep -r "error_code" ./logs/

# Case-insensitive search
officegrep -i "python" main.py
```

### 2. OR Search with Bracket Expansion

```bash
# Search for "apple" OR "orange" OR "banana"
officegrep "[apple,orange,banana]" fruit_list.xlsx
```

### 3. Wildcard Path Search (Globbing)

`officegrep` expands wildcards internally, making it work seamlessly even on Windows terminals that do not automatically expand wildcards.

```bash
officegrep "TODO" *.txt *.xlsx
```

### 4. Standard Input (STDIN) & Pipeline Search

`officegrep` supports piping from standard input. Omit path arguments or use `-` to search STDIN.

```bash
# Pipe text stream directly into officegrep
cat server.log | officegrep "ERROR"

# Search STDIN with filename header (-H)
cat server.log | officegrep -H "ERROR"

# Search STDIN and local files simultaneously
cat server.log | officegrep "ERROR" - local_app.log
```


---

## Advanced Excel Features

`officegrep` shines when searching through Excel spreadsheets (`.xlsx`, `.xlsm`). In addition to identifying target cells, it can extract surrounding row/column contexts.

### 1. Display Row and Column Contexts

```bash
# Print 2 rows of context above and below the matched cell
officegrep "Target" -C 2 sales_report.xlsx

# Print 1 column of context to the left and right of the matched cell
officegrep "Total" --col-context 1 sales_report.xlsx
```

### 2. Output Specific Row/Column Values (`--output-row` & `--output-column`)

Allows you to display values from specific columns (or rows) in the same row (or column) as the matched cell.

```bash
# Show columns C and K for the row where "Smith" was found
officegrep "Smith" --output-row "C,K" employee_list.xlsx
# Example output (default: target cell first):
# employee_list.xlsx:Sheet1:F3: Smith | C3: Sales | K3: Tokyo HQ

# Order output row context in natural A->Z column order:
officegrep "Smith" --output-row "C,K" --order-by-column employee_list.xlsx
# Example output:
# employee_list.xlsx:Sheet1:F3: C3: Sales | F3: Smith | K3: Tokyo HQ
```

```bash
# Show rows 5 to 10 for the column where "Product A" was found (multiline output)
officegrep "Product A" --output-column "5:10" sales.xlsx
# Example output:
# sales.xlsx:Sheet1:A1: Product A
# sales.xlsx:Sheet1-A5- Val5
# sales.xlsx:Sheet1-A6- Val6
```


### 3. Restrict Search Scope

Limit the search scan to specific ranges in your sheet.

```bash
# Only search in columns C through K
officegrep "Goal" --search-column "C:K" budget.xlsx

# Only search in rows 3 and 5
officegrep "Confirmed" --search-row "3,5" status.xlsx
```

---

## Command Line Options

| Option | Short | Description |
| :--- | :--- | :--- |
| **General Options** | | |
| `--help` | | Show this help message and exit. |
| `--config=FILE` | `--config-file=FILE` | Load configuration options from FILE. |
| `--version` | | Show program's version number and exit. |
| `--verbose` | | Display verbose run execution details (encoding info, skipped files, etc.) to stderr. |
| `-i` | `--ignore-case` | Ignore case distinctions. |
| `-r` | `--recursive` | Search directories recursively, without following symbolic links. |
| `-R` | `--dereference-recursive` | Search directories recursively, following all symbolic links. |
| `--dereference` | | Follow symbolic links in recursive directory searches. |
| `-d ACTION` | `--directories=ACTION` | Analyze directories: `read` (searches top-level files; default), `recurse`, or `skip`. |
| `-T` | `--initial-tab` | Make tabs line up for visual alignment. |
| `-E`, `-P`, `--regex` | `--extended-regexp` / `--perl-regexp` | Treat pattern as a regular expression. |
| `-G` | `--basic-regexp` | Interpret pattern as a POSIX Basic Regular Expression (BRE). |
| `-F` | `--fixed-strings` | Interpret patterns as fixed strings (default; overrides regex flags if placed after). |
| `-l` | `--files-with-matches` | Only print the names of files with matching lines/cells. |
| `-L` | `--files-without-match` | Only print the names of files that contain no matches. |
| `-Z` | `--null` | Output a zero byte (NUL character) after each file name instead of a newline. |

| `-v` | `--invert-match` | Invert the sense of matching to select non-matching lines/cells. |
| `-x` | `--line-regexp` | Force pattern to match only whole lines/cell values. |
| `-w` | `--word-regexp` | Force pattern to match only whole words. |
| `-o` | `--only-matching` | Show only the part of a line/cell that matches the pattern. |
| `-c` | `--count` | Only print a count of matching lines/cells per file. |
| `-n` | `--line-number` | Prefix each line of output with location details (default). |
| `--no-location` | | Suppress line numbers in text files, and sheet names/cell references in Excel files. |
| `--location-only` | | Only print the locations of matches, omitting the contents. |
| `-h` | `--no-filename` | Suppress the prefixing of file names on output. |
| `-H` | `--with-filename` | Print the file name for each match (default when searching multiple files). |
| `-q` | `--quiet` / `--silent` | Quiet mode. Do not write to stdout/stderr. Exit with code 0 if a match is found. |
| `-s` | `--no-messages` | Suppress error messages about nonexistent or unreadable files. |

| `-m NUM` | `--max-count=NUM` | Stop reading a file after NUM matching lines/cells. |
| `-M NUM` | `--max-line-length=NUM`, `--max-columns` | Truncate printed line/cell text if longer than NUM characters. |
| `-f FILE` | `--file=FILE` | Obtain search patterns from FILE, one per line (multiple allowed, OR search). |
| `--files-from=FILE` | | Read target file list from FILE (use '-' for STDIN). |
| `--encoding=ENC` | | Specify text file encoding (e.g., `utf-8`, `cp932`, `euc-jp`), overriding auto-detection. |
| `--stdin-encoding=ENC`| | Specify text encoding for standard input (e.g., `utf-8`, `cp932`, `utf-16le`). |
| `-e PATTERN` | `--regexp=PATTERN` | Specify a search pattern (multiple allowed, OR search). |
| `--regex-e=PATTERN` | | Interpret this pattern as regex, regardless of the global `--regex` flag. |
| `--include=PAT` | | Search only files whose base name matches PAT (supports wildcards `*`, `?`). |
| `--exclude=PAT` | | Skip files whose base name matches PAT (supports wildcards `*`, `?`). |
| `--exclude-dir=DIR` | | Skip directories matching DIR. |
| `--no-default-exclude`| | Disable default exclusions (VCS/IDE directories and OS/Office metadata files). |
| `--path-separator=SEP`| `--path-sep` | Set path separator for output (`slash` for `/`, `backslash` for `\`, `native` for OS default). |
| `--newline=MODE` | | Set line ending character for standard output (`lf` for `\n`, `crlf` for `\r\n`, `native`). |
| `--glob-case-sensitivity=MODE`| `--glob-case` | Set case sensitivity for glob patterns (`sensitive`, `insensitive`, `os`). |

| `--hidden` | | Include hidden files (filenames starting with '.') in wildcard matching and searches. |
| `--git-ignore` | `--no-git-ignore` | Respect `.gitignore` files during directory search (enabled by default; use `--no-git-ignore` to disable). |
| `--max-depth=NUM` | | Descend at most NUM levels of directories during recursive search. |
| `--relative` | `--relative-path` | Format output file paths relative to current working directory. |
| `--absolute` | `--absolute-path` | Format output file paths as absolute paths. |
| `--label=LABEL` | | Use LABEL as the display name for standard input instead of `(standard input)`. |
| `-z` | `--null-data` | Treat input data as a set of lines, each terminated by a NUL byte (`\0`) instead of a newline. |
| `--text-only` | `-I`, `--text-files` | Process only text files (skip Excel and binary files). |
| `--excel-only` | `--excel-files` | Process only Excel spreadsheets (.xlsx, .xlsm; skip text and binary files). |
| `--line-buffered` | | Use line buffering on output (flush output immediately after every line/match). |




| `--color[=WHEN]` | `--colour` | Highlight matching strings, file names, and line numbers (`always`, `never`, `auto`). |

| `-B NUM` | `--before-context`, `--before-row` | Print NUM lines/rows of leading context before matching lines/cells. |
| `-A NUM` | `--after-context`, `--after-row` | Print NUM lines/rows of trailing context after matching lines/cells. |
| `-C NUM` | `--context`, `--row-context` | Print NUM lines/rows of output context. |
| `--group-separator=SEP`| | Set group separator string for context lines (default: `--`). |
| `--no-group-separator` | | Do not print group separators between context blocks. |
| **Excel Options** | | |
| `--no-sheetname` | | Suppress sheet names in Excel output. |
| `--sheet=PAT` | | Search only Excel worksheets matching PAT (supports wildcards `*`, `?`). |
| `--exclude-sheet=PAT` | | Skip Excel worksheets matching PAT (supports wildcards `*`, `?`). |
| `--before-col=NUM` | | Print NUM columns of leading context to the left of matching cells. |
| `--after-col=NUM` | | Print NUM columns of trailing context to the right of matching cells. |
| `--col-context=NUM` | | Print NUM columns of output context to the left and right of matching cells. |
| `--output-column=ROWS`| | Output specified row(s) in the same column as matching cells. |
| `--output-row=COLS` | | Output specified column(s) in the same row as matching cells. |
| `--order-by-column` | `--col-order` | Order `--output-row` columns in natural A->Z order instead of placing target cell value first. |
| `--search-column=COLS`| | Limit search to specified column(s) (e.g., `C`, `C,K`, or `C:K`). |
| `--search-row=ROWS` | | Limit search to specified row(s) (e.g., `5`, `5,10`, or `5:10`). |

---

## Configuration Files (`.officegreprc`)

`officegrep` supports loading default CLI options from configuration files. By default, it automatically reads configuration files from the following locations (if present):

1. `~/.officegreprc` (User home directory)
2. `~/.config/officegrep/config` (XDG standard config path)
3. `./.officegreprc` (Current working directory / repository root)

You can also specify a custom configuration file using `--config` (or `--config-file`):

```bash
officegrep --config /path/to/my_config.conf "search_term" ./
```

### Example `.officegreprc`

```ini
# ~/.officegreprc
ignore-case = true
path-separator = slash
git-ignore = true
exclude = *.log
exclude-dir = node_modules
exclude-dir = .venv
```

Command line arguments specified at runtime always override options set in configuration files.

---

## Default Exclusions

Unless `--no-default-exclude` is specified, the following files and directories are automatically excluded from the search:

- **Metadata and Temporary Files**:
  - Hidden files (filenames starting with `.`) and Windows Hidden/System files (unless `--hidden` is passed).
  - `~$*` (Office temporary/owner files)
  - `*.tmp`
  - `*~`, `*.swp`, `*.swo`, `.#*` (Linux/Vim/Emacs temporary and swap files)
  - `.DS_Store`
  - `Thumbs.db`
  - `desktop.ini`
- **Version Control & IDE Settings**:
  - `.git`, `.svn`, `.idea`, `.zed`
- **Git Ignore Rules**:
  - Respects `.gitignore` files in directory searches by default (can be disabled with `--no-git-ignore`).

---

## Exit Status

| Exit Code | Meaning |
| :--- | :--- |
| **`0`** | One or more matching lines or cells were found. |
| **`1`** | No matching lines or cells were found. |
| **`2`** | An error occurred (e.g., syntax errors, invalid regular expressions, or missing files). |

*Note: In quiet mode (`-q`/`--quiet`), the command exits with code `0` immediately upon finding the first match.*

---

## License

MIT License (See LICENSE file or repository details for more information).
