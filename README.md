# officegrep

[![Python Version](https://img.shields.io/badge/python-%3E%3D%203.11-blue.svg)](https://www.python.org/)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![uv](https://img.shields.io/badge/uv-purple?logo=uv&logoColor=white)](https://github.com/astral-sh/uv)
[![CI](https://github.com/siro-2021/officegrep/actions/workflows/test.yml/badge.svg)](https://github.com/siro-2021/officegrep/actions)

`officegrep` is a lightweight, accurate, grep-like CLI tool that searches both text files and Excel files (`.xlsx`, `.xlsm`) with location details (such as line numbers, sheet names, and cell coordinates). 

It is cross-platform (Linux, macOS, Windows) and optimized for both Unix shells and Windows terminals (PowerShell / Command Prompt). It supports features like automatic wildcard expansion (Globbing) natively when needed.

---

## Key Features

- **Multi-format Support**:
  - Text-based: `.txt`, `.md`, `.csv`, `.tsv`
  - Excel-based: `.xlsx`, `.xlsm` (searches evaluated cell values/results; raw formulas are excluded).
- **Detailed Location Output**:
  - Displays **line numbers** for text files (e.g., `filename:12: content` or `12: content`).
  - Displays **sheet names** and **cell coordinates** for Excel files (e.g., `filename:Sheet1:K3: cell_value` or `Sheet1:K3: cell_value`).
- **Grep-like Options**:
  - Built-in support for recursive search (`-r`), case insensitivity (`-i`), regular expressions (`-E`/`-P`/`--regex`), displaying only the matching part (`-o`), files-with-matches/without-match (`-l`/`-L`), exclusions (`--exclude`/`--exclude-dir`), and more.
- **OR Search with Bracket Expansion**:
  - Wrap multiple search patterns in brackets like `[pattern1,pattern2]` to search for any match (not supported in regex/BRE mode).
- **Advanced Excel Context & Extraction Options**:
  - Restrict the search scope to specific rows/columns (`--search-row`, `--search-column`).
  - Output associated row/column context values transposed alongside the match (`--output-row`, `--output-column`).
- **Configuration Files (`.officegreprc`)**:
  - Automatically loads default CLI options from `~/.officegreprc` or `~/.config/officegrep/config` (or a custom file via `--config`).
- **Automatic `.gitignore` Support**:
  - Automatically parses `.gitignore` files during recursive directory searches (enabled by default; toggle with `--git-ignore`/`--no-git-ignore`).

---

## Differences from Traditional `grep`

While `officegrep` provides familiar `grep` CLI options (`-i`, `-r`, `-v`, `-n`, `-o`, `-w`, `-l`, `-L`, `-c`, `-A`, `-B`, `-C`), it differs from standard GNU `grep` in several key ways designed to optimize workflow across Office spreadsheets and text files:

| Feature / Behavior | Standard GNU `grep` | `officegrep` |
| :--- | :--- | :--- |
| **Default Pattern Matching** | Regular Expression (BRE) | **Fixed String / Literal** (use `-E`/`--regex` for regular expressions) |
| **Supported File Formats** | Plain text files only | **Text (`.txt`, `.md`, `.csv`, `.tsv`) AND Excel (`.xlsx`, `.xlsm`)** |
| **Output Location Format** | `filename:line_number:content` | **Text**: `filename:line_number:content` (single file: `line_number:content`)<br>**Excel**: `filename:sheetname:cellref: cell_value` (single file: `sheetname:cellref: cell_value`) |
| **Multi-Keyword OR Search** | Requires `-e pat1 -e pat2` or regex OR | **Native bracket expansion** `[pat1,pat2]` for multi-keyword search |
| **Excel 2D Context & Extraction**| None | **Filter scope (`--search-column/row`), transpose row/col context (`--output-row/col`)** |
| **Directory Input (without `-r`)** | Errors (`Is a directory`) | **Prints warning (`Is a directory`) & searches top-level files** (use `-r` / `-d recurse` for subdirectories) |
| **Default File Exclusions** | None (searches all files) | **Auto-excludes VCS/IDE folders (`.git`, etc.), OS/Office temp files, hidden files, and respects `.gitignore` rules** |
| **Text Encoding Auto-detection**| Uses system locale (`LANG`) | **Auto-detects UTF-8 (with BOM) → UTF-16 → CP932 → EUC-JP → Shift_JIS per file** |
| **Configuration File Support**| None (requires alias or script wrapper) | **Auto-reads `.officegreprc` from home/XDG (or custom via `--config`)** |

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

> [!NOTE]
> **Pattern Quoting Best Practice**: Surrounding `PATTERN` with double quotes (e.g., `"pattern"`) or single quotes (e.g., `'pattern'`) is recommended to prevent shell environments (bash, zsh, PowerShell, CMD) from expanding spaces, glob wildcards (`*`, `?`), or bracket syntax (`[pat1,pat2]`). Quotes can be omitted for simple single-word patterns without special characters or spaces.

### 1. Basic Text Search

```bash
# Search for a keyword in a specific file (single file omits filename prefix by default)
officegrep "keyword" memo.txt

# Force filename display with -H or multi-file search
officegrep -H "keyword" memo.txt

# Recursively search all text and Excel files in a folder
officegrep -r "error_code" ./logs/

# Case-insensitive search
officegrep -i "python" main.py
```

### 2. Regular Expression Search

By default, `officegrep` treats search patterns as literal strings. To use regular expressions, use the `-E` (or `--regex`) flag.

```bash
# Search for lines containing digits (0-9) using regex
officegrep -E "[0-9]+" data.txt

# Search for patterns containing 'error' followed by digits
officegrep -E "error\d+" server.log

# Perform a case-insensitive regex search
officegrep -E -i "^import\s+[a-z]+" main.py
```

> [!IMPORTANT]
> When `-E` / `--regex` is enabled, the bracket expansion syntax (`[pat1,pat2]` for OR search) is automatically disabled to prevent conflicts with regex character classes (e.g., `[a-z]`).

### 3. OR Search

`officegrep` provides multiple ways to perform OR searches (finding lines/cells matching any of the specified keywords).

#### Option A: Bracket Expansion (Easiest)
Use comma-separated keywords inside brackets `[query1,query2,...]`.

```bash
# Search for "apple" OR "orange" OR "banana"
officegrep "[apple,orange,banana]" fruit_list.xlsx
```

#### Option B: Multiple `-e` Flags
Use multiple `-e` (or `--regexp`) options. This is useful when keywords contain spaces or commas.

```bash
# Search for "apple pie" OR "orange juice"
officegrep -e "apple pie" -e "orange juice" dessert.txt
```

#### Option C: Regex OR operator (`|`)
Enable regex search with `-E` (or `--regex`) and use the regex OR operator (`|`).

```bash
# Search for "apple" OR "orange" using regular expression
officegrep -E "apple|orange" fruit_list.xlsx
```

### 4. Wildcard Path Search (Globbing)

`officegrep` expands wildcards internally, making it work seamlessly even on Windows terminals that do not automatically expand wildcards.

```bash
officegrep "TODO" *.txt *.xlsx
```

### 5. Standard Input (STDIN) & Pipeline Search

`officegrep` supports piping from standard input. Omit path arguments or use `-` to search STDIN.

```bash
# Pipe text stream directly into officegrep
cat server.log | officegrep "ERROR"

# Search STDIN with filename header (-H)
cat server.log | officegrep -H "ERROR"

# Search STDIN and local files simultaneously
cat server.log | officegrep "ERROR" - local_app.log
```

You can also combine multiple `officegrep` commands using pipelines to perform **AND searches** (finding lines/cells that match multiple keywords).

```bash
# AND Search: Find lines in server.log containing BOTH "error" and "database"
officegrep "error" server.log | officegrep "database"
```

---

## Advanced Excel Features

`officegrep` shines when searching through Excel spreadsheets (`.xlsx`, `.xlsm`). In addition to identifying target cells, it can extract surrounding row/column contexts.

### 1. Output Format & Display Modes

- **Single file search** (default): `Sheet1:K3: Smith`
- **Multiple files or `-H`**: `employee_list.xlsx:Sheet1:K3: Smith`
- **With `--no-sheetname`**: `K3: Smith` (or `employee_list.xlsx:K3: Smith`)
- **With `--no-location`**: `Smith` (or `employee_list.xlsx:Sheet1: Smith`)
- **With `--location-only`**: `Sheet1:K3` (or `employee_list.xlsx:Sheet1:K3`)

### 2. Display Row and Column Contexts

```bash
# Print 2 rows of context above and below the matched cell
officegrep "Target" -C 2 sales_report.xlsx

# Print 1 column of context to the left and right of the matched cell
officegrep "Total" --col-context 1 sales_report.xlsx
```

### 3. Output Specific Row/Column Values (`--output-row` & `--output-column`)

Allows you to display values from specific columns (or rows) in the same row (or column) as the matched cell.

```bash
# Show columns C and K for the row where "Smith" was found (single file output)
officegrep "Smith" --output-row "C,K" employee_list.xlsx
# Example output (default: target cell first):
# Sheet1:F3: Smith | C3: Sales | K3: Tokyo HQ

# Include filename with -H:
officegrep -H "Smith" --output-row "C,K" employee_list.xlsx
# Example output:
# employee_list.xlsx:Sheet1:F3: Smith | C3: Sales | K3: Tokyo HQ

# Order output row context in natural A->Z column order:
officegrep -H "Smith" --output-row "C,K" --order-by-column employee_list.xlsx
# Example output:
# employee_list.xlsx:Sheet1:F3: C3: Sales | F3: Smith | K3: Tokyo HQ
```

```bash
# Show rows 5 to 10 for the column where "Product A" was found (multiline output)
officegrep -H "Product A" --output-column "5:10" sales.xlsx
# Example output:
# sales.xlsx:Sheet1:A1: Product A
# sales.xlsx:Sheet1-A5- Val5
# sales.xlsx:Sheet1-A6- Val6
```

### 4. Restrict Search Scope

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
| **General & Execution Options** | | |
| `--help` | | Show this help message and exit. |
| `--version` | | Show program's version number and exit. |
| `--config=FILE` | `--config-file=FILE` | Load configuration options from FILE. |
| `--verbose` | | Display verbose run execution details (encoding info, skipped files, etc.) to stderr. |
| `--sandbox` | | Run in sandbox mode (disables environment variable expansion and restricts search to paths under current directory). |
| `-q` | `--quiet`, `--silent` | Quiet mode. Do not write to stdout/stderr. Exit with code 0 if a match is found. |
| `-s` | `--no-messages` | Suppress error messages about nonexistent or unreadable files. |
| `--color[=WHEN]` | `--colour` | Highlight matching strings, file names, and line numbers (`always`, `never`, `auto`). |
| `--line-buffered` | | Use line buffering on output (flush output immediately after every line/match). |
| `--newline=MODE` | | Set line ending character for standard output (`lf` for `\n`, `crlf` for `\r\n`, `native`). |
| **Pattern Matching Options** | | |
| `-i` | `--ignore-case` | Ignore case distinctions. |
| `-E`, `-P`, `--regex` | `--extended-regexp`, `--perl-regexp` | Treat pattern as a regular expression. |
| `-G` | `--basic-regexp` | Interpret pattern as a POSIX Basic Regular Expression (BRE). |
| `-F` | `--fixed-strings` | Interpret patterns as fixed strings (default; overrides regex flags if placed after). |
| `-v` | `--invert-match` | Invert the sense of matching to select non-matching lines/cells. |
| `-x` | `--line-regexp` | Force pattern to match only whole lines/cell values. |
| `-w` | `--word-regexp` | Force pattern to match only whole words. |
| `-e PATTERN` | `--regexp=PATTERN` | Specify a search pattern (multiple allowed, OR search). |
| `--regex-e=PATTERN` | | Interpret this pattern as regex, regardless of the global `--regex` flag. |
| `--force-unsafe-regex`| | Force execution of potentially unsafe regular expressions (vulnerable to ReDoS). |
| `-f FILE` | `--file=FILE` | Obtain search patterns from FILE, one per line (multiple allowed, OR search). |
| **File Selection & Traversal** | | |
| `-r` | `--recursive` | Search directories recursively, without following symbolic links. |
| `-R` | `--dereference-recursive` | Search directories recursively, following all symbolic links. |
| `--dereference` | | Follow symbolic links in recursive directory searches. |
| `-d ACTION` | `--directories=ACTION` | Analyze directories: `read` (searches top-level files; default), `recurse`, or `skip`. |
| `--max-depth=NUM` | | Descend at most NUM levels of directories during recursive search. |
| `--include=PAT` | | Search only files whose base name matches PAT (supports wildcards `*`, `?`). |
| `--exclude=PAT` | | Skip files whose base name matches PAT (supports wildcards `*`, `?`). |
| `--exclude-dir=DIR` | | Skip directories matching DIR. |
| `--no-default-exclude`| | Disable default exclusions (VCS/IDE directories and OS/Office metadata files). |
| `--git-ignore` | `--no-git-ignore` | Respect `.gitignore` files during directory search (enabled by default; use `--no-git-ignore` to disable). |
| `--hidden` | | Include hidden files (filenames starting with '.') in wildcard matching and searches. |
| `--glob-case-sensitivity=MODE`| `--glob-case` | Set case sensitivity for glob patterns (`sensitive`, `insensitive`, `os`). |
| `--text-only` | `-I`, `--text-files` | Process only text files (skip Excel and binary files). |
| `--excel-only` | `--excel-files` | Process only Excel spreadsheets (.xlsx, .xlsm; skip text and binary files). |
| `--files-from=FILE` | | Read target file list from FILE (use '-' for STDIN). |
| **Output Control & Location** | | |
| `-n` | `--line-number` | Prefix each line of output with location details (default). |
| `--no-location` | | Suppress line numbers in text files, and sheet names/cell references in Excel files. |
| `--location-only` | | Only print the locations of matches, omitting the contents. |
| `-h` | `--no-filename` | Suppress the prefixing of file names on output. |
| `-H` | `--with-filename` | Print the file name for each match (default when searching multiple files). |
| `-o` | `--only-matching` | Show only the part of a line/cell that matches the pattern. |
| `-c` | `--count` | Only print a count of matching lines/cells per file. |
| `-l` | `--files-with-matches` | Only print the names of files with matching lines/cells. |
| `-L` | `--files-without-match` | Only print the names of files that contain no matches. |
| `-Z` | `--null` | Output a zero byte (NUL character) after each file name instead of a newline. |
| `-z` | `--null-data` | Treat input data as a set of lines, each terminated by a NUL byte (`\0`) instead of a newline. |
| `-M NUM` | `--max-line-length=NUM`, `--max-columns` | Truncate printed line/cell text if longer than NUM characters. |
| `-m NUM` | `--max-count=NUM` | Stop reading a file after NUM matching lines/cells. |
| `-T` | `--initial-tab` | Make tabs line up for visual alignment. |
| `--path-separator=SEP`| `--path-sep` | Set path separator for output (`slash` for `/`, `backslash` for `\`, `native` for OS default). |
| `--relative` | `--relative-path` | Format output file paths relative to current working directory. |
| `--absolute` | `--absolute-path` | Format output file paths as absolute paths. |
| `--label=LABEL` | | Use LABEL as the display name for standard input instead of `(standard input)`. |
| `--encoding=ENC` | | Specify text file encoding (e.g., `utf-8`, `cp932`, `euc-jp`), overriding auto-detection. |
| `--stdin-encoding=ENC`| | Specify text encoding for standard input (e.g., `utf-8`, `cp932`, `utf-16le`). |
| **Context Options** | | |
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
| `--allow-large-files` | | Allow processing of large Excel files (>50MB or >100,000 rows / 1,000 columns) without size limitation warning. |
| `--search-column=COLS`| | Limit search to specified column(s) (e.g., `C`, `C,K`, or `C:K`). |
| `--search-row=ROWS` | | Limit search to specified row(s) (e.g., `5`, `5,10`, or `5:10`). |

---

## Configuration Files (`.officegreprc`)

`officegrep` supports loading default CLI options from configuration files. By default, it automatically reads configuration files from the following locations (if present):

1. `~/.officegreprc` (User home directory)
2. `~/.config/officegrep/config` (XDG standard config path)

*(Note: For security reasons, `.officegreprc` in the current working directory is no longer automatically loaded. To load a local configuration file, you must specify it explicitly).*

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
- **Git Ignore Rules (`.gitignore`)**:
  - Automatically parses `.gitignore` files in searched directory trees and excludes matching files/directories (enabled by default; disable with `--no-git-ignore`).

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
