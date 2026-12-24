# mytimesheet

`mytimesheet` creates an Excel timesheet estimate from local file modification
activity. It is a Python package first, with a small Stata wrapper for users who
want to launch the Python workflow from Stata.

The package does not hard-code a person, machine, date range, or Google Drive
account. By default it discovers common local folders on the current machine:

- `~/Library/CloudStorage/GoogleDrive-*/My Drive`
- `~/Library/CloudStorage/GoogleDrive-*/Shared drives`
- `~/Documents`
- `~/Desktop`

You can override those scan roots from the command line, a Stata option, or the
`MYTIMESHEET_SCAN_DIRS` environment variable.

## Files

- `mytimesheet/`: reusable Python package.
- `timesheet_generator.py`: compatibility entrypoint for direct script use.
- `pyproject.toml`: package metadata and console-script entrypoint.
- `requirements.txt`: minimal Python dependency list.
- `mytimesheet.ado`: Stata wrapper that calls Python.
- `mytimesheet.sthlp`: Stata help file.
- `mytimesheet.pkg` and `stata.toc`: Stata package-index files.

## Install Python Requirements

The Stata command requires Stata 16 or later. The Python package requires Python
3.9 or later and `openpyxl` 3.1 or later.

To use the Python package, get this folder first, then install the requirements
from inside it:

```bash
git clone https://github.com/ericabooth/mytimesheet-python-public.git
cd mytimesheet-python-public
python3 -m pip install -r requirements.txt
```

On a Mac with Homebrew Python, the Stata command uses `/opt/homebrew/bin/python3`
first, and current Homebrew Python does not accept `pip install` outside a
virtual environment. Make a virtual environment once:

```bash
/opt/homebrew/bin/python3 -m venv ~/mytimesheet-env
~/mytimesheet-env/bin/python3 -m pip install "openpyxl>=3.1"
```

Then name it in `python()`:

```stata
mytimesheet last-week, python("~/mytimesheet-env/bin/python3")
```

For editable local development:

```bash
python3 -m pip install -e .
```

After editable install, the `mytimesheet` command should be available:

```bash
mytimesheet --version
```

You can also run without installing the console script:

```bash
python3 timesheet_generator.py --version
python3 -m mytimesheet --version
```

## Python Usage

Previous completed Monday-Sunday week:

```bash
python3 timesheet_generator.py last-week --output timesheet_last_week.xlsx
```

Previous completed calendar month:

```bash
python3 timesheet_generator.py last-month --output timesheet_last_month.xlsx
```

Trailing 7-day or 30-day window:

```bash
python3 timesheet_generator.py last-week --rolling --output trailing_7_days.xlsx
python3 timesheet_generator.py last-month --rolling --output trailing_30_days.xlsx
```

Explicit date range:

```bash
python3 timesheet_generator.py range --start 2026-06-01 --end 2026-06-30 --output june.xlsx
```

Scan specific folders:

```bash
python3 timesheet_generator.py last-week \
  --scan-dir "$HOME/Documents" \
  --scan-dir "$HOME/Desktop" \
  --output timesheet.xlsx
```

Use a semicolon-separated scan list:

```bash
MYTIMESHEET_SCAN_DIRS="$HOME/Documents;$HOME/Desktop" \
  python3 timesheet_generator.py last-week
```

## Stata Usage

The Stata wrapper is a helper that sends options to Python and creates the Excel
workbook. The Python package remains the source of the workbook logic.

The wrapper chooses Python in this order when `python()` is not supplied:

1. `/opt/homebrew/bin/python3`
2. `/usr/local/bin/python3`
3. `python3` from the shell path (`python` on Windows)

The selected Python must have `openpyxl` installed. The wrapper prints the
selected interpreter each time it runs, for example:

```text
Running mytimesheet Python generator...
Python: /opt/homebrew/bin/python3
```

If the selected Python is wrong, pass `python("...")` explicitly.

The wrapper expands a leading `~` in the installed script path (which is how
`findfile` reports it under the default macOS and Linux PLUS folders), in
`python()`, and in `output()`. If Python does not run or the generator stops
with an error, `mytimesheet` stops with Stata error 498 after Python's message.
Every argument (paths, `scandirs()`, `title()`) is passed to Python in single
quotes on macOS and Linux, so double quotes and `$` text arrive unchanged; spaces
around the `;` separators in `scandirs()` are ignored.

### Install in Stata

```stata
net install mytimesheet, from("https://raw.githubusercontent.com/ericabooth/mytimesheet-python-public/main/") replace
which mytimesheet
help mytimesheet
mytimesheet last-week, output("timesheet_last_week.xlsx")
```

### Stata Examples

Previous completed week:

```stata
mytimesheet
```

Previous completed calendar month:

```stata
mytimesheet last-month, output("timesheet_last_month.xlsx")
```

Explicit range:

```stata
mytimesheet range, start(2026-06-01) end(2026-06-30) output("june.xlsx")
```

Trailing 7 days:

```stata
mytimesheet last-week, rolling output("trailing_7_days.xlsx")
```

Custom scan folders:

```stata
mytimesheet last-week, scandirs("/Users/me/Documents;/Users/me/Desktop")
```

Use a specific Python executable:

```stata
mytimesheet last-month, python("/opt/homebrew/bin/python3") output("timesheet.xlsx")
```

Install `openpyxl` in a virtual environment and use that Python:

```bash
/opt/homebrew/bin/python3 -m venv ~/mytimesheet-env
~/mytimesheet-env/bin/python3 -m pip install "openpyxl>=3.1"
```

```stata
mytimesheet last-week, python("~/mytimesheet-env/bin/python3")
```

## Workbook Logic

The generated workbook has two sheets:

- `Summary`: daily rows with formulas for earliest start, latest end, estimated
  elapsed work span, workday flag, and weekly summary totals.
- `Activity`: folder-level evidence showing work date, folder name, folder path,
  earliest action, latest action, and file modification counts.

The default workday boundary is `02:00`. File changes before 2 AM count toward
the previous workday. You can change this with `--boundary HH:MM` in Python or
`boundary(HH:MM)` in Stata.

Estimated work hours are the elapsed span between the first and last observed
file activity for a workday. Treat this as an evidence-backed estimate, not a
literal time clock.

## Scanner Behavior

On macOS, `mytimesheet` uses Spotlight (`mdfind`) when available because it is
much faster for large Google Drive and local folders. If Spotlight is unavailable,
fails for a folder, or finds nothing in a folder (for example one outside the
Spotlight index), the default `auto` scanner walks that folder instead and says
so. `--scanner spotlight` uses Spotlight only.

You can force a scanner:

```bash
python3 timesheet_generator.py last-week --scanner spotlight
python3 timesheet_generator.py last-week --scanner walk
```

The Stata equivalent is:

```stata
mytimesheet last-week, scanner(walk)
```

## Notes and Caveats

- The output depends on local file modification timestamps and the directories
  the user chooses to scan.
- Some cloud-sync tools preserve server-side timestamps rather than local edit
  times. Review the `Activity` sheet before using the output for reporting.
- The package excludes common noisy folders such as `.git`, virtual
  environments, caches, `node_modules`, `tmp`/`temp`, and system metadata
  files. Folder names are matched exactly, and only below each scan root, so a
  scan root that itself sits inside a folder called `tmp` or `venv` still works.
- If no activity is found, the workbook is still created with date rows and empty
  activity evidence.

## Troubleshooting

### `ModuleNotFoundError: No module named 'openpyxl'`

This means Stata launched a Python interpreter that does not have `openpyxl`.
Check the interpreter printed by the wrapper, then install `openpyxl` into that
interpreter. Current Homebrew Python does not accept `pip install` outside a
virtual environment, so make one that has `openpyxl`:

```bash
/opt/homebrew/bin/python3 -m venv ~/mytimesheet-env
~/mytimesheet-env/bin/python3 -m pip install "openpyxl>=3.1"
```

Then point Stata to that Python, or to any other Python that already has
`openpyxl`:

```stata
mytimesheet last-week, python("~/mytimesheet-env/bin/python3")
```

The Stata command uses `/opt/homebrew/bin/python3` when it exists, so `openpyxl`
must be in that Python or in the one you name in `python()`.

### `which mytimesheet` finds the wrong file

Run:

```stata
which mytimesheet
adopath
```

If `which mytimesheet` shows a path outside your PLUS folder (on a Mac usually
`~/Library/Application Support/Stata/ado/plus/m/`), Stata is using another copy
that comes earlier on the ado-path. Delete or rename that copy, then type
`discard`.



## Changelog

- **Stata wrapper 0.2.2 / Python package 0.2.1 (9 Nov 2026):** the wrapper passes
  every argument in single quotes on macOS and Linux (double quotes and `$` text
  in `title()` or paths used to be dropped or expanded by the shell), defaults to
  `python` on Windows and wraps the shell line so `cmd.exe` keeps its quotes.
  `scandirs()` ignores spaces around `;`. Python: excluded folder names (`tmp`,
  `temp`, `venv`, `.git` and so on) are matched as whole names below the scan
  root only, so a root under `/tmp` or `~/Documents/Temp` no longer gives zero
  activity, and exclusions now work with Windows paths; `--scanner auto` walks a
  folder when Spotlight returns nothing for it. The Stata package no longer
  copies `README.md`, `LICENSE`, `pyproject.toml` and `requirements.txt` as
  ancillary files.
- **Stata wrapper 0.2.1 (9 Nov 2026):** the wrapper expands a leading `~` in the
  generator path, `python()`, and `output()`. Before, under the default macOS or
  Linux PLUS folder, `findfile` returned `~/.../timesheet_generator.py`, the shell
  passed it to Python unexpanded inside quotes, Python could not open it, and the
  command did nothing with rc 0. The wrapper now also stops with error 498 when
  the generator does not finish (`timesheet_generator.py` writes a marker passed
  with `--done-file` only on success), and with error 601 when the script is not
  installed. The Python package itself is unchanged at 0.2.0.
- **0.2.0 (27 Jun 2026):** Python package plus Stata wrapper.

## Author

Eric A. Booth, Sr Researcher, Texas 2036 (eric.a.booth@gmail.com).
