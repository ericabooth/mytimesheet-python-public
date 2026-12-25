*! version 0.2.3 25dec2026
*! Eric A. Booth, Sr Researcher, Texas 2036 (eric.a.booth@gmail.com)
* 0.2.3 25dec2026: \$ in output() and python() stays as typed
* 0.2.2 09nov2026: any characters in title() and paths; python is the default
*       interpreter on Windows; spaces around ; in scandirs(); excluded folder
*       names matched below each scan folder only
* 0.2.1 09nov2026: leading ~ in the generator path, python(), and output();
*       confirms that the timesheet was written
* 0.2.0 27jun2026: Python package plus Stata wrapper
program define mytimesheet
    version 16.0
    syntax [anything(name=period)] [, START(string) END(string) OUTPUT(string) PYTHON(string) SCANDIRs(string) BOUNDARY(string) ROLLING SCANNER(string) TITLE(string) QUIET]

    if `"`python'"' == "" {
        if fileexists("/opt/homebrew/bin/python3") {
            local python "/opt/homebrew/bin/python3"
        }
        else if fileexists("/usr/local/bin/python3") {
            local python "/usr/local/bin/python3"
        }
        else if "`c(os)'" == "Windows" {
            local python "python"
        }
        else {
            local python "python3"
        }
    }
    if `"`period'"' == "" {
        if `"`start'`end'"' == "" {
            local period "last-week"
        }
        else {
            local period "range"
        }
    }
    if `"`output'"' == "" {
        local output "timesheet.xlsx"
    }
    if `"`boundary'"' == "" {
        local boundary "02:00"
    }
    if `"`scanner'"' == "" {
        local scanner "auto"
    }

    capture findfile timesheet_generator.py
    if _rc {
        di as error "timesheet_generator.py not found on the adopath; reinstall mytimesheet"
        exit 601
    }
    local script `"`r(fn)'"'

    * The shell does not expand ~ inside double quotes, and findfile returns
    * ~/... when PLUS is the default ~/Library/.../plus/ or ~/ado/plus/
    foreach opt in script python output {
        mata: st_local("tilde", strofreal(_mytimesheet_istilde(st_local("`opt'"))))
        if `tilde' {
            _mytimesheet_home
            mata: st_local("`opt'", st_local("home") + usubstr(st_local("`opt'"), 2, .))
        }
    }

    * Python's exit status does not come back through -shell-, so the
    * generator writes this marker only when it succeeds
    tempfile donefile
    capture erase `"`donefile'"'

    * Each argument is quoted in Mata (single quotes for sh/zsh, so nothing
    * inside is expanded; double quotes for cmd.exe)
    local iswin = ("`c(os)'" == "Windows")
    local cmd ""
    foreach opt in python script period output boundary scanner donefile start end scandirs title {
        if `"`macval(`opt')'"' != "" {
            mata: _mytimesheet_q("`opt'", `iswin')
        }
    }
    local cmd `"`macval(q_python)' `macval(q_script)' `macval(q_period)' --output `macval(q_output)' --boundary `macval(q_boundary)' --scanner `macval(q_scanner)' --done-file `macval(q_donefile)'"'
    if `"`start'"' != "" {
        local cmd `"`macval(cmd)' --start `macval(q_start)'"'
    }
    if `"`end'"' != "" {
        local cmd `"`macval(cmd)' --end `macval(q_end)'"'
    }
    if `"`scandirs'"' != "" {
        local cmd `"`macval(cmd)' --scan-dirs `macval(q_scandirs)'"'
    }
    if `"`macval(title)'"' != "" {
        local cmd `"`macval(cmd)' --title `macval(q_title)'"'
    }
    if "`rolling'" != "" {
        local cmd `"`macval(cmd)' --rolling"'
    }
    if "`quiet'" != "" {
        local cmd `"`macval(cmd)' --quiet"'
    }
    * cmd.exe strips the first and last quote of a line that starts with a
    * quote and holds more than two, so wrap the whole line in one more pair
    if `iswin' {
        local cmd `""`macval(cmd)'""'
    }

    di as text "Running mytimesheet Python generator..."
    di as text `"Python: `python'"'
    shell `macval(cmd)'
    capture confirm file `"`donefile'"'
    if _rc {
        di as error "the Python generator did not finish; no timesheet was written"
        di as error `"check the messages above and python() (now `python')"'
        exit 498
    }
    capture erase `"`donefile'"'
end

* The user's home folder, returned in the caller's local home
program define _mytimesheet_home
    local home : env HOME
    if "`c(os)'" == "Windows" {
        local up : env USERPROFILE
        local hd : env HOMEDRIVE
        local hp : env HOMEPATH
        if `"`up'"' != "" local home `"`up'"'
        else if `"`hd'`hp'"' != "" local home `"`hd'`hp'"'
    }
    if `"`home'"' == "" {
        di as error "cannot expand ~: HOME is not set"
        exit 601
    }
    c_local home `"`home'"'
end

mata:
// 1 when the path starts with ~ alone, ~/ or ~\, 0 otherwise. The path is
// read in Mata so that a $ in it stays as typed.
real scalar _mytimesheet_istilde(string scalar p)
{
    return(usubstr(p, 1, 1) == "~" &
           (ustrlen(p) == 1 | usubstr(p, 2, 1) == "/" | usubstr(p, 2, 1) == char(92)))
}

// Quote the caller's local called name for the shell and store it in the
// local q_name (q_ plus that name): single quotes for sh/zsh (with ' written as '\''), double
// quotes for cmd.exe (with " replaced by ').
void _mytimesheet_q(string scalar name, real scalar iswin)
{
    string scalar v, sq

    v = st_local(name)
    if (iswin) {
        v = char(34) + subinstr(v, char(34), char(39)) + char(34)
    }
    else {
        sq = char(39)
        v = sq + subinstr(v, sq, sq + char(92) + sq + sq) + sq
    }
    st_local("q_" + name, v)
}
end
