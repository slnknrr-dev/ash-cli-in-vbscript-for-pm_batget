# ash

A POSIX-style command shell for Windows, written in VBScript and shipped as one self-extracting batch file.

[![release](https://img.shields.io/github/v/release/slnknrr-dev/ash-cli-in-vbscript-for-pm_batget?label=release&color=008b8b)](https://github.com/slnknrr-dev/ash-cli-in-vbscript-for-pm_batget/releases/latest)
[![CI](https://github.com/slnknrr-dev/ash-cli-in-vbscript-for-pm_batget/actions/workflows/release.yml/badge.svg)](https://github.com/slnknrr-dev/ash-cli-in-vbscript-for-pm_batget/actions/workflows/release.yml)
[![banix](https://img.shields.io/badge/part_of-banix-30d5c8)](https://github.com/slnknrr-dev/banix-system-in-batchfile-for-sysadmin)
[![license](https://img.shields.io/badge/license-MIT-008b8b)](LICENSE.md)

| field | value |
|---|---|
| kind | cli |
| version | 0.2.0 |
| category | system |
| bin | `ash` |
| src | `ash.vbs` |
| license | MIT |

![ash in cmd.exe: a for loop with arithmetic, parameter expansion, a Windows command inside $( ), and a script with functions, case, read and a here-document](demo/ash.svg)

<sub>Real output. CI installs the release with batget, runs [demo/ash.txt](demo/ash.txt) and draws what the console printed; a line that fails stops the build.</sub>

ash runs on any Windows with Windows Script Host: nothing to install, no PowerShell, no .NET. `src/ash.vbs` is the shell. batget installs it as it is: `bin/ash.cmd` runs `ash.vbs` beside it with `cscript`. CI also packs it with [batpak][] into `ash.bat`, which on first start unpacks `ash.vbs` into `%LOCALAPPDATA%\batpak\ash\<version>` and from then on runs it with `cscript`.

A package of [banix](https://github.com/slnknrr-dev/banix-system-in-batchfile-for-sysadmin), a Unix-like userland for Windows written in batch.

## Who it is for

- **People who write `sh` and have to work on Windows.** `for`, `case`, `$(...)`, `${var%.log}`, `set -e`, `getopts` and functions, with Windows commands in between.
- **Machines where you cannot bring a program.** ash is a script run by `cscript`, which is part of Windows: no installer, no `.exe` of its own.
- **Old and minimal Windows**, where Git for Windows, MSYS2 or WSL cannot be installed.
- **Scripts that should run on Linux and on Windows.** Keep to POSIX `sh` and the same script runs under `dash` and under ash.

## Recipes

On the command line, quote the script with double quotes and use single quotes inside it: `cmd.exe` and the C runtime split the command line, and neither knows single quotes.

Which logs have errors:

```bat
ash -c "for f in *.log; do findstr /c:ERROR $f >NUL && echo $f has errors; done"
```

Wait until a host answers, at most five tries (`retry.sh`):

```sh
n=0
until ping -n 1 -w 500 db01 >NUL; do
  n=$((n + 1)); [ $n -lt 5 ] || { echo "no answer" >&2; exit 1; }
  ping -n 3 127.0.0.1 >NUL
done
echo "host is up"
```

Copy a build with `robocopy`, which exits with 1 when it copied files and with 8 or more when it failed (`deploy.sh`):

```sh
set -e
src=${1:?usage: deploy.sh SRC DEST}
dest=${2:?usage: deploy.sh SRC DEST}
rc=0; robocopy "$src" "$dest" /mir /njh /njs /ndl /nfl >NUL || rc=$?
[ $rc -lt 8 ] || { echo "robocopy failed with $rc" >&2; exit 1; }
echo "deployed $src to $dest (robocopy $rc)"
```

Options the POSIX way (`opts.sh -v -o out.txt C:/logs`):

```sh
verbose=0 out=report.txt
while getopts vo: opt; do
  case $opt in
    v) verbose=1 ;;
    o) out=$OPTARG ;;
    *) echo "usage: $0 [-v] [-o FILE] DIR" >&2; exit 2 ;;
  esac
done
shift $((OPTIND - 1))
```

Run a script: `ash deploy.sh build \\server\share\app`. A file ending in `.sh` that ash starts runs in a new ash, so scripts call each other as on Linux.

## Why not something else

| | ash | `cmd.exe` batch | PowerShell | busybox-w32, Git Bash | WSL |
|---|---|---|---|---|---|
| POSIX `sh` syntax | yes | no | no | yes | yes |
| a program of its own to bring | no, a script for `cscript` | no | no | yes | yes, and admin rights |
| works where only built-in programs may run | yes | yes | when allowed | no | no |
| speed | slow | fast | middle | fast | fast |
| pipelines run at the same time | no | yes | yes | yes | yes |

Where busybox-w32, Git Bash or WSL are allowed, they are faster and more complete. ash is for the machines where they are not.

## Language

The [shell command language of POSIX][posix] (manual of a close relative: [dash(1)][dash]).

- Grammar: lists with `;` `&` `&&` `||`, pipelines and `!`, `if`, `while`, `until`, `for`, `case`, `{ }`, `( )`, functions, comments, line continuation.
- Expansion: `$var`, `${var}` with `:-` `-` `:=` `=` `:?` `?` `:+` `+` `#` `##` `%` `%%` and `${#var}`, the special parameters `$@ $* $# $? $$ $! $- $0 $1…`, `$(…)` and backquotes, `$((…))` with the C operators, `~`, field splitting by `IFS`, globbing with `* ? [...] [!...] [[:class:]]`.
- Redirection: `<` `>` `>>` `>|` `<>`, `n>&m`, `n>&-`, here-documents `<<` and `<<-`, quoted or not. `/dev/null` is `NUL`.
- Builtins: `. : [ alias break cd command continue echo eval exec exit export false getopts hash help local printf pwd read readonly return set shift source test times trap true type umask unalias unset wait`.
- Options: `-e -u -x -f`, on the command line or with `set`. `trap … EXIT` runs when the shell exits.

## Windows

- A command that is not a function or a builtin is looked up in `PATH` with `PATHEXT` and run through `cmd.exe`; `dir`, `copy`, `del` and the other `cmd.exe` commands work when `PATH` has no program of that name.
- A file ending in `.sh`, or starting with `#!`, runs in a new ash. As in POSIX, a script in the current folder is started as `./name.sh`.
- Variables come from the environment; `Path` is seen as `PATH`, and `HOME` defaults to `USERPROFILE`.
- With no arguments ash is interactive: it prompts on stderr and gives commands the console. To pipe commands in, use `ash -s`.
- The arguments of ash are split by the rules of the C runtime: double quotes group, single quotes do not.

## Limitations

- Stages of a pipeline run one after another; the output of each is kept in memory until the next one starts.
- `&` runs the command in the foreground. Only descriptors 0, 1 and 2 exist. There is no job control, and traps other than `EXIT` are stored but never run.
- In scripts and `-c`, a command that reads its input and has none redirected gets end of file.
- Text is read and written in the ANSI code page.
- `$( … )` cannot hold a `case` pattern with an unbalanced `)`; use backquotes or a function there.

## Install

```bat
batget install ash
```

batget takes `bin/ash.cmd` and `src/ash.vbs` at the tag of the latest release. Without banix: download `ash.bat` from the [latest release](https://github.com/slnknrr-dev/ash-cli-in-vbscript-for-pm_batget/releases/latest) and put it on `PATH`.

## Status

Works. Tests in `test/` run in CI against `ash` laid out as batget installs it and against the packed `ash.bat`; the demo runs against the release.

## License

MIT, see [LICENSE.md](LICENSE.md). По-русски: [README_RU.md](README_RU.md).

[batpak]: https://github.com/slnknrr-dev/batpak-cli-in-batchfile-for-pm_batget
[posix]: https://pubs.opengroup.org/onlinepubs/9799919799/utilities/V3_chap02.html
[dash]: https://man7.org/linux/man-pages/man1/dash.1.html
