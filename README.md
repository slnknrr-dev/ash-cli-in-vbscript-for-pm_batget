# ash

A POSIX-style command shell for Windows, written in VBScript and shipped as one self-extracting batch file.

| field | value |
|---|---|
| kind | cli |
| version | 0.2.0 |
| category | system |
| bin | `ash` |
| src | `ash.vbs` |
| license | MIT |

```bat
ash -c 'for f in *.txt; do echo "== $f"; findstr /n TODO "$f"; done'
ash build.sh release
ash
```

ash runs on any Windows with Windows Script Host: nothing to install, no PowerShell, no .NET. `src/ash.vbs` is the shell. batget installs it as it is: `bin/ash.cmd` runs `ash.vbs` beside it with `cscript`. CI also packs it with [batpak][] into `ash.bat`, which on first start unpacks `ash.vbs` into `%LOCALAPPDATA%\batpak\ash\<version>` and from then on runs it with `cscript`.

A package of [banix](https://github.com/slnknrr-dev/banix-system-in-batchfile-for-sysadmin), a Unix-like userland for Windows written in batch.

## Language

- Grammar: lists with `;` `&` `&&` `||`, pipelines and `!`, `if`, `while`, `until`, `for`, `case`, `{ }`, `( )`, functions, comments, line continuation.
- Expansion: `$var`, `${var}` with `:-` `-` `:=` `=` `:?` `?` `:+` `+` `#` `##` `%` `%%` and `${#var}`, the special parameters `$@ $* $# $? $$ $! $- $0 $1…`, `$(…)` and backquotes, `$((…))` with the C operators, `~`, field splitting by `IFS`, globbing with `* ? [...] [!...] [[:class:]]`.
- Redirection: `<` `>` `>>` `>|` `<>`, `n>&m`, `n>&-`, here-documents `<<` and `<<-`, quoted or not. `/dev/null` is `NUL`.
- Builtins: `. : [ alias break cd command continue echo eval exec exit export false getopts hash help local printf pwd read readonly return set shift source test times trap true type umask unalias unset wait`.
- Options: `-e -u -x -f`, on the command line or with `set`. `trap … EXIT` runs when the shell exits.

## Windows

- A command that is not a function or a builtin is looked up in `PATH` with `PATHEXT` and run through `cmd.exe`; `dir`, `copy`, `del` and the other `cmd.exe` commands work when `PATH` has no program of that name.
- A file ending in `.sh`, or starting with `#!`, runs in a new ash.
- Variables come from the environment; `Path` is seen as `PATH`, and `HOME` defaults to `USERPROFILE`.
- With no arguments ash is interactive: it prompts on stderr and gives commands the console. To pipe commands in, use `ash -s`.

## Limitations

- Stages of a pipeline run one after another; the output of each is kept in memory until the next one starts.
- `&` runs the command in the foreground. Only descriptors 0, 1 and 2 exist. There is no job control, and traps other than `EXIT` are stored but never run.
- In scripts and `-c`, a command that reads its input and has none redirected gets end of file.
- Text is read and written in the ANSI code page.
- `$( … )` cannot hold a `case` pattern with an unbalanced `)`; use backquotes or a function there.

## Install

In banix: `batget install ash`, which takes `bin/ash.cmd` and `src/ash.vbs` at the tag of the latest release. Without banix: download `ash.bat` from the [latest release](https://github.com/slnknrr-dev/ash-cli-in-vbscript-for-pm_batget/releases/latest) and put it on `PATH`.

## Status

Works. Tests in `test/` run in CI against `ash` laid out as batget installs it and against the packed `ash.bat`.

## License

MIT, see [LICENSE.md](LICENSE.md). По-русски: [README_RU.md](README_RU.md).

[batpak]: https://github.com/slnknrr-dev/batpak-cli-in-batchfile-for-pm_batget
