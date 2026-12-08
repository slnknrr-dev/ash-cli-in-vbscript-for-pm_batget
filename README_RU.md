# ash

POSIX-подобная командная оболочка для Windows на VBScript, поставляется одним самораспаковывающимся batch-файлом.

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

![ash в cmd.exe: цикл for с арифметикой, подстановки параметров, команда Windows внутри $( ) и сценарий с функциями, case, read и here-document](demo/ash.svg)

<sub>Настоящий вывод. CI ставит релиз через batget, выполняет [demo/ash.txt](demo/ash.txt) и рисует то, что напечатала консоль; строка, которая не сработала, останавливает сборку.</sub>

ash работает на любой Windows с Windows Script Host: ничего не нужно ставить, ни PowerShell, ни .NET. Сама оболочка — `src/ash.vbs`. batget ставит её как есть: `bin/ash.cmd` запускает лежащий рядом `ash.vbs` через `cscript`. CI ещё упаковывает её [batpak][] в `ash.bat`, который при первом запуске распаковывает `ash.vbs` в `%LOCALAPPDATA%\batpak\ash\<версия>` и дальше запускает его через `cscript`.

Пакет [banix](https://github.com/slnknrr-dev/banix-system-in-batchfile-for-sysadmin) — Unix-подобного окружения для Windows на batch.

## Кому это нужно

- **Тем, кто пишет на `sh`, а работать приходится в Windows.** `for`, `case`, `$(...)`, `${var%.log}`, `set -e`, `getopts` и функции, а между ними — команды Windows.
- **На машинах, куда нельзя принести программу.** ash — сценарий для `cscript`, который входит в Windows: ни установщика, ни своего `.exe`.
- **На старых и урезанных Windows**, где не поставить Git for Windows, MSYS2 или WSL.
- **Для сценариев, которые должны работать и в Linux, и в Windows.** Держитесь POSIX `sh` — и один сценарий пойдёт и в `dash`, и в ash.

## Рецепты

В командной строке берите сценарий в двойные кавычки, а внутри используйте одинарные: командную строку делят `cmd.exe` и C runtime, и ни тот, ни другой одинарных кавычек не знает.

В каких журналах есть ошибки:

```bat
ash -c "for f in *.log; do findstr /c:ERROR $f >NUL && echo $f has errors; done"
```

Дождаться ответа хоста, не больше пяти попыток (`retry.sh`):

```sh
n=0
until ping -n 1 -w 500 db01 >NUL; do
  n=$((n + 1)); [ $n -lt 5 ] || { echo "no answer" >&2; exit 1; }
  ping -n 3 127.0.0.1 >NUL
done
echo "host is up"
```

Скопировать сборку `robocopy`, который выходит с кодом 1, когда скопировал файлы, и с 8 и больше при ошибке (`deploy.sh`):

```sh
set -e
src=${1:?usage: deploy.sh SRC DEST}
dest=${2:?usage: deploy.sh SRC DEST}
rc=0; robocopy "$src" "$dest" /mir /njh /njs /ndl /nfl >NUL || rc=$?
[ $rc -lt 8 ] || { echo "robocopy failed with $rc" >&2; exit 1; }
echo "deployed $src to $dest (robocopy $rc)"
```

Опции по-POSIX (`opts.sh -v -o out.txt C:/logs`):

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

Запуск сценария: `ash deploy.sh build \\server\share\app`. Файл `.sh`, который запускает ash, выполняется в новом ash, так что сценарии вызывают друг друга как в Linux.

## Почему не что-то другое

| | ash | batch `cmd.exe` | PowerShell | busybox-w32, Git Bash | WSL |
|---|---|---|---|---|---|
| синтаксис POSIX `sh` | да | нет | нет | да | да |
| своя программа, которую надо принести | нет, сценарий для `cscript` | нет | нет | да | да, и права администратора |
| работает там, где разрешены только встроенные программы | да | да | если разрешён | нет | нет |
| скорость | медленно | быстро | средне | быстро | быстро |
| звенья конвейера работают одновременно | нет | да | да | да | да |

Где разрешены busybox-w32, Git Bash или WSL, они быстрее и полнее. ash — для машин, где их нет.

## Язык

[Командный язык оболочки POSIX][posix] (справка по близкому родственнику: [sh(1) на OpenNet][sh], [dash(1)][dash]).

- Грамматика: списки с `;` `&` `&&` `||`, конвейеры и `!`, `if`, `while`, `until`, `for`, `case`, `{ }`, `( )`, функции, комментарии, перенос строки.
- Подстановки: `$var`, `${var}` с `:-` `-` `:=` `=` `:?` `?` `:+` `+` `#` `##` `%` `%%` и `${#var}`, специальные параметры `$@ $* $# $? $$ $! $- $0 $1…`, `$(…)` и обратные кавычки, `$((…))` с операторами C, `~`, разбиение по `IFS`, шаблоны `* ? [...] [!...] [[:class:]]`.
- Перенаправления: `<` `>` `>>` `>|` `<>`, `n>&m`, `n>&-`, here-document `<<` и `<<-`, в кавычках и без. `/dev/null` — это `NUL`.
- Встроенные команды: `. : [ alias break cd command continue echo eval exec exit export false getopts hash help local printf pwd read readonly return set shift source test times trap true type umask unalias unset wait`.
- Опции: `-e -u -x -f`, в командной строке или через `set`. `trap … EXIT` выполняется при выходе.

## Windows

- Команда, которая не функция и не встроенная, ищется в `PATH` с `PATHEXT` и запускается через `cmd.exe`; `dir`, `copy`, `del` и другие команды `cmd.exe` работают, если в `PATH` нет программы с таким именем.
- Файл с окончанием `.sh` или начинающийся с `#!` запускается в новом ash. Как в POSIX, сценарий из текущей папки запускается как `./name.sh`.
- Переменные берутся из окружения; `Path` виден как `PATH`, `HOME` по умолчанию — `USERPROFILE`.
- Без аргументов ash интерактивен: печатает приглашение в stderr и отдаёт командам консоль. Чтобы подать команды через конвейер, используйте `ash -s`.
- Аргументы ash делятся по правилам C runtime: двойные кавычки группируют, одинарные — нет.

## Ограничения

- Звенья конвейера выполняются по очереди; вывод каждого держится в памяти, пока не запустится следующее.
- `&` выполняет команду на переднем плане. Есть только дескрипторы 0, 1 и 2. Управления заданиями нет, ловушки кроме `EXIT` запоминаются, но не срабатывают.
- В сценариях и в `-c` команда, читающая ввод без перенаправления, сразу получает конец файла.
- Текст читается и пишется в кодовой странице ANSI.
- `$( … )` не может содержать шаблон `case` с непарной `)`; там нужны обратные кавычки или функция.

## Установка

```bat
batget install ash
```

batget берёт `bin/ash.cmd` и `src/ash.vbs` на теге последнего релиза. Без banix: скачайте `ash.bat` из [последнего релиза](https://github.com/slnknrr-dev/ash-cli-in-vbscript-for-pm_batget/releases/latest) и положите в `PATH`.

## Состояние

Работает. Тесты из `test/` гоняются в CI на `ash`, разложенном так, как его ставит batget, и на упакованном `ash.bat`; демо — на релизе.

## Лицензия

MIT, см. [LICENSE.md](LICENSE.md). English: [README.md](README.md).

[batpak]: https://github.com/slnknrr-dev/batpak-cli-in-batchfile-for-pm_batget
[posix]: https://pubs.opengroup.org/onlinepubs/9799919799/utilities/V3_chap02.html
[sh]: https://www.opennet.ru/man.shtml?topic=sh&category=1
[dash]: https://man7.org/linux/man-pages/man1/dash.1.html
