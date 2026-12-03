# ash

POSIX-подобная командная оболочка для Windows на VBScript, поставляется одним самораспаковывающимся batch-файлом.

| field | value |
|---|---|
| kind | cli |
| version | 0.1.1 |
| category | system |
| bin | `ash` |
| asset | `ash.bat` |
| license | MIT |

```bat
ash -c 'for f in *.txt; do echo "== $f"; findstr /n TODO "$f"; done'
ash build.sh release
ash
```

ash работает на любой Windows с Windows Script Host: ничего не нужно ставить, ни PowerShell, ни .NET. Сама оболочка — `src/ash.vbs`. CI упаковывает её [batpak][] в `ash.bat`, который при первом запуске распаковывает `ash.vbs` в `%LOCALAPPDATA%\batpak\ash\<версия>` и дальше запускает его через `cscript`.

Пакет [banix](https://github.com/slnknrr-dev/banix-system-in-batchfile-for-sysadmin) — Unix-подобного окружения для Windows на batch.

## Язык

- Грамматика: списки с `;` `&` `&&` `||`, конвейеры и `!`, `if`, `while`, `until`, `for`, `case`, `{ }`, `( )`, функции, комментарии, перенос строки.
- Подстановки: `$var`, `${var}` с `:-` `-` `:=` `=` `:?` `?` `:+` `+` `#` `##` `%` `%%` и `${#var}`, специальные параметры `$@ $* $# $? $$ $! $- $0 $1…`, `$(…)` и обратные кавычки, `$((…))` с операторами C, `~`, разбиение по `IFS`, шаблоны `* ? [...] [!...] [[:class:]]`.
- Перенаправления: `<` `>` `>>` `>|` `<>`, `n>&m`, `n>&-`, here-document `<<` и `<<-`, в кавычках и без. `/dev/null` — это `NUL`.
- Встроенные команды: `. : [ alias break cd command continue echo eval exec exit export false getopts hash help local printf pwd read readonly return set shift source test times trap true type umask unalias unset wait`.
- Опции: `-e -u -x -f`, в командной строке или через `set`. `trap … EXIT` выполняется при выходе.

## Windows

- Команда, которая не функция и не встроенная, ищется в `PATH` с `PATHEXT` и запускается через `cmd.exe`; `dir`, `copy`, `del` и другие команды `cmd.exe` работают, если в `PATH` нет программы с таким именем.
- Файл с окончанием `.sh` или начинающийся с `#!` запускается в новом ash.
- Переменные берутся из окружения; `Path` виден как `PATH`, `HOME` по умолчанию — `USERPROFILE`.
- Без аргументов ash интерактивен: печатает приглашение в stderr и отдаёт командам консоль. Чтобы подать команды через конвейер, используйте `ash -s`.

## Ограничения

- Звенья конвейера выполняются по очереди; вывод каждого держится в памяти, пока не запустится следующее.
- `&` выполняет команду на переднем плане. Есть только дескрипторы 0, 1 и 2. Управления заданиями нет, ловушки кроме `EXIT` запоминаются, но не срабатывают.
- В сценариях и в `-c` команда, читающая ввод без перенаправления, сразу получает конец файла.
- Текст читается и пишется в кодовой странице ANSI.
- `$( … )` не может содержать шаблон `case` с непарной `)`; там нужны обратные кавычки или функция.

## Установка

В banix: `batget install ash` — он берёт `ash.bat` из последнего релиза и сверяет с `SHA256SUMS`. Без banix: скачайте `ash.bat` из [последнего релиза](https://github.com/slnknrr-dev/ash-cli-in-vbscript-for-pm_batget/releases/latest) и положите в `PATH`.

## Состояние

Работает. Тесты из `test/` гоняются в CI на `src/ash.vbs` и на упакованном `ash.bat`.

## Лицензия

MIT, см. [LICENSE.md](LICENSE.md). English: [README.md](README.md).

[batpak]: https://github.com/slnknrr-dev/batpak-cli-in-batchfile-for-pm_batget
