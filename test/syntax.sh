# quoting, parameters, expansion
x=5 y='a b'
echo "x is $x" '$x' \$x "${y}" ${y}
set -- "one two" three
echo "$#" "$1" "$2"
for a in "$@"; do echo "[$a]"; done
for a in $@; do echo "<$a>"; done
echo "star: $*"
v=/a/b/c.tar.gz
echo ${v##*/} ${v%.*} ${v%%.*} ${v#/} ${#v}
echo ${unset_v:-dflt} ${unset_v-dflt2} ${v:+alt} "${empty_v:=filled}" $empty_v
echo $((2+3*4)) $(( (2+3)*4 )) $((17/5)) $((17%5)) $((-7/2)) $((1<<4)) $((5>3 && 2>9)) $((0x1f)) $((010))
n=10; : $((n+=5)); echo "n=$n"
echo "$(echo nested $(echo deep))" `echo backticks`
printf '%5s|%-5s|%05d|%x|%X|%o|%.2f|%c|%%\n' ab cd 42 255 255 8 3.14159 xyz
printf '%s-' a b c; echo
echo -e 'tab\there' "nl\n"; echo -n no-newline; echo
echo ~ | findstr /r "." >NUL && echo tilde-ok
# control flow
case "Hello.txt" in *.vbs) echo vbs;; [hH]ell?.txt) echo txt;; *) echo other;; esac
case x in (a|b) echo ab;; (x|y) echo xy;; esac
i=0; while [ $i -lt 3 ]; do i=$((i+1)); echo "while $i"; done
until [ $i -eq 0 ]; do i=$((i-1)); done; echo "until $i"
for i in 1 2 3; do for j in a b c; do [ $j = b ] && continue 2; [ $i = 3 ] && break 2; echo "$i$j"; done; done
if [ -z "" ]; then echo if1; elif false; then echo no; else echo no; fi
if false; then echo no; elif [ a = a ]; then echo elif; fi
# functions, locals, subshells
fact() { if [ "$1" -le 1 ]; then echo 1; else echo $(( $1 * $(fact $(($1 - 1))) )); fi; }
echo "fact 6 = $(fact 6)"
g() { local x=inner; echo "g $x $#"; return 3; }
g a b; echo "status $? x=$x"
(x=sub; echo "in $x"; exit 4); echo "after $? x=$x"
{ echo brace1; echo brace2; } | findstr brace2
alias hi='echo alias says'
hi there
eval 'echo eval $((6*7))'
readonly R=1
R=2 2>/dev/null; echo "R=$R"
unset y; echo "y=[${y-unset}]"
while getopts "ab:c" o -a -b val -c rest; do echo "opt $o ${OPTARG-}"; done; echo "OPTIND=$OPTIND"
IFS=:; read p q r <<END
1:2:3:4
END
echo "$p|$q|$r"
