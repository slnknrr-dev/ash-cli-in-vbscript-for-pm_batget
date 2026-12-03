# exit statuses and errors
eval 'if then' 2>/dev/null; echo "syntax $?"
( set -e; echo before; false; echo after ); echo "set -e $?"
( set -u; echo "$undefined_var" ) 2>/dev/null; echo "set -u $?"
( echo ${missing?gone} ) 2>/dev/null; echo "? $?"
( exit 300 ); echo "exit 300 -> $?"
f() { return 5; }; f; echo "return $?"
[ 1 -eq x ] 2>/dev/null; echo "test error $?"
shift 9 2>/dev/null; echo "shift $?"
cd /no/such/dir 2>/dev/null; echo "cd $?"
trap 'echo trap ran' EXIT
echo last
exit 6
