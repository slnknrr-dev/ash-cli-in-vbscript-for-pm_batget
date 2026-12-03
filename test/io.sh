# redirections, here-documents, pipelines, external commands
tmp=io.tmp
echo first > $tmp
echo second >> $tmp
while read line; do echo "read: $line"; done < $tmp
cmd /c type $tmp | findstr second
echo "findstr status $?"
findstr nothing_here $tmp; echo "no match status $?"
cat_count=$(findstr /n "." $tmp | findstr /c:":")
echo "$cat_count"
printf '%s\n' one two three | while read w; do echo "got $w"; done
cat_here() { findstr "."; }
cat_here <<EOT
home ${HOME:+is set} $((2+3))
	tab kept
EOT
cat_here <<-'EOT'
	literal $HOME `x`
	EOT
echo to-stderr >&2 2>/dev/null
{ echo out; echo err >&2; } 2>&1 | findstr err
nosuchcommand_xyz 2>/dev/null; echo "not found $?"
cmd /c "exit 7"; echo "cmd exit $?"
! cmd /c "exit 0"; echo "negated $?"
true && echo and-ok || echo no
false || echo or-ok
v=$(cmd /c echo captured); echo "[$v]"
ls_out=$(for f in *.sh; do echo "$f"; done); echo $ls_out
cmd /c del $tmp
[ -f $tmp ] || echo removed
echo done > /dev/null; echo "dev null ok"
