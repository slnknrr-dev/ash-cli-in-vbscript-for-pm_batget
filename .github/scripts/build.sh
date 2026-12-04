#!/usr/bin/env bash
# Build of ash, run from the root of the checkout on a Windows runner (Git Bash).
# 1. check that README.md, README_RU.md, batpak.ini and src/ash.vbs name the same version
# 2. download batget, install batpak with it into a fresh banix root
# 3. batpak apply ash.bat batpak.ini, batpak verify
# 4. run test/<name>.sh with ash laid out as batget installs it (.babin\ash\ash.cmd and ash.vbs) and with ash.bat;
#    the output must equal test/<name>.out
# 5. on a push to main: release v<version> with ash.bat and SHA256SUMS if it does not exist yet
# Outside GitHub Actions it stops after step 4.
set -euo pipefail

PKG=$PWD
OWNER=slnknrr-dev
BANIX_TAG=${BANIX_TAG:-v0.1.0}
WORK=${RUNNER_TEMP:-${TMPDIR:-/tmp}}/ash
ROOT=$WORK/root
OUT=$WORK/out
rm -rf "$WORK"; mkdir -p "$ROOT" "$OUT"

fail() { echo "::error::$*"; exit 1; }
win() { cygpath -w "$1"; }
run() { cmd //d //c "$*" </dev/null; }

table() { tr -d '\r' < "$1" | awk '/^\| field \| value \|/ { t = 1 } t && /^\|/ { print; next } t { exit }'; }
field() {
  table "$2" | awk -F'|' -v k="$1" '{ gsub(/^ +| +$/, "", $2); if ($2 == k) { v = $3; gsub(/^ +| +$/, "", v); gsub(/`|\[\]|\[|\]/, "", v); print v; exit } }'
}

# --- 1. version ---
VERSION=$(field version README.md)
TAG=v$VERSION
echo "ash $VERSION"
[[ "$VERSION" =~ ^[0-9]+\.[0-9]+\.[0-9]+$ ]] || fail "version '$VERSION' in README.md is not major.minor.patch"
diff <(table README.md) <(table README_RU.md) || fail "the field table of README_RU.md differs from README.md"
grep -qx "Const ASH_VERSION = \"$VERSION\"" <(tr -d '\r' < src/ash.vbs) || fail "ASH_VERSION in src/ash.vbs is not $VERSION"
grep -qx "default=$TAG" <(tr -d '\r' < batpak.ini) || fail "batpak.ini: default is not $TAG"
grep -qx "\[ash.vbs@$TAG\]" <(tr -d '\r' < batpak.ini) || fail "batpak.ini: no section [ash.vbs@$TAG]"
[ "$(field bin README.md)" = ash ] || fail "bin must be ash"
[ "$(field src README.md)" = ash.vbs ] || fail "src must be ash.vbs"
[ -z "$(field asset README.md)" ] || fail "asset is gone: batget installs bin/ash.cmd and src/ash.vbs"
[ -f bin/ash.cmd ] || fail "bin/ash.cmd is missing"
for f in bin/ash.cmd; do perl -ne '$b = 1 unless /\r\n\z/; END { exit($b ? 1 : 0) }' "$f" || fail "$f has lines without CRLF"; done

# --- 2. batget, batpak ---
curl -fsSL --retry 5 --retry-all-errors --retry-delay 3 -o "$WORK/batget.bat" \
  "https://github.com/$OWNER/banix-system-in-batchfile-for-sysadmin/releases/download/$BANIX_TAG/batget.bat"
export BANIX_ROOT; BANIX_ROOT=$(win "$ROOT")
run "$(win "$WORK/batget.bat") -y -L en install batpak" || fail "batget could not install batpak"
BATPAK=$(win "$ROOT/.babin/batpak.bat")

# --- 3. pack ---
run "$BATPAK apply $(win "$OUT/ash.bat") $(win "$PKG/batpak.ini")" || fail "batpak apply failed"
run "$BATPAK verify $(win "$OUT/ash.bat")" || fail "batpak verify failed"
run "$BATPAK ls $(win "$OUT/ash.bat") -l"

# --- 4. tests ---
# test/<name>.sh runs from test/; its output (stdout and stderr) and a last line "[exit N]"
# must equal test/<name>.out, once with ash as batget installs it and once with the built ash.bat.
mkdir -p "$ROOT/.babin/ash"; cp bin/ash.cmd src/ash.vbs "$ROOT/.babin/ash/"
SCRIPT=$(win "$ROOT/.babin/ash/ash.cmd")
PACK=$(win "$OUT/ash.bat")
for t in $(git ls-files 'test/*.sh'); do
  name=$(basename "$t" .sh)
  [ -f "test/$name.out" ] || fail "test/$name.out is missing"
  for mode in installed pack; do
    if [ "$mode" = installed ]; then ASH=$SCRIPT; else ASH=$PACK; fi
    got="$WORK/test.$name.$mode.txt"
    rc=0
    run "cd /d $(win "$PKG/test") && $ASH $name.sh" > "$got" 2>&1 || rc=$?
    echo "[exit $rc]" >> "$got"
    if diff <(tr -d '\r' < "test/$name.out") <(tr -d '\r' < "$got"); then echo "test $name ($mode): ok"
    else fail "test $name ($mode) printed other lines than test/$name.out"; fi
  done
done

( cd "$PKG" && sha256sum bin/ash.cmd src/ash.vbs ) | sed 's/ \*/  /' > "$OUT/SHA256SUMS"
( cd "$OUT" && sha256sum ash.bat ) | sed 's/ \*/  /' >> "$OUT/SHA256SUMS"
cat "$OUT/SHA256SUMS"

# --- 5. release ---
[ "${GITHUB_ACTIONS:-}" = true ] || { echo "not on GitHub Actions: no release"; exit 0; }
[ "$GITHUB_EVENT_NAME" = push ] || [ "$GITHUB_EVENT_NAME" = workflow_dispatch ] || { echo "$GITHUB_EVENT_NAME: no release"; exit 0; }
[ "$GITHUB_REF" = refs/heads/main ] || { echo "$GITHUB_REF: no release"; exit 0; }
if gh release view "$TAG" --repo "$GITHUB_REPOSITORY" >/dev/null 2>&1; then echo "$TAG is released already"; exit 0; fi
NOTES="Install with \`batget install ash\`: batget takes bin/ash.cmd and src/ash.vbs at this tag. ash.bat is the whole shell in one file for use without banix: run it, and on first start it unpacks ash.vbs into %LOCALAPPDATA%\batpak\ash\$TAG. SHA256SUMS covers the sources and ash.bat."
gh release create "$TAG" --repo "$GITHUB_REPOSITORY" --target "$GITHUB_SHA" --title "$TAG" --notes "$NOTES" "$OUT/ash.bat" "$OUT/SHA256SUMS" || fail "release $TAG failed"
echo "released $TAG"
