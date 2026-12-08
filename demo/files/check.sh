#!/bin/sh
# check.sh: look at an ini file before a deploy
usage() { echo "usage: check.sh FILE" >&2; exit 2; }
[ $# -eq 1 ] || usage
n=0 warn=0
while IFS='=' read -r key value; do
  key=${key% } value=${value# }
  case $key in
    '['*|'') continue ;;
    debug) [ "$value" = false ] || { echo "warning: debug is $value"; warn=$((warn + 1)); } ;;
    port) [ "$value" -ge 1024 ] || { echo "warning: port $value is privileged"; warn=$((warn + 1)); } ;;
  esac
  n=$((n + 1))
done < "$1"
while read -r line; do echo "  $line"; done <<EOF
file:     ${1##*/}
settings: $n
warnings: $warn
EOF
[ "$warn" -eq 0 ]
