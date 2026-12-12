#!/bin/sh
# Claude Code's Stop hook: a turn does not end while an ao command saves a document under the session's folder, nor,
# once, while a document's folder there holds edits no save took (stop_hook_active then lets the next stop go). Exit 2
# gives ao's words to the model, which waits for the save or saves. When ao cannot run, the turn ends as it would.
input=$(cat)
dir=$(printf '%s' "$input" | sed -n 's/.*"cwd" *: *"\([^"]*\)".*/\1/p' | head -n 1)
only=
case $input in *'"stop_hook_active":true'* | *'"stop_hook_active": true'*) only=--saving ;; esac
out=$(sh "$(dirname "$0")/../skills/office/scripts/ao" pending "${dir:-.}" $only 2> /dev/null)
[ $? -eq 1 ] || exit 0
printf '%s\n' "$out" >&2
exit 2
