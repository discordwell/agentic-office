#!/bin/sh
# Claude Code's Stop hook: a turn does not end while an ao command saves a document this session opened, saved or
# undid, nor, once, while such a document's folder holds edits no save took or the document has faults this session's
# saves left in it (stop_hook_active then lets the next stop go). Exit 2 gives ao's words to the model, which waits for
# the save, saves or mends. Another session's documents hold nothing. The hook never fetches ao (AO_FETCH=no): a session
# that never ran it has none kept, and when ao cannot run the turn ends as it would.
input=$(cat)
session=$(printf '%s' "$input" | sed -n 's/.*"session_id" *: *"\([^"]*\)".*/\1/p' | head -n 1)
[ -n "$session" ] || exit 0
# A session's documents are listed, a path a line, in one of ao's folders (cli/src/sessions.ts), each with its folder
# beside it while it is open: with none open, ao is not started.
cache=${XDG_CACHE_HOME:-${HOME:+$HOME/.cache}}
open=
for d in "${AO_DATA:-}" "${CLAUDE_PLUGIN_DATA:-}" "${cache:+$cache/agentic-office}" "${TMPDIR:-/tmp}/agentic-office-$(id -u)"; do
  [ -n "$d" ] && [ -f "$d/sessions/$session.txt" ] || continue
  while IFS= read -r file; do
    if [ -d "$file.ao" ]; then open=yes; fi
  done < "$d/sessions/$session.txt"
done
[ -n "$open" ] || exit 0
only=
case $input in *'"stop_hook_active":true'* | *'"stop_hook_active": true'*) only=--saving ;; esac
out=$(AO_FETCH=no sh "$(dirname "$0")/../skills/office/scripts/ao" pending --session "$session" $only 2> /dev/null)
[ $? -eq 1 ] || exit 0
printf '%s\n' "$out" >&2
exit 2
