#!/bin/sh
# Claude Code's Stop hook. A turn does not end while an ao command saves a document this session opened, nor, once,
# while such a document's folder holds edits no save took (stop_hook_active then lets the next stop go). Exit 2 gives
# ao's words to Claude. The hook downloads nothing: where ao is not there yet, the turn ends.
input=$(cat)
case $input in *\"session_id\":*) session=${input#*\"session_id\":} ;; *) exit 0 ;; esac
session=${session#*\"}
session=${session%%\"*}
case $session in '' | *[!A-Za-z0-9_-]*) exit 0 ;; esac
only=
case $input in *'"stop_hook_active":true'* | *'"stop_hook_active": true'*) only=--saving ;; esac
cache=${XDG_CACHE_HOME:-${HOME:+$HOME/.cache}}
for d in "${AO_DATA:-}" "${CLAUDE_PLUGIN_DATA:-}" "${cache:+$cache/agentic-office}" "${TMPDIR:-/tmp}/agentic-office-$(id -u)"; do
  # A session's documents are listed, a path a line, each with its folder beside it while it is open (cli/src/sessions.ts).
  [ -n "$d" ] && [ -f "$d/sessions/$session.txt" ] || continue
  while IFS= read -r file; do
    [ -d "$file.ao" ] || continue
    out=$(AO_FETCH=no sh "${0%/*}/../skills/office/scripts/ao" pending --session "$session" $only 2> /dev/null)
    [ $? -eq 1 ] || exit 0
    printf '%s\n' "$out" >&2
    exit 2
  done < "$d/sessions/$session.txt"
done
exit 0
