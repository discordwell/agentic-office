#!/bin/sh
# Claude Code's Stop hook. A turn does not end while an ao command saves a document this session opened, nor, once,
# while such a document's folder holds edits no save took, or a document that was written since the request shows
# something wrong that it did not show before (stop_hook_active then lets the next stop go). Exit 2 gives ao's words to
# Claude. The hook downloads nothing: where ao is not there yet, the turn ends.
. "${0%/*}/documents.sh"
ao() { AO_FETCH=no sh "${0%/*}/../skills/office/scripts/ao" "$@" < /dev/null 2> /dev/null; }
only=
case $input in *'"stop_hook_active":true'* | *'"stop_hook_active": true'*) only=--saving ;; esac
unsaved=
wrong=
for d in "${AO_DATA:-}" "${CLAUDE_PLUGIN_DATA:-}" "${cache:+$cache/agentic-office}" "${TMPDIR:-/tmp}/agentic-office-$(id -u)"; do
  # A session's documents are listed, a path a line, each with its folder beside it while it is open (cli/src/sessions.ts).
  [ -n "$d" ] && [ -f "$d/sessions/$session.txt" ] || continue
  while IFS= read -r file; do
    [ -d "$file.ao" ] || continue
    unsaved=$(ao pending --session "$session" $only)
    [ $? -eq 1 ] || unsaved=
    break 2
  done < "$d/sessions/$session.txt"
done

if [ -z "$only" ] && [ -O "$copies" ] && [ -e "$copies/at" ] && IFS= read -r in < "$copies/in"; then
  wrong=$(documents "$in" -size -20480 -cnewer "$copies/at" | head -n 20 | while IFS= read -r file; do
    # Of one whose folder is open, ao's own saves have told.
    if cmp -s "$file" "$copies/was$file" || [ -d "$file.ao" ]; then continue; fi
    set -- check "$file"
    if [ -e "$copies/was$file" ]; then set -- "$@" --against "$copies/was$file"; else
      # A new one may be made from any that was there.
      while IFS= read -r was; do set -- "$@" --against "$was"; done << EOF
$(find "$copies/was" -type f -iname "*.${file##*.}" 2> /dev/null | head -n 8)
EOF
    fi
    said=$(ao "$@")
    [ $? -ne 1 ] || printf '%s:\n%s\n' "$file" "$said"
  done)
  [ -z "$wrong" ] || wrong="$wrong
Mend what is not meant to be so, or say in your reply that it stays."
fi
if [ -z "$unsaved$wrong" ]; then
  # What stands there now is noted, so that the next request is told what somebody changed since (start.sh).
  field cwd
  in=$value
  [ ! -O "$copies/in" ] || IFS= read -r in < "$copies/in"
  if [ -d "$in" ] && (umask 077 && mkdir -p "$own/left") 2> /dev/null && [ -O "$own/left" ]; then
    find "$own/left" -type f -mtime +30 -exec rm -f {} + 2> /dev/null
    all=$(documents "$in" -size -102400)
    { printf '%s\n' "$in" "$all" && printf '%s\n' "$all" | head -n 300 | tr '\n' '\0' | xargs -0 cksum; } > "$left" 2> /dev/null
  fi
  # The copies go with the turn.
  rm -rf "$copies"
  exit 0
fi
[ -z "$unsaved" ] || printf '%s\n' "$unsaved" >&2
[ -z "$wrong" ] || printf '%s\n' "$wrong" >&2
exit 2
