#!/bin/sh
# Claude Code's Stop hook. A turn does not end while an ao command saves a document this session opened, nor, once, while
# such a document's folder holds edits no save took, or while ao check finds something in a document that the request
# changed or made, held against the copy start.sh keeps of it (stop_hook_active then lets the next stop go). Exit 2
# gives ao's words to Claude, which mends what is wrong or leaves what was meant. The hook downloads nothing: where ao
# is not there yet, or ends with no answer, Claude is asked to run the check itself, once.
. "${0%/*}/documents.sh"
active=
case $input in *'"stop_hook_active":true'* | *'"stop_hook_active": true'*) active=yes ;; esac
open=
copies=
for d in "${AO_DATA:-}" "${CLAUDE_PLUGIN_DATA:-}" "${cache:+$cache/agentic-office}" "${TMPDIR:-/tmp}/agentic-office-$(id -u)"; do
  [ -n "$d" ] || continue
  # A session's documents are listed, a path a line, each with its folder beside it while it is open (cli/src/sessions.ts).
  if [ -f "$d/sessions/$session.txt" ]; then
    while IFS= read -r file; do
      if [ -d "$file.ao" ]; then open=yes; fi
    done < "$d/sessions/$session.txt"
  fi
  if [ -O "$d/copies/$session" ] && [ -e "$d/copies/$session/at" ] && [ ! -e "$d/copies/$session/busy" ]; then copies=$d/copies/$session; fi
done
changed=
if [ -n "$copies" ] && [ -z "$active" ]; then
  changed=$(documents -cnewer "$copies/at" | sort -u | head -n 50 | while IFS= read -r file; do
    cmp -s "$file" "$copies/was$file" || printf '%s\n' "$file"
  done)
  printf '%s\n' "$changed" > "$copies/changed"
fi
[ -z "$copies" ] || echo > "$copies/looked"
# The turn ends.
over() {
  [ -z "$copies" ] || undrawn "$copies"
  exit 0
}
[ -n "$open$changed" ] || over
only=--check
[ -z "$active" ] || only=--saving
out=$(printf '%s' "$input" | AO_FETCH=no sh "${0%/*}/../skills/office/scripts/ao" pending --session "$session" $only 2> /dev/null)
case $? in
  0) over ;;
  1) ;;
  # ao is not there yet, or came to no answer.
  *)
    [ -n "$changed" ] || over
    out="Nothing has checked the documents this request changed. Run each of these:
$(printf '%s\n' "$changed" | head -n 4 | while IFS= read -r file; do
      if [ -e "$copies/was$file" ]; then printf 'ao check "%s" --against "%s"\n' "$file" "$copies/was$file"; else printf 'ao check "%s"\n' "$file"; fi
    done)
Mend what is wrong, and leave what was meant or what somebody else changed: you decide. The person sees only your next answer, not this and not your last one: give that last answer again, whole and in its order, changed only where the files now differ from it, with no word of this check or of what you mended since. What you leave, tell them there as a fact about the file." ;;
esac
printf '%s\n' "$out" >&2
exit 2
