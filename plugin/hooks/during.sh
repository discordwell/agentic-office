#!/bin/sh
# Claude Code's hook before ($1) and after each command or edit of a turn. A document that changed while none of them ran
# was changed by the person, or a program of theirs. Where the work then writes a copy that it made earlier over the
# document, that is gone, and nothing would tell. So the document is kept as it was before such a change and after it, in
# the layout of since.sh, for the turn's end (cli/src/check/since-turn.ts). The hook prints nothing and holds nothing back.
# The session's id comes first; what a command printed may be long.
input=$(head -c 4096; cat > /dev/null)
. "${0%/*}/documents.sh"
umask 077
copies=
for d in "${AO_DATA:-}" "${cache:+$cache/agentic-office}" "${TMPDIR:-/tmp}/agentic-office-$(id -u)"; do
  if [ -n "$d" ] && [ -O "$d/copies/$session" ] && [ -e "$d/copies/$session/at" ] && [ ! -e "$d/copies/$session/busy" ]; then copies=$d/copies/$session; fi
done
[ -n "$copies" ] && [ -d "$copies/was" ] || exit 0
seen=$copies/seen
[ -e "$seen" ] || seen=$copies/at
echo > "$copies/seen.$$"
case $(uname) in Darwin) clone=-c ;; *) clone= ;; esac
(cd "$copies/was" && find . -type f | cut -c 2-) | tr '\n' '\0' | xargs -0 sh -c 'find "$@" -cnewer "$0"' "$seen" 2> /dev/null | while IFS= read -r file; do
  own=$copies/own$file
  last=$own
  [ -e "$last" ] || last=$copies/was$file
  ! cmp -s "$file" "$last" || continue
  if [ "$1" = before ]; then
    n=1
    # What the person changes once more, with nothing written by the work between, is one change.
    while [ -e "$copies/typed/$n" ] && ! cmp -s "$last" "$copies/typed/$n/b$file"; do n=$((n + 1)); done
    [ "$n" -le 9 ] || continue
    to=$copies/typed/$n
    mkdir -p "$to/a${file%/*}" "$to/b${file%/*}"
    [ -e "$to/a$file" ] || cp $clone "$last" "$to/a$file"
    # Its time tells whether a tool ran as it was written.
    cp -p $clone "$file" "$to/b$file" && printf '%s\n' "$file" > "$to/changed"
  fi
  mkdir -p "${own%/*}"
  cp $clone "$file" "$own" || rm -f "$own"
done 2> /dev/null
mv -f "$copies/seen.$$" "$copies/seen"
exit 0
