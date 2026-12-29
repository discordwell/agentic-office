#!/bin/sh
# Claude Code's hook at each request. What was wrong in a document before the work is not told at its end, and only the
# document as it was shows that. So each document of the folder worked in, 100 at most, is copied into ao's own folder,
# readable by this user alone, until the turn ends (stop.sh). Those of a turn that was broken off go at a later request.
# AO_COPIES=no makes none. The hook prints nothing and holds nothing back.
. "${0%/*}/documents.sh"
[ "${AO_COPIES:-}" != no ] || exit 0
umask 077
field cwd
[ -d "$value" ] && mkdir -p "$own/copies" 2> /dev/null && [ -O "$own/copies" ] || exit 0
find "$own/copies" -mindepth 1 -maxdepth 1 -mtime +0 -exec rm -rf {} + 2> /dev/null
# A request that comes while the turn runs, or after one broken off, finds them made.
[ ! -e "$copies/at" ] || exit 0
rm -rf "$copies"
mkdir "$copies" || exit 0
printf '%s\n' "$value" > "$copies/in"
documents "$value" | head -n 100 | while IFS= read -r file; do
  mkdir -p "$copies/was${file%/*}" && cp "$file" "$copies/was$file"
done 2> /dev/null
echo > "$copies/at"
exit 0
