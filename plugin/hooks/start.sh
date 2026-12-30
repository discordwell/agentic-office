#!/bin/sh
# Claude Code's hook at each request. What somebody changed in the documents since the last turn ended is printed, which
# Claude Code puts beside the request: else Claude goes by what it remembers and writes over it. And what was wrong in a
# document before the work is not told at its end, and only the document as it was shows that. So each document of the
# folder worked in, 100 at most, up to 10 MB each, is copied into ao's own folder, readable by this user alone, until the
# turn ends (stop.sh). Those of a turn that was broken off go at a later request. AO_COPIES=no makes none. The hook holds
# nothing back.
. "${0%/*}/documents.sh"
if [ -O "$left" ] && IFS= read -r in < "$left" && [ -d "$in" ]; then
  since=$({
    documents "$in" -size -102400 -cnewer "$left" | while IFS= read -r file; do
      # One that was only opened or saved as it was is no news.
      if grep -qxF -- "$(cksum "$file")" "$left"; then continue; fi
      if grep -qxF -- "$file" "$left"; then is='was changed'; else is='is new'; fi
      printf '"%s" %s\n' "${file#"$in"/}" "$is"
    done
    sed 1d "$left" | grep '^/' | while IFS= read -r file; do [ -e "$file" ] || printf '"%s" is gone\n' "${file#"$in"/}"; done
  } 2> /dev/null | head -n 20)
  [ -z "$since" ] || printf 'Since your last turn ended, and so not by you but most likely by the person:\n%s\nGo by the documents as they are now. A script that builds one anew takes such changes out.\n' "$since"
fi
# Of a turn that is broken off nothing is noted, so what it wrote is not taken for the person's.
rm -f "$left"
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
documents "$value" -size -20480 | head -n 100 | while IFS= read -r file; do
  mkdir -p "$copies/was${file%/*}" && cp "$file" "$copies/was$file"
done 2> /dev/null
echo > "$copies/at"
exit 0
