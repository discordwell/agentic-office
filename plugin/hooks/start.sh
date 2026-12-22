#!/bin/sh
# Claude Code's hook at each request and at the session's end. What a change took from a document shows only beside the
# document as it was. So before Claude works on a request, each Word file, workbook, deck and PDF of the folder it works
# in, or that the request names by its path, is copied into ao's own folder, readable by the person alone, and stop.sh
# has ao look at those that changed. What the person changed after the last turn came to its end is printed, which
# Claude Code puts beside the request. The copies of a session that ended or crashed go at the next request of any other;
# where its last turn came to its end they stay three days, those of ten such sessions, as it may be taken up again. None
# is over 50 MB, no more than 100 are kept a session, 10 of them over 5 MB, and AO_COPIES=no keeps none. The hook
# downloads nothing and holds nothing back.
. "${0%/*}/documents.sh"
umask 077
field hook_event_name
event=$value
copies=
# Whether Claude's process of the session's folder $1 still runs.
runs() {
  pid=
  read -r pid 2> /dev/null < "$1/pid"
  kill -0 "${pid:-none}" 2> /dev/null
}
for d in "${AO_DATA:-}" "${cache:+$cache/agentic-office}" "${TMPDIR:-/tmp}/agentic-office-$(id -u)"; do
  [ -n "$d" ] || continue
  older=$(ls -t "$d"/copies/*/ended 2> /dev/null | tail -n +11)
  for one in "$d"/copies/*/; do
    one=${one%/}
    [ -O "$one" ] || continue
    if [ "${one##*/}" != "$session" ]; then
      if runs "$one"; then continue; fi
      if names "$older" "$one/ended" || [ -z "$(find "$one/ended" -mmin -4320 2> /dev/null)" ]; then rm -rf "$one"; fi
    elif [ "$event" = SessionEnd ]; then
      undrawn "$one"
      if [ -e "$one/ended" ]; then rm -f "$one/said.json" "$one/asked"; else rm -rf "$one"; fi
    else copies=$one; fi
  done
done
[ "$event" != SessionEnd ] && [ "${AO_COPIES:-}" != no ] || exit 0

if [ -z "$copies" ] || ! runs "$copies"; then
  # The process that lives as long as the session: this one's parent, or what started the shell between them.
  pid=$PPID
  while :; do case $(ps -o comm= -p "$pid" 2> /dev/null) in *sh) pid=$(ps -o ppid= -p "$pid" | tr -d ' ') ;; *) break ;; esac; done
  [ -z "$copies" ] || echo "$pid" > "$copies/pid"
  for d in "${AO_DATA:-}" "${cache:+$cache/agentic-office}" "${TMPDIR:-/tmp}/agentic-office-$(id -u)"; do
    [ -z "$copies" ] && [ -n "$d" ] && mkdir -p "$d/copies/.$session" 2> /dev/null && [ -O "$d" ] || continue
    echo "$pid" > "$d/copies/.$session/pid" && mv "$d/copies/.$session" "$d/copies/$session" && copies=$d/copies/$session && break
  done
  [ -n "$copies" ] || exit 0
fi
# Copies a hook that was cut off left are not whole.
[ ! -e "$copies/busy" ] || rm -rf "$copies/was" "$copies/at" "$copies/left" "$copies/end" "$copies/ended"
echo > "$copies/busy"

field cwd
case $(uname) in Darwin) clone=-c ;; *) clone= ;; esac
. "${0%/*}/since.sh"
in=$(cat "$copies/in" 2> /dev/null)
# The folder worked in, and each document the request names outside it, where it is there.
come() {
  names "$in" "$1" && return
  in=$in${in:+
}$1
  printf '%s\n' "$1" >> "$copies/in"
}
[ ! -d "$value" ] || come "$value"
cwd=$value
case $input in
  *[/~]*.docx* | *[/~]*.xls[xm]* | *[/~]*.pptx* | *[/~]*.pdf*)
    named=$(printf '%s\n' "$input" | awk -f "${0%/*}/named.awk")
    while IFS= read -r name; do
      case $name in '~/'*) name=$HOME/${name#??} ;; ../*) name=$cwd/$name ;; esac
      [ ! -f "$name" ] || come "$name"
    done << EOF
$named
EOF
    ;;
esac

# What the last turn's end looked at is from now on as it stands. A turn still runs, or was cut off, where none did: then
# the copies stay, and a document written since the request came is the work's own, which no copy is made of.
own=
if [ -e "$copies/looked" ]; then
  documents -cnewer "$copies/at" | while IFS= read -r file; do [ ! -e "$copies/was$file" ] || rm -f "$copies/was$file"; done
  rm -rf "$copies/looked" "$copies/at" "$copies/end"
fi
if [ -e "$copies/at" ]; then own=$(documents -newer "$copies/at"); else
  echo > "$copies/at"
  rm -f "$copies/asked"
  while IFS= read -r at; do
    [ ! -d "$at" ] || ls -A "$at" | while IFS= read -r name; do printf '%s\n' "$at/$name"; done
  done 2> /dev/null < "$copies/in" > "$copies/stood"
fi
printf '%s\n' "$input" >> "$copies/asked"
: > "$copies/left"
kept=0
large=$(find "$copies/was" -type f -size +10240 2> /dev/null | wc -l)
over5=$(documents -size +10240)
over50=${over5:+$(documents -size +102400)}
documents | while IFS= read -r file; do
  to=$copies/was$file
  if [ -e "$to" ]; then kept=$((kept + 1)); continue; fi
  if [ "$kept" -ge 100 ]; then printf '%s\n' "$file" >> "$copies/left"; continue; fi
  names "$own" "$file" && continue
  if names "$over5" "$file"; then
    large=$((large + 1))
    if [ "$large" -gt 10 ] || names "$over50" "$file"; then printf '%s\n' "$file" >> "$copies/left"; continue; fi
  fi
  [ -d "${to%/*}" ] || mkdir -p "${to%/*}"
  if cp $clone "$file" "$to" 2> /dev/null; then kept=$((kept + 1)); else rm -f "$to"; printf '%s\n' "$file" >> "$copies/left"; fi
done
rm -f "$copies/busy"
[ -z "$since" ] || told
exit 0
