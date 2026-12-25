#!/bin/sh
# Claude Code's hook at each request and at the session's end. What a change took from a document shows only beside the
# document as it was. So before Claude works on a request, each Word file, workbook, deck and PDF of the folder it works
# in, or that the request names by its path, is copied into ao's own folder, readable by the person alone, and stop.sh
# has ao look at those that changed. What the person changed after the last turn came to its end is printed, which
# Claude Code puts beside the request, and what ao check found then that did not hold that turn. The copies of a session
# that ended or crashed go at the next request of any other; where its last turn came to its end they stay three days,
# those of ten such sessions, as it may be taken up again. None is over 50 MB, no more than 100 are kept a session,
# those written last, 10 of them over 5 MB, and AO_COPIES=no keeps none. The hook downloads nothing and holds nothing
# back.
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
      undrawn "$one" all
      if [ -e "$one/ended" ]; then
        rm -f "$one/said.json" "$one/asked"
        [ ! -e "$one/rest" ] || mv -f "$one/rest" "$one/cut"
      else rm -rf "$one"; fi
    else copies=$one; fi
  done
done
[ "$event" != SessionEnd ] && [ "${AO_COPIES:-}" != no ] || exit 0

if [ -z "$copies" ] || ! runs "$copies"; then
  # The process that lives as long as the session: this one's parent, or what started the shell between them.
  pid=$PPID
  while :; do case $(ps -o comm= -p "$pid" 2> /dev/null) in *sh) pid=$(ps -o ppid= -p "$pid" | tr -d ' ') ;; *) break ;; esac; done
  if [ -n "$copies" ]; then
    # What ao looked at when the process before went, with no word of the session's end.
    [ ! -e "$copies/rest" ] || mv -f "$copies/rest" "$copies/cut"
    echo "$pid" > "$copies/pid"
  fi
  for d in "${AO_DATA:-}" "${cache:+$cache/agentic-office}" "${TMPDIR:-/tmp}/agentic-office-$(id -u)"; do
    [ -z "$copies" ] && [ -n "$d" ] && mkdir -p "$d/copies/.$session" 2> /dev/null && [ -O "$d" ] || continue
    echo "$pid" > "$d/copies/.$session/pid" && mv "$d/copies/.$session" "$d/copies/$session" && copies=$d/copies/$session && break
  done
  [ -n "$copies" ] || exit 0
fi
# What ao still looks at of the last turn is waited for, about as long as the turn's end would have taken with it. What the
# session's end cut off begins again, and is waited for only as long as a small document takes. What takes longer goes on
# beside this turn, and is waited for no more: of a document that nobody writes meanwhile, the request after is told. Of a
# turn that was broken off nothing is looked at.
[ -e "$copies/ended" ] || rm -f "$copies/rest" "$copies/cut"
most=80
if [ -e "$copies/cut" ] && mv -f "$copies/cut" "$copies/rest"; then most=30 && after; fi
[ ! -e "$copies/look/waited" ] || most=0
n=0
while [ -e "$copies/rest" ] && [ "$n" -lt "$most" ]; do sleep 0.1; n=$((n + 1)); done
[ ! -e "$copies/rest" ] || { echo > "$copies/look/waited"; } 2> /dev/null
# Copies a hook that was cut off left are not whole.
[ ! -e "$copies/busy" ] || rm -rf "$copies/was" "$copies/at" "$copies/left" "$copies/end" "$copies/ended" "$copies/own" "$copies/seen" "$copies/slow"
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
  *[/~]*.do[ct][xm]* | *[/~]*.xl[st][xm]* | *[/~]*.p[po][ts][xm]* | *[/~]*.pdf*)
    named=$(printf '%s\n' "$input" | awk -v key=prompt -f "${0%/*}/named.awk")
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
did=
if [ -e "$copies/looked" ]; then
  did=$(cd "$copies/end" 2> /dev/null && find . -type f | cut -c 2-)
  # Every document a turn of this session changed: ao check says of one that it looked at what changed since.
  [ -z "$did" ] || printf '%s\n' "$did" >> "$copies/worked"
  documents -cnewer "$copies/at" | while IFS= read -r file; do [ ! -e "$copies/was$file" ] || rm -f "$copies/was$file"; done
  rm -rf "$copies/looked" "$copies/at" "$copies/end" "$copies/own" "$copies/seen" "$copies/slow" "$copies/typed.old"
  [ ! -d "$copies/typed" ] || mv "$copies/typed" "$copies/typed.old"
fi
going=
if [ -e "$copies/at" ]; then going=yes own=$(documents -newer "$copies/at"); else
  echo > "$copies/at"
  rm -f "$copies/asked"
  while IFS= read -r at; do
    [ ! -d "$at" ] || ls -A "$at" | while IFS= read -r name; do printf '%s\n' "$at/$name"; done
  done 2> /dev/null < "$copies/in" > "$copies/stood"
fi
printf '%s\n' "$input" >> "$copies/asked"
(
  cd "$copies" || exit 0
  mkdir -p was
  kept() { (cd was && find . -type f | cut -c 2-); }
  # The lines of the input that are in the file $1, or with $2 those that are not, each once.
  those() { awk -v out="$2" 'FILENAME == ARGV[1] { had[$0]; next } (out == "" ? $0 in had : !($0 in had)) && !said[$0]++' "$1" -; }
  documents | awk '!said[$0]++' > all
  if [ "$(wc -l < all)" -le 100 ]; then cp all first; else
    # Of many, those the request names by path, those the last turn changed and those written last.
    case $(uname) in Darwin) set -- -f '%m %N' ;; *) set -- -c '%Y %n' ;; esac
    {
      while IFS= read -r at; do [ ! -f "$at" ] || printf '%s\n' "$at"; done < in
      printf '%s\n' "$did"
      tr '\n' '\0' < all | xargs -0 stat "$@" 2> /dev/null | sort -rn | cut -d ' ' -f 2-
    } | those all | head -n 100 > first
    [ -n "$going" ] || kept | those first not | sed 's/^/./' | tr '\n' '\0' | (cd was && xargs -0 rm -f)
  fi
  have=$(kept | those all | wc -l)
  large=$(find was -type f -size +10240 | wc -l)
  over5=$(documents -size +10240)
  over50=${over5:+$(documents -size +102400)}
  while IFS= read -r file; do
    to=$copies/was$file
    if [ -e "$to" ] || [ "$have" -ge 100 ] || names "$own" "$file"; then continue; fi
    if names "$over5" "$file"; then
      large=$((large + 1))
      if [ "$large" -gt 10 ] || names "$over50" "$file"; then continue; fi
    fi
    [ -d "${to%/*}" ] || mkdir -p "${to%/*}"
    if cp $clone "$file" "$to" 2> /dev/null; then have=$((have + 1)); else rm -f "$to"; fi
  done < first
  { kept; printf '%s\n' "$own"; } > first
  those first not < all > left
  rm -f all first
)
rm -f "$copies/busy"
[ -z "$since" ] || told
exit 0
