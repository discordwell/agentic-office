#!/bin/sh
# Claude Code's Stop hook. A turn does not end while an ao command saves a document this session opened, nor, once,
# while such a document's folder holds edits no save took, or while ao check finds something in a document that the
# request changed or made, held against the copy start.sh keeps of it (stop_hook_active then lets the next stop go, but
# for what a small model's work since made anew, once; what does not hold a turn waits for the next request,
# cli/src/check/turn-end.ts; where a sure fault alone would hold it, the rest is looked for once the turn is over). Exit 2 gives ao's words to Claude, which mends what is wrong or leaves what
# was meant. The hook downloads nothing: where ao is not there yet, or ends with no answer, Claude is asked to run the
# check itself, once.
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
# A document that this turn made outside the folders looked in, as ~/Desktop/Letter.docx, is looked at too where the
# reply names it, and is one of the session's from then on. A name without its path is looked for beside the folder worked
# in, as in ../out, but not where that would go through a home folder; what lies with the machine's own passing files is a
# step on the way.
beside() {
  reply=${input#*\"last_assistant_message\":}
  case $reply in "$input") return ;; *.do[ct][xm]* | *.xl[st][xm]* | *.p[po][ts][xm]* | *.pdf*) ;; *) return ;; esac
  IFS= read -r here < "$copies/in" || return
  above=${here%/*}
  passing=${TMPDIR:-/tmp}
  since=$(when "$copies/at")
  known=$(documents)
  {
    case $reply in *[/~]*.do[ct][xm]* | *[/~]*.xl[st][xm]* | *[/~]*.p[po][ts][xm]* | *[/~]*.pdf*) printf '%s\n' "$input" | awk -v key=last_assistant_message -f "${0%/*}/named.awk" ;; esac
    case $above in '' | /home | /Users | /tmp | "${HOME%/}") ;; *)
      find "$above" -maxdepth 2 -type f \( -name '*.do[ct][xm]' -o -name '*.xl[st][xm]' -o -name '*.p[po][ts][xm]' -o -name '*.pdf' \) -cnewer "$copies/at" ;;
    esac
  } 2> /dev/null | while IFS= read -r name; do
    case $name in '~/'*) name=$HOME/${name#??} ;; ../*) name=$above/${name#???} ;; esac
    said "${name##*/}" || continue
    case $here in /tmp/* | "${passing%/}"/*) ;; *) case $name in /tmp/* | /private/tmp/* | "${passing%/}"/*) continue ;; esac ;; esac
    if [ ! -f "$name" ] || names "$known" "$name"; then continue; fi
    [ "$(when "$name" made)" -lt "$since" ] || printf '%s\n' "$name"
  done | sort -u >> "$copies/in"
}
# Whether the reply names the document $1, and not only one of the session's whose longer name ends so: "Blank form.docx"
# is no "form.docx".
said() {
  rest=$reply
  while IFS= read -r one; do
    one=${one##*/}
    case $one in "$1") continue ;; *"$1") ;; *) continue ;; esac
    while :; do
      case $rest in *"$one"*) rest=${rest%%"$one"*}/${rest#*"$one"} ;; *) break ;; esac
    done
  done <<NAMES
$known
NAMES
  case $rest in *"$1"*) ;; *) return 1 ;; esac
}
# When the file $1 was written, or with $2 when it was made, in seconds; 0 where the disk does not tell.
when() {
  case $(uname)$2 in Darwin) at='-f %m' ;; Darwin*) at='-f %B' ;; *made) at='-c %W' ;; *) at='-c %Y' ;; esac
  stat $at "$1" 2> /dev/null || echo 0
}
# A turn that ao held for all it found, as it does a small model's, is looked at once more where it wrote a document since.
again=
if [ -n "$copies" ]; then
  if [ -n "$active" ] && [ -e "$copies/held" ] && [ -n "$(documents -cnewer "$copies/held")" ]; then again=yes; fi
  rm -f "$copies/held"
fi
changed=
if [ -n "$copies" ] && { [ -z "$active" ] || [ -n "$again" ]; }; then
  beside
  # What the person changed after the last command of the turn, in what that made.
  [ -n "$again" ] || printf '%s' "$input" | sh "${0%/*}/during.sh" end
  # Of a document no copy was made of, only the time it was written tells whether it changed.
  left=$(cat "$copies/left" 2> /dev/null)
  written=${left:+$(documents -newer "$copies/at")}
  changed=$(documents -cnewer "$copies/at" | sort -u | while IFS= read -r file; do
    if [ -e "$copies/was$file" ]; then cmp -s "$file" "$copies/was$file" && continue; elif names "$left" "$file" && ! names "$written" "$file"; then continue; fi
    printf '%s\n' "$file"
  done | head -n 50)
  printf '%s\n' "$changed" > "$copies/changed"
  # What ao still looks at of the turn before gives way to what this one changed.
  [ -z "$changed" ] || rm -rf "$copies/rest" "$copies/look"
fi
[ -z "$copies" ] || echo > "$copies/looked"
# The turn ends. The documents as it leaves them are kept: those it did not touch are in was/ already.
over() {
  [ -n "$copies" ] || exit 0
  undrawn "$copies"
  case $(uname) in Darwin) clone=-c ;; *) clone= ;; esac
  echo > "$copies/ending"
  over5=$(documents -size +10240)
  over50=${over5:+$(documents -size +102400)}
  kept=0
  large=0
  documents -cnewer "$copies/at" | sort -u | while IFS= read -r file; do
    to=$copies/end$file
    ! cmp -s "$file" "$copies/was$file" || { rm -f "$to"; continue; }
    kept=$((kept + 1))
    if names "$over5" "$file"; then large=$((large + 1)); fi
    # Of one too large to keep nothing older may stand for it.
    if [ "$kept" -gt 100 ] || [ "$large" -gt 10 ] || names "$over50" "$file"; then rm -f "$to" "$copies/was$file"; continue; fi
    ! cmp -s "$file" "$to" || continue
    mkdir -p "${to%/*}"
    rm -f "$to"
    cp $clone "$file" "$to" 2> /dev/null || rm -f "$to" "$copies/was$file"
  done
  documents | sort -u > "$copies/there"
  mv -f "$copies/ending" "$copies/ended"
  # What this turn left to be looked at gets copies of its own, as the next request makes others.
  if [ -e "$copies/rest" ] && [ ! "$copies/at" -nt "$copies/rest" ]; then
    rm -rf "$copies/look"
    mkdir "$copies/look"
    for one in was found; do
      [ ! -d "$copies/$one" ] || cp -Rl "$copies/$one" "$copies/look/$one" 2> /dev/null || { rm -rf "$copies/look/$one"; cp -R $clone "$copies/$one" "$copies/look/$one"; }
    done
    for one in at ended changed left in asked made worked; do [ ! -e "$copies/$one" ] || cp -p "$copies/$one" "$copies/look/$one"; done
    after
  fi
  exit 0
}
# A request for highlights that left every document as it was: ao says so where the answer does not (cli/src/check/unmarked.ts).
marks=
if [ -n "$copies" ] && [ -z "$active$open$changed" ]; then
  case $(cat "$copies/asked" 2> /dev/null) in *ighlight*note* | *ighlight*comment*) marks=yes ;; esac
fi
[ -n "$open$changed$marks" ] || { [ -z "$active" ] && [ -d "$copies/typed" ]; } || over
only=--check
[ -z "$active" ] || only=--saving
[ -z "$again" ] || only=--again
# A large document is checked in a process of its own, which ao starts at once where it is told of one (cli/src/ahead.ts).
large=$(printf '%s\n' "$changed" | while IFS= read -r file; do
  case $file in '') continue ;; *.do[ct][xm]) least=+260 ;; *) least=+80 ;; esac
  find "$file" -size $least 2> /dev/null
done | head -n 1)
[ -z "$large" ] || export AO_LARGE=yes
out=$(printf '%s' "$input" | AO_FETCH=no sh "${0%/*}/../skills/office/scripts/ao" pending --session "$session" $only 2> /dev/null)
case $? in
  0) over ;;
  1) ;;
  # ao is not there yet, or came to no answer.
  *)
    [ -n "$changed" ] && [ -z "$again" ] || over
    out="Nothing has checked the documents this request changed. Run each of these:
$(printf '%s\n' "$changed" | head -n 4 | while IFS= read -r file; do
      if [ -e "$copies/was$file" ]; then printf 'ao check "%s" --against "%s"\n' "$file" "$copies/was$file"; else printf 'ao check "%s"\n' "$file"; fi
    done)
Mend what is wrong, and leave what was meant or what the person changed: you decide. The person sees only your next answer, not this and not your last one: give that last answer again, whole and in its order, changed only where the files now differ from it, and open it as you opened that one, with no word of this check or of a repeat. What you leave, tell them there as a fact about the file." ;;
esac
printf '%s\n' "$out" >&2
exit 2
