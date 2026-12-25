# Read by start.sh, during.sh and stop.sh: the hook's input, the session's folder of copies, and its documents. <ao's
# folder>/copies/<session>/ holds: in, the folders and files looked in, a line each; was/<path>, each document as it
# was; left, the paths of those not copied; at, whose time is the request's; looked, once a turn's end looked at what
# changed since; held, there while a turn that was held for all that was found goes on; stood, what the folders held
# then, a path a line; asked, the hook's inputs since, which hold what the person wrote; busy, while copies are made;
# end/<path>, each document the last turn changed, as it left it; there, the documents there were then, a path a line;
# ended, whose time is that turn's end, gone while a turn runs; rest, what of that turn ao looks at once it is over
# (after-turn.ts), there until it did, and cut, the same where the session ended before; look, what it goes by then,
# laid out as this folder is, and in it waited, once a request went on without it; own/<path>, a document as a tool of
# this turn left it, one that it made too, or as it was before the next one ran (during.sh), seen, whose time is when
# that was looked at last, slow, the seconds that the looks for new ones took, and typed/<n>, laid out as hand is, what
# the person changed between two tools, typed.old of the turn before; found/<path>, each as the session found it, and
# made, the paths of those it made from nothing (own-made.ts); hand and hand.old, what the person changed after a turn's
# end (since.sh), for this turn and the one before; later, what ao check found of a turn and did not hold it for
# (turn-end.ts), a file a document, and in its was/ those before that turn; drawn, the documents whose pages ao look
# drew beside them (copy-of.ts); pid, Claude's process.
input=${input-$(cat)}
# A text of the input by its key: `value` holds it, "" for none.
field() {
  value=${input#*\"$1\":}
  if [ "$value" = "$input" ]; then value=; return; fi
  value=${value#*\"}
  value=${value%%\"*}
}
field session_id
session=$value
case $session in '' | *[!A-Za-z0-9_-]*) exit 0 ;; esac
# Whether the lines $1 hold the line $2.
names() {
  case "
$1
" in *"
$2
"*) return 0 ;; esac
  return 1
}
# Has ao look at what rest names, in a process that nobody waits for and that ends itself once rest is gone.
after() {
  AO_FETCH=no sh "${0%/*}/../skills/office/scripts/ao" pending --session "$session" --rest < /dev/null > /dev/null 2>&1 &
}
cache=${XDG_CACHE_HOME:-${HOME:+$HOME/.cache}}

# The documents under what `in` names, a path a line, those named one by one first; $@: more tests of find's. The folders
# of tools and of ao are passed by, as is what an unpacked document holds of other files, and of the home folder and the
# disk's top only what lies in them itself.
documents() {
  (
    while IFS= read -r at; do
      if [ -f "$at" ]; then find "$at" "$@" -print; fi
    done < "$copies/in" 2> /dev/null
    while IFS= read -r at; do
      [ -d "$at" ] || continue
      case $at in / | "${HOME:-/}") deep=1 ;; *) deep=6 ;; esac
      find "$at" -maxdepth $deep \( -name node_modules -o -name .git -o -name .venv -o -name venv -o -name .claude -o -name '*.ao' -o -path '*/word/embeddings' -o -path '*/xl/embeddings' -o -path '*/ppt/embeddings' \) -prune \
        -o -type f \( -iname '*.do[ct][xm]' -o -iname '*.xl[st][xm]' -o -iname '*.p[po][ts][xm]' -o -iname '*.pdf' \) ! -name '~$*' ! -name '.*' "$@" -print
    done < "$copies/in"
  ) 2> /dev/null
}

# The pages that ao look drew beside documents of the session's folder $1 go, but where the document's folder is open,
# which a close takes with it, or the reply names them, as what was asked for. A folder that the shell stands in stays
# until a later turn's end, empty: nothing runs from a folder that is gone. $2: "all" where no shell stands anywhere.
undrawn() {
  reply=${input#*\"last_assistant_message\":}
  [ "$reply" != "$input" ] || reply=
  field cwd
  shell=$value
  while IFS= read -r file; do
    case $reply in *"${file##*/}.pages"*) continue ;; esac
    [ ! -d "$file.ao" ] || continue
    case ${2:-$shell/} in
      "$file.pages"/*)
        find "$file.pages" -type f -exec rm -f {} +
        printf '%s\n' "$file" >> "$1/drawn.later"
        ;;
      *) rm -rf "$file.pages" ;;
    esac
  done 2> /dev/null < "$1/drawn"
  rm -f "$1/drawn"
  [ ! -e "$1/drawn.later" ] || mv -f "$1/drawn.later" "$1/drawn"
}
