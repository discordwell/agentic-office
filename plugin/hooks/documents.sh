# Read by start.sh and stop.sh: the hook's input, and where the session's copies are: <ao's folder>/copies/<session>/ holds
# in, the folder worked in; at, whose time is the request's; was/<path>, each document as it was then.
input=$(cat)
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
cache=${XDG_CACHE_HOME:-${HOME:+$HOME/.cache}}
own=${AO_DATA:-${CLAUDE_PLUGIN_DATA:-${cache:+$cache/agentic-office}}}
[ -n "$own" ] || own=${TMPDIR:-/tmp}/agentic-office-$(id -u)
copies=$own/copies/$session
# What stood there as the last turn ended: the folder, each document's path, and a line of cksum for the first 300.
left=$own/left/$session

# The Word files, workbooks and decks in the folder $1 and two under it, a path a line; the other words are more tests
# of find's. Of the home folder and the disk's top only those that lie in it itself.
documents() {
  in=$1
  shift
  case $in in / | "${HOME:-/}") deep=1 ;; *) deep=3 ;; esac
  find "$in" -maxdepth $deep -mindepth 1 \( -name '.*' -o -name node_modules -o -name '*.ao' \) -prune \
    -o -type f \( -iname '*.docx' -o -iname '*.xls[xm]' -o -iname '*.pptx' \) ! -name '~$*' "$@" -print 2> /dev/null
}
