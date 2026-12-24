# Read by start.sh: what is not any more as the last turn left it, when that came to its end (stop.sh). Such a document is
# kept for this turn and the next one, as the turn left it in hand/a and as the person left it in hand/b. A document of
# which something waits, in later/, was kept there as it was before that turn, and is so in hand/was.
since=
# What the person made of the document $1 is kept no longer to look after by itself: it stands for what the session found
# (cli/src/check/own-made.ts).
theirs() {
  mkdir -p "$copies/found${1%/*}" && mv -f "$copies/hand.old/b$1" "$copies/found$1"
}
if [ -e "$copies/ended" ]; then
  since=yes
  if [ -d "$copies/hand.old/b" ]; then (cd "$copies/hand.old/b" && find . -type f | cut -c 2-) | while IFS= read -r file; do theirs "$file"; done; fi
  rm -rf "$copies/hand.old"
  [ ! -d "$copies/hand" ] || mv "$copies/hand" "$copies/hand.old"
  mkdir "$copies/hand"
  documents | sort -u > "$copies/hand/now"
  (
    cd "$copies/hand" || exit
    # The lines of the second file that the first one has not.
    set -- 'FILENAME == ARGV[1] { had[$0]; next } !($0 in had)'
    awk "$1" now ../there > gone
    awk "$1" ../there now > new
  )
  new=$(cat "$copies/hand/new")
  documents -cnewer "$copies/ended" | sort -u | while IFS= read -r file; do
    was=$copies/end$file
    [ -e "$was" ] || was=$copies/was$file
    if [ ! -e "$was" ] || names "$new" "$file" || cmp -s "$file" "$was"; then continue; fi
    mkdir -p "$copies/hand/a${file%/*}" "$copies/hand/b${file%/*}"
    ln "$was" "$copies/hand/a$file" 2> /dev/null || cp $clone "$was" "$copies/hand/a$file" 2> /dev/null || continue
    cp $clone "$file" "$copies/hand/b$file" 2> /dev/null || continue
    [ ! -e "$copies/hand.old/b$file" ] || theirs "$file"
    printf '%s\n' "$file"
  done > "$copies/hand/changed"
  # One of many that no copy was kept of is named where it was written since.
  documents -newer "$copies/ended" | sort -u | while IFS= read -r file; do
    if [ ! -e "$copies/end$file" ] && [ ! -e "$copies/was$file" ] && ! names "$new" "$file"; then printf '%s\n' "$file"; fi
  done > "$copies/hand/written"
  # What ao check found as that turn ended and did not hold it for, of a document that nobody wrote since. It may still
  # look at another.
  [ ! -d "$copies/later" ] || mv "$copies/later" "$copies/hand/waits"
  for one in "$copies"/hand/waits/*; do
    IFS= read -r file 2> /dev/null < "$one" || continue
    if [ ! -f "$file" ] || [ -n "$(find "$file" -newer "$one")" ] || names "$(cat "$copies/hand/changed")" "$file"; then continue; fi
    sed 1d "$one"
  done > "$copies/hand/later"
  [ ! -d "$copies/hand/waits/was" ] || mv "$copies/hand/waits/was" "$copies/hand/was"
  rm -rf "$copies/ended" "$copies/there" "$copies/hand/waits"
fi

# Prints of each document of the list $1 that it $2, the first of many by name.
each() {
  n=0
  while IFS= read -r file; do
    n=$((n + 1))
    [ "$n" -gt 6 ] || printf '"%s" %s\n' "${file#"$cwd"/}" "$2"
  done < "$copies/hand/$1"
  [ "$n" -le 6 ] || printf '%s more %s\n' "$((n - 6))" "$2"
}

# What Claude is told of it. ao says what changed inside a document; a document it has no answer for in time is named.
told() {
  changed='was changed after your last turn, by the person or a program of theirs.'
  if [ -s "$copies/hand/changed" ]; then
    {
      AO_FETCH=no sh "${0%/*}/../skills/office/scripts/ao" pending --session "$session" --changed < /dev/null > "$copies/hand/told" &
      echo $! > "$copies/hand/pid"
      wait $!
      echo $? > "$copies/hand/exit"
    } > /dev/null 2>&1 &
    n=0
    while [ ! -s "$copies/hand/exit" ] && [ "$n" -lt 60 ]; do sleep 0.1; n=$((n + 1)); done
    if [ "$(cat "$copies/hand/exit" 2> /dev/null)" = 0 ]; then grep . "$copies/hand/told"; else
      [ -s "$copies/hand/exit" ] || kill "$(cat "$copies/hand/pid")" 2> /dev/null
      each changed "$changed"
    fi
  fi
  each written "$changed"
  each gone 'is gone since your last turn.'
  each new 'is new since your last turn.'
  cat "$copies/hand/later"
}
