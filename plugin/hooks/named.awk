# The documents that a text of the hook's input names by a path of their own, a candidate a line; `key`: the request's,
# prompt, or the reply's, last_assistant_message. From each place in a line where a path may begin to each end of a
# document's name after it, since a name may hold blanks.
{
  if (!match($0, "\"" key "\" *: *\"")) exit
  text = substr($0, RSTART + RLENGTH)
  gsub(/\\\\/, "", text)
  gsub(/\\[nrt"]/, "\n", text)
  n = split(text, lines, /[\n"`<>|]/)
  for (i = 1; i <= n; i++) {
    line = lines[i]
    while (match(line, /\.(do[ct][xm]|xl[st][xm]|p[po][ts][xm]|pdf)/)) {
      to = RSTART + RLENGTH - 1
      for (from = 1; from < RSTART; from++) {
        if (substr(line, from, 3) !~ /^(\/[^\/ ]|~\/|\.\.\/)/) continue
        if (from > 1 && substr(line, from - 1, 1) ~ /[A-Za-z0-9_.~\/-]/) continue
        print substr(line, from, to - from + 1)
        if (++said >= 200) exit
      }
      # The next end is looked for past this one, from the same beginnings.
      line = substr(line, 1, to - 1) "\001" substr(line, to + 1)
    }
  }
}
