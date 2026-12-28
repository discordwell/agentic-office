// The notes' line by the names people give it, `Notes:`, `Speaker notes:`, `**Notes:**`, `## Notes`, `notes :`, as the
// folder writes it, `notes:`. Read as words it would put what the speaker says on the slide itself, for all to see.
const NAME = "(?:speaker(?:['’]?s)? +|presenter(?:['’]?s)? +)?notes";
/** The name, the anchor the folder gives it, a colon in or after bold marks, and the words on the line. */
const LINE = new RegExp(`^(?:#{2,6} +)?(\\*\\*|__|\\*)?${NAME}(?: (\\{[a-z0-9]+\\}))? *(?::\\1|\\1:) *(.*)$`, "iu");
/** The name alone with no colon: a heading, or one that says whose notes they are. */
const BARE = new RegExp(`^(?:#{2,6} +(\\*\\*|__|\\*)?${NAME}\\1|(\\*\\*|__|\\*)?(?:speaker|presenter)(?:['’]?s)? +notes\\2) *$`, "iu");
const OWN = /^notes(?: \{[a-z0-9]+\})?:/u;

/** A line at the left edge that starts the notes by another name, as the folder writes it; null for any other line. */
export function notesLine(l: string): string | null {
  if (OWN.test(l)) return null;
  if (BARE.test(l)) return "notes:";
  const m = LINE.exec(l);
  if (m === null) return null;
  const [, , anchor, words = ""] = m;
  return `notes${anchor === undefined ? "" : ` ${anchor}`}:${words === "" ? "" : ` ${words}`}`;
}

/** What the receipt says of such a line. */
export function notesSaid(l: string): string {
  const name = l.replace(/[*_#]/gu, "").replace(/:.*$/u, ":").trim();
  return `"${name}" is read as the slide's notes, which a line \`notes:\` starts`;
}
