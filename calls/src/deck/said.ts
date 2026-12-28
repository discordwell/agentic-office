// What ao says of a deck's line, as a sentence for a program: its words are written for an agent with the deck's folder
// open, who has files of lines, a next save and `ao look`. A call has none of these. What a program can act on by itself
// has a code of its own.
import { sentence } from "../said.ts";

const IN_A_CALL: readonly (readonly [RegExp, string])[] = [
  // `{e47mb8} content ·` is how the folder's line begins.
  [/\bthe `\{([a-z0-9]{5,8})\}[^`]*` line\b/gu, "the line $1"],
  // A line or a cell is named as `read` names it, and no sentence begins with a name, which has no capitals.
  [/^\{([a-z0-9]{5,8})\}/u, "The line $1"],
  [/\{([a-z0-9]{5,8})\}/gu, "$1"],
  [/,? as deck\.md's `language:` line sets\b/gu, ""],
  [/,? which deck\.md's `[^`]+` line sets\b/gu, ""],
  [/\b(?:deck|theme|master)\.md\b/gu, "the deck"],
  [/\bslides\/[\w-]+\.md line \d+\b/gu, "the new lines"],
  [/\bslides\/[\w-]+\.md\b/gu, "the slide"],
  [/, then save again\b/gu, ""],
  [/[;,:] save again to write this\b/gu, "; ask for this in a later call"],
  [/\bthe save's next pass\b/gu, "a later call"],
  [/\ba save (\w+)s\b/gu, "a call $1s"],
  [/\bon (?:the|a) lines? under it, two spaces in\b/gu, "under it, two spaces in"],
  [/\bdelete its line to delete the piece\b/gu, "`remove` takes the box out"],
  [/\bdelete its line\b/gu, "`remove` it"],
  [/\bits line is back\b/gu, "it stays"],
  [/\b(?:rename|delete) (?:its|the|this) file\b/gu, "`move` or `remove` the slide"],
  [/\bthe folder showed\b/gu, "`read` gave"],
  [/\bthe folder\b/gu, "the deck"],
];

interface Said {
  readonly code: string;
  readonly said: string;
}

/** The reasons a program can act on, by what ao says of them. */
const KNOWN: readonly (readonly [RegExp, (m: RegExpExecArray) => Said])[] = [
  [
    /through merged table cells .*?\(\{([a-z0-9]+)\}\)/u,
    (m) => ({ code: "merged_cells", said: `The cell ${m[1] ?? ""} is one of several joined to one, and no row or column goes in, out or elsewhere through them: name a cell before or after those it spans.` }),
  ],
  [
    /would cut or drop (⟦[^⟧]*⟧)/u,
    (m) => ({ code: "holds_field", said: `The words hold ${m[1] ?? ""}, which the program that shows the deck fills in: give the line's \`text\` with ${m[1] ?? ""} where it is to stand.` }),
  ],
  [/is alternate content, kept as is/u, () => ({ code: "read_only", said: "The box is stored in two forms, one for older programs, and neither is changed here." })],
  [/is a link to a file outside the deck/u, () => ({ code: "linked_picture", said: "The picture is a link to a file outside the deck: `remove` it, and put a new one `on` the slide." })],
  [
    /^the file read back after the save (?:does not hold it|holds)/u,
    () => ({ code: "not_held", said: "The deck read back after this edit did not hold it, so it was left out. That is a fault of ao and not of the edit." }),
  ],
];

/** ao's own words of a deck's line as a sentence for a call. */
export const inACall = (words: string): string => sentence(IN_A_CALL.reduce((t, [from, to]) => t.replace(from, to), words));

export function problemSaid(why: string): Said {
  for (const [is, as] of KNOWN) {
    const m = is.exec(why);
    if (m !== null) return as(m);
  }
  return { code: "not_written", said: inACall(why) };
}
