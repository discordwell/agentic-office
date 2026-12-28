// The diff's problems: each names its line, says in one sentence what cannot be saved and why, and gives the line to
// write. A line's refused parts share one `instead`, the agent's line with every refused part as the base had it, so
// one paste fixes the line.
import type { AtomKind, Capability } from "@agentic-office/contracts";
import type { FolderProblem, FolderProblemCode, LineAt } from "@agentic-office/contracts/folder";
import {
  atomKindOfToken,
  atomText,
  EQUATION_FORMS,
  equationForm,
  isEquation,
  misreadField,
  NEW_FIELDS,
  newField,
  parseEquation,
} from "@agentic-office/contracts/marks";
import { pictureTyped } from "./new-picture.ts";

/** A part of a line the save refuses, before the line's `instead` is known. */
export interface Refusal {
  readonly code: FolderProblemCode;
  readonly capability: Capability | null;
  readonly said: string;
}

/** The line beside an empty one written with its space, and the side of it that space is on, or with its new page. */
export interface Spaced {
  readonly at: LineAt;
  readonly line: string;
  readonly side: "before" | "after" | "page";
}

const NO_PARAGRAPH =
  "An empty line spaces nothing in the document: in body.md it is no paragraph, and a line with no words makes none, so it was not written.";

/** What an empty line is written as instead: the space of the line beside it, or the page that line starts. */
function besideSaid(b: Spaced): string {
  const at = `${b.at.file} line ${b.at.line}`;
  return b.side === "page"
    ? `A new page is started by the line that opens it: delete this one, and write ${at} so: ${b.line}`
    : `A gap is space ${b.side} a line: delete it, and give ${at} its space: ${b.line}`;
}

/**
 * A new line with no words: an empty paragraph typed to space the text, which body.md has no line for, as an empty line
 * there is no paragraph; the folder spaces lines by look words. `beside`: the line next to it written with more space
 * than it has, the one after it before it or else the one before it after it (spacer.ts), where one can take it.
 */
export const spacer = (beside: Spaced | null): Refusal => ({
  code: "not_expressible",
  capability: "format_change",
  said:
    beside === null
      ? `${NO_PARAGRAPH} A gap is space before the next line: delete it, and give that line more space before than its style gives, as [N pt before], or space its style on its line in styles.md.`
      : `${NO_PARAGRAPH} ${besideSaid(beside)}`,
});

export function problem(
  r: Refusal,
  at: LineAt | null,
  wrote: string | null,
  instead: string | null,
): FolderProblem {
  return {
    code: r.code,
    at,
    reason: null,
    capability: r.capability,
    said: r.said,
    wrote,
    instead,
  };
}

const NOUN: Readonly<Record<AtomKind, string>> = {
  field: "A field",
  note_ref: "A note reference",
  picture: "A picture",
  hidden: "Hidden text",
  page_break: "A break",
  control: "A content control",
  symbol: "A symbol",
};

/** An equation's form a line cannot write: why, and the forms a line writes (contracts marks/equation-form.ts). */
export const equationRefused = (typed: string, why: string): Refusal => ({
  code: "read_only_changed",
  capability: null,
  said: `${typed} was not written: ${why}. A line writes an equation in Word's linear form, as ${EQUATION_FORMS}. Write it in that form, or write the working as words, or keep it as it was and say so in your reply.`,
});

/**
 * What a token is, in its own first words where no kind names it: the scan reads every other ⟦…⟧ as a control, so a
 * typed ⟦section break · next page⟧ would be refused as "A content control", and an equation is a symbol to it.
 */
function nounOf(token: string): string {
  if (isEquation(token)) return "An equation";
  const kind = atomKindOfToken(token);
  if (kind !== "control" || /^⟦control[ "]/u.test(token)) return NOUN[kind];
  const name = (token.slice(1, -1).split(/ · |: |"/u)[0] ?? "")
    .replace(/[^\p{L}\p{N} ]+$/u, "")
    .trim();
  if (name === "") return "An object";
  return `${/^[aeiou]/iu.test(name) ? "An" : "A"} ${name}`;
}

/**
 * What changed among a stretch's atoms: one sentence for the first atom the agent typed, changed or moved. A stretch
 * that only leaves atoms out is none, since the core deletes them, unless one is in `elsewhere`:
 * atoms the agent's lines hold as often as the base's, so one gone from here went to another place.
 */
export function atomRefusal(
  was: readonly string[],
  now: readonly string[],
  elsewhere: ReadonlySet<string> = new Set(),
): Refusal | null {
  const drawn = now.map(pictureTyped).find((x) => x !== null);
  if (drawn !== undefined)
    return {
      code: "not_expressible",
      capability: null,
      said: `${drawn} was not written: a save puts no new picture in a Word file. Put it in with another program, or take it off the line.`,
    };
  const gone = was.filter((a) => !now.includes(a));
  const moved = gone.find((a) => elsewhere.has(a));
  if (now.length === 0 && moved === undefined) return null;
  const missing = gone[0];
  const typed = now.find((a) => !was.includes(a));
  const says = (token: string, rest: string): Refusal => ({
    code: "read_only_changed",
    capability: null,
    said: `${atomText(token)} ${rest.replace("NOUN", nounOf(token))}`,
  });
  if (typed !== undefined && misreadField(typed))
    return {
      code: "read_only_changed",
      capability: null,
      said: `${typed} types no form field. A line makes ${NEW_FIELDS}.`,
    };
  if (missing !== undefined && typed !== undefined)
    return says(missing, `was changed to ${atomText(typed)}. NOUN is not text; keep it as it was.`);
  // A refusal names a way through, not only a no.
  if (typed !== undefined && atomKindOfToken(typed) === "note_ref")
    return says(
      typed,
      `is no note of this line in the document, and a number that another note has makes no new one. A new note is ${atomText(typed)} right after its words in the body, and a line ${atomText(typed)}: its words in notes.md.`,
    );
  // A new page is a paragraph's look.
  if (typed !== undefined && atomKindOfToken(typed) === "page_break")
    return says(
      typed,
      "is not in the document here, and a save cannot add a break. To start a line on a new page, write page break before in its [ ], as [page break before].",
    );
  // A field typed whole is a copy where the save can make one (TextInput.copies): this one it cannot.
  if (typed !== undefined && atomKindOfToken(typed) === "field")
    return says(
      typed,
      "is not a field a save can copy here: it copies a field a body line shows onto another body line, when the field is plain text in one paragraph with no tracked change, where all that show it lead to one place. Leave it out, or write its words.",
    );
  if (typed !== undefined && isEquation(typed)) {
    const form = equationForm(typed);
    const parsed = form === null ? null : parseEquation(form);
    return parsed?.ok === true
      ? says(
          typed,
          "is not in the document here, and a save adds an equation to the body's lines only.",
        )
      : equationRefused(typed, parsed?.why ?? "the token holds no form");
  }
  if (typed !== undefined && newField(typed) !== null)
    return says(typed, "is not in the document here, and a save makes a form field on the body's lines only.");
  // Rows make a new table, its ⟦table⟧ line above them (table-line.ts).
  if (typed !== undefined && /^⟦ *table *(?:⟧| · )/iu.test(typed))
    return says(
      typed,
      "is a table's line, not text: write a new table's ⟦table⟧ line alone on its line, with its rows under it as | cell | cell |.",
    );
  if (typed !== undefined)
    return says(typed, "is not in the document here. NOUN is not text, and a save cannot add one.");
  if (moved === undefined && missing !== undefined)
    return says(missing, "is missing. NOUN is not text; keep it where it was.");
  return says(moved ?? (was[0] as string), "was moved. NOUN is not text; keep it where it was.");
}

export const formatRefusal = (what: string): Refusal => ({
  code: "not_expressible",
  capability: "format_change",
  said: `${what} A save cannot change formatting here; keep it as it was.`,
});

const LINK_SAID =
  "A save cannot add, change or take out a link here: keep the link and its words as they were, and tell the person the address to set in Word.";

/** A link a save cannot write while set_link is not served: its address, and whether words carry one. */
export const linkRefusal = (what: string): Refusal => ({
  code: "not_expressible",
  capability: "format_change",
  said: `${what} ${LINK_SAID}`,
});

/** A line's link refusals as one: what each part did, in turn, and what to do said once. */
export function oneLinkRefusal(refused: readonly Refusal[]): Refusal[] {
  const links = refused.filter((r) => r.said.endsWith(LINK_SAID));
  if (links.length < 2) return [...refused];
  const what = links.map((r) => r.said.slice(0, -LINK_SAID.length).trim()).join(" ");
  return [...refused.filter((r) => !links.includes(r)), linkRefusal(what)];
}

export const readOnly = (said: string): Refusal => ({
  code: "read_only_changed",
  capability: null,
  said,
});

export const tableShape = (said: string): Refusal => ({
  code: "table_shape",
  capability: null,
  said,
});

/** A row's line written as another kind; with [ ] before its cells, where a look goes instead. */
export const rowLineSaid = (anchor: string, meta: readonly string[]): string =>
  meta.length === 0
    ? `{${anchor}} is a table row: its line keeps its cells between | signs.`
    : `{${anchor}} is a table row: its line keeps its cells between | signs, with no [ ] before them but its height, as [height 20 mm]. A save cannot shade or space one row: [cells ${meta.join(" · cells ")}] on the table's ⟦table⟧ line does every cell's paragraph.`;
