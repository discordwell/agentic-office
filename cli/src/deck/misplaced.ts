// Lines read under a piece that takes no such line: a table's rows under a piece that is no table (a table's line
// deleted, its rows left under the piece above), a new piece's own line (`text box · x …: words`) indented under
// another piece, which would be that piece's words, and words among a table's rows, which are no cell's. None is
// written: each is named, kept where the agent wrote it, and holds the anchors on it, so a table whose rows these are
// stays; the slide is read without them. A group has no words of its own: a new line with its own box among its
// members is a new member (diff-row.ts), of whatever kind, and is left to that reading.
import {
  allPieces,
  newKind,
  pieceHeadOf,
  type PieceNode,
  type SlideDoc,
} from "@agentic-office/service/ao/deck";
import type { Problem } from "./change.ts";

/** A new piece's own line: its form word, then its box and facts or its words. */
const FORM = /^(?:text box|picture|table|chart (?:column|bar|line|pie)|pieces)(?: · |:|$)/u;
const TABLE = /^table(?: · .*)?$/u;

const who = (p: PieceNode): string => {
  const name = p.label.split(" · ")[0] ?? "";
  return p.anchor === null ? `the \`${name}\` line above` : `{${p.anchor}} ${name}`;
};

/** A new line among a group's members: one with its own box, or a text box beside the group's text boxes. */
const newMember = (p: PieceNode, text: string): boolean =>
  p.members.length > 0 &&
  (pieceHeadOf(text).box !== null || (/^text box\b/u.test(text) && p.members.some((m) => /^text box\b/u.test(m.label))));

/** `now` without such lines under its pieces, each named among `problems`; `base` is null for a new slide. */
export function misplaced(
  file: string,
  base: SlideDoc | null,
  now: SlideDoc,
  problems: Problem[],
): SlideDoc {
  const tables = new Set(
    allPieces(base?.pieces ?? []).flatMap((p) =>
      p.anchor !== null && p.rows.length > 0 ? [p.anchor] : [],
    ),
  );
  // A new slide's anchored lines are read as new pieces, by their label. A new line no form reads is refused with
  // every line under it.
  const takesRows = (p: PieceNode): boolean => {
    if (p.anchor !== null && base !== null) return tables.has(p.anchor);
    const kind = p.anchor === null ? p.kind : newKind(p.label.split(" · ")[0] ?? "");
    return kind === null || kind === "table" || kind === "placeholder";
  };
  const read = (p: PieceNode): PieceNode => {
    // A table: a piece that takes rows and has some, or one of the base's.
    const table = takesRows(p) && (p.rows.length > 0 || (base !== null && p.anchor !== null));
    const [first, last] = [p.rows[0]?.line ?? p.line, p.rows.at(-1)?.line ?? p.line];
    if (p.rows.length > 0 && !takesRows(p))
      problems.push({
        at: { file, line: first, lines: p.rows.map((r) => r.line) },
        why: `the rows ${first === last ? "" : `on lines ${first} to ${last}, `}under ${who(p)}, which is no table, are no table's: a table's rows go under its line, and a new table's under a \`table\` line at the left edge above them`,
        holds: p.rows.flatMap((r) => r.cells.flatMap((x) => (x.anchor === null ? [] : [x.anchor]))),
      });
    // A new piece's `table` line over its rows is the form its fill reads.
    const fresh = p.anchor === null || base === null;
    const out = p.paras.filter(
      (x) =>
        x.anchor === null &&
        (table ? !(fresh && TABLE.test(x.text)) : FORM.test(x.text) && !newMember(p, x.text)),
    );
    for (const x of out)
      problems.push({
        at: { file, line: x.line },
        why: FORM.test(x.text)
          ? `this is a new piece's line, read as words of ${who(p)} since it is indented under it: write it at the left edge for a new piece${p.members.length > 0 ? "" : ", or write its words alone"}`
          : `words among the rows of ${who(p)} are in no cell: write them as a row, \`| words |\`, or on a piece's line of their own`,
      });
    if (out.length === 0 && p.members.length === 0) return p;
    return { ...p, paras: p.paras.filter((x) => !out.includes(x)), members: p.members.map(read) };
  };
  return { ...now, pieces: now.pieces.map(read) };
}
