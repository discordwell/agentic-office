// styles.md's lines ao writes itself, anew by each layout: the help line, the tables' lines, the styles on no line yet
// and the "Set by hand:" line (render/styles.ts). An edit of one asks nothing of the file: it is noted and the line put
// back, not refused, and it is no edit a close waits for. A table's line the file has none of asks for a look, so it is
// none of these (other-lines.ts refuses it).
import type { FolderNote, LineAt } from "@agentic-office/contracts/folder";
import { HEADING, helpLead } from "../render/styles.ts";

/** The start of the line of words formatted apart from their style. */
export const BY_HAND = "Set by hand:";

const STYLES = "styles.md";
const TABLE = /^table\s/u;

type OwnNote = Extract<FolderNote["note"], "by_hand_kept" | "own_line_kept" | "table_line_kept">;
/** The note an edit of ao's own line `l` gets; null for a line that is not ao's. */
const noteOf = (l: string): OwnNote | null =>
  l.startsWith(BY_HAND)
    ? "by_hand_kept"
    : helpLead(l) !== null
      ? "own_line_kept"
      : TABLE.test(l)
        ? "table_line_kept"
        : null;

interface Own {
  readonly note: OwnNote;
  /** The line's index in its text, and its words. */
  readonly k: number;
  readonly l: string;
}
const ownOf = (text: string): Own[] =>
  text.split("\n").flatMap((l, k) => {
    const note = k === 0 ? null : noteOf(l);
    return note === null ? [] : [{ note, k, l }];
  });

/** The lines of `a` that `b` holds no equal of, each of `b` standing for one. */
function unlike(a: readonly Own[], b: readonly Own[]): Own[] {
  const left = b.map((o) => o.l);
  return a.filter((o) => {
    const i = left.indexOf(o.l);
    if (i >= 0) left.splice(i, 1);
    return i < 0;
  });
}

/** Where line `k` of `a`, taken out, was in `b`: the line now holding the first line after it that `b` keeps. */
export function placeOf(a: readonly string[], b: readonly string[], k: number): number {
  const kept = a.slice(k + 1).filter((l) => l.trim() !== "");
  const next = kept.map((l) => b.indexOf(l)).find((i) => i >= 0);
  const last = b.length - (b.at(-1) === "" ? 1 : 0);
  return next === undefined ? Math.max(last, 1) : next + 1;
}

/** Where line `k` of the base's text `was`, which the agent's `now` leaves out, was. */
export const takenOutAt = (was: string, now: string, k: number): LineAt => ({
  file: STYLES,
  line: placeOf(was.split("\n"), now.split("\n"), k),
});

export interface OwnLines {
  /** The indexes in the agent's text of the lines that are ao's own, edited or not. */
  readonly at: ReadonlySet<number>;
  /** A note for each of ao's own lines the agent changed, or took out, but for a help line taken out. */
  readonly notes: readonly FolderNote[];
}

/** ao's own lines of styles.md as the agent left it (`now`) against the base's (`was`). */
export function ownLines(was: string, now: string): OwnLines {
  const [had, has] = [ownOf(was), ownOf(now)];
  const [a, b] = [was.split("\n"), now.split("\n")];
  const at = new Set(has.map((o) => o.k));
  const notes: FolderNote[] = [];
  for (const note of ["own_line_kept", "table_line_kept", "by_hand_kept"] as const) {
    const of = (own: readonly Own[]): Own[] => own.filter((o) => o.note === note);
    const [fresh, gone] = [unlike(of(has), of(had)), unlike(of(had), of(has))];
    // A table's line more than the file has asks for a table's look: no line of ao's was edited to it.
    const typed = note === "table_line_kept" ? fresh.slice(gone.length) : [];
    for (const o of typed) at.delete(o.k);
    for (const o of fresh.filter((x) => !typed.includes(x)))
      notes.push({ note, at: { file: STYLES, line: o.k + 1 } });
    if (note !== "own_line_kept")
      for (const o of gone.slice(fresh.length))
        notes.push({ note, at: { file: STYLES, line: placeOf(a, b, o.k) } });
  }
  return { at, notes };
}

/** True when styles.md differs from the base's in ao's own lines alone, its heading among them, which no save takes. */
export function onlyOwnLines(was: string, now: string): boolean {
  const rest = (text: string): string => {
    const { at } = ownLines(was, text);
    const kept = text.split("\n").filter((l, k) => !at.has(k) && !l.startsWith(HEADING));
    return kept.join("\n");
  };
  return rest(was) === rest(now);
}
