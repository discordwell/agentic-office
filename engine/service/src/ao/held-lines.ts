// The receipt's lines for what a save did not write beside its refused lines: the ↳ lines it put back, the lines held
// with a refused one, and the lines taken out that a held place kept in the document.
import {
  lineRuns,
  linesSaid,
  restoredText,
  type FolderNote,
  type FolderProblem,
  type Held,
  type LineAt,
  type SaveReport,
} from "@agentic-office/contracts/folder";
import { plural } from "@agentic-office/contracts/view";
import type { NowOf } from "./lines-now.ts";

/** Where an anchor's line is in the folder now, for a problem the save could not place on a line. */
export type LineOfAnchor = (anchor: string) => LineAt | null;

type Partial = Extract<SaveReport, { outcome: "partial" }>;

/**
 * A partial save's refused lines apart: those its folder holds as the agent wrote them, and those it holds moved onto
 * their style's line (report.ts MovedLine), each with the agent's words, which never read as left as written.
 */
export function movedApart(r: Partial): {
  readonly left: FolderProblem[];
  readonly moved: { readonly problems: FolderProblem[]; readonly wrote: string }[];
} {
  const on = (p: FolderProblem, at: LineAt): boolean =>
    p.at !== null && p.at.file === at.file && p.at.line === at.line;
  const moved = r.moved ?? [];
  return {
    left: r.problems.filter((p) => !moved.some((m) => on(p, m.at))),
    moved: moved.map((m) => ({
      problems: r.problems.filter((p) => on(p, m.at)).map((p) => ({ ...p, instead: null })),
      wrote: m.wrote,
    })),
  };
}

/** A problem's line: its own, else the line of the first anchor its words name. */
export function placed(p: FolderProblem, lineOf: LineOfAnchor): LineAt | null {
  if (p.at !== null) return p.at;
  const anchor = /\{([0-9a-z]{6})\}/u.exec(p.reason?.code === "core_fault" ? p.reason.id : p.said);
  return anchor === null ? null : lineOf(anchor[1] ?? "");
}

type Restored = Extract<FolderNote, { note: "attach_restored" }>;

/**
 * The ↳ lines the save put back. One under a line the agent deleted went with its block, which the folder the save
 * left lacks; it is put back only where the save kept that block.
 */
const putBack = (notes: readonly FolderNote[], lineOf: LineOfAnchor): Restored[] =>
  notes.filter(
    (n): n is Restored =>
      n.note === "attach_restored" && (n.gone === undefined || lineOf(n.gone) !== null),
  );

/** The words of a pending insertion's ↳ line; null for another line. */
const insertedIn = (line: string | null): string | null => /^↳ your pending insertion, [^:]*: "(.*)"$/u.exec(line?.trim() ?? "")?.[1] ?? null;

/**
 * The report without the ↳ lines of the agent's own insertions whose words it typed over there and in the text alike:
 * the save wrote them. `was` and `now`: how often the file held an insertion of these words, before the save and after.
 */
export function writtenSo(r: SaveReport, was: (words: string) => number, now: (words: string) => number): SaveReport {
  if (r.outcome === "refused") return r;
  const alike = (n: Restored): string => `${n.was ?? ""}\u0000${n.wrote ?? ""}`;
  const all = Map.groupBy(r.notes.flatMap((n) => (n.note === "attach_restored" ? [n] : [])), alike);
  const isWritten = (n: Restored): boolean => {
    const [old, typed, times] = [insertedIn(n.was), insertedIn(n.wrote ?? null), all.get(alike(n))?.length ?? 0];
    return old !== null && typed !== null && was(old) - now(old) >= times && now(typed) - was(typed) >= times;
  };
  return { ...r, notes: r.notes.filter((n) => n.note !== "attach_restored" || !isWritten(n)) };
}

/**
 * Whether a save that refused no line still left an edit out: a link it left as the line had it, a ↳ line of the
 * agent's own words that it put back, or, where it wrote nothing at all, any line it put back.
 */
export function leftOut(r: SaveReport, lineOf: LineOfAnchor): boolean {
  if (r.outcome === "refused" || r.notes.some((n) => n.note === "part_left")) return true;
  const back = putBack(r.notes, lineOf);
  if (back.some((n) => n.was === null || n.wrote !== undefined)) return true;
  return r.changes === 0 && (back.length > 0 || r.notes.some((n) => n.note === "table_counted"));
}

const unwritten = (at: LineAt, said: string): FolderProblem => ({
  code: "folder_unchanged",
  at,
  reason: null,
  capability: null,
  said,
  wrote: null,
  instead: null,
});

/**
 * A link the save left as its line had it, though it wrote the line's other edits (diff/link-check.ts), and each
 * ↳ line the save put back: an edit that did not reach the document. Each is named as the folder now has it, so that
 * what the line says to write can be written.
 */
export const restored = (
  notes: readonly FolderNote[],
  lineOf: LineOfAnchor,
  nowOf: NowOf,
): FolderProblem[] => [
  ...notes.flatMap((n) => (n.note === "part_left" ? [unwritten(n.at, n.said)] : [])),
  ...putBack(notes, lineOf).map((n) => {
    const now = n.was === null ? null : nowOf(n.was);
    return unwritten(now?.at ?? n.at, restoredText(n.was, n.wrote, now?.line));
  }),
];

/** The lines a partial save held back with a refused one, which no problem names: they go in together. */
export function heldLines(
  r: Partial,
  lineOf: LineOfAnchor,
  wasOf: LineOfAnchor,
): string[] {
  const named = new Set(
    r.problems.flatMap((p) => {
      const at = placed(p, lineOf);
      return at === null ? [] : [`${at.file}\u0000${at.line}`];
    }),
  );
  const held = r.held.flatMap((h) =>
    "lines" in h ? h.lines.filter((at) => !named.has(`${at.file}\u0000${at.line}`)) : [],
  );
  const byFile = new Map<string, number[]>();
  for (const at of held) byFile.set(at.file, [...(byFile.get(at.file) ?? []), at.line]);
  const where = [...byFile].map(
    ([file, lines]) => `${file} ${linesSaid(lineRuns(lines), (runs) => runs.join(", "))}`,
  );
  return [
    ...(held.length === 0
      ? []
      : [
          `- also left as you wrote them, since they go in with a line named above: ${where.join("; ")}`,
        ]),
    ...remarkedNotes(r.marks ?? []),
    ...keptDeletions(r.held, wasOf),
  ];
}

/** The note marks of the lines left as written that a note of the saved file took the number of, as they read now. */
const remarkedNotes = (marks: NonNullable<Partial["marks"]>): string[] =>
  marks.length === 0
    ? []
    : [
        `- in those lines ${marks.map((m) => `${m.was} is now ${m.reads}`).join(", ")}, as the saved file's notes took the old numbers`,
      ];

/**
 * The lines the agent took out that a held place kept in the document, by the file they were in (and the receipt
 * named none of them): the folder leaves them out as the agent did (session/keep.ts, and the CLI keeps their files
 * as the save left them), and the save that writes the held lines deletes them.
 */
function keptDeletions(held: readonly Held[], wasOf: LineOfAnchor): string[] {
  const byFile = new Map<string, number>();
  for (const h of held)
    for (const a of "deleted" in h ? h.deleted : []) {
      const file = wasOf(a)?.file ?? "the body";
      byFile.set(file, (byFile.get(file) ?? 0) + 1);
    }
  if (byFile.size === 0) return [];
  const where = [...byFile].map(([file, n]) => `${plural(n, "line")} of ${file}`).join(", ");
  return [
    `- not deleted yet, since they go with those lines: the ${where} you took out, left out of your files until the save that writes those lines deletes them`,
  ];
}
