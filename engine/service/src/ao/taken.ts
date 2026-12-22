// The look words new lines took and their lines did not write, in one line that names each word set's lines, so a
// receipt that lists its first changes only still says it. New lines whose [ ] name a font and spacing can still take
// a look, such as a cover's centring. The quotes a save typed as the document's are said once the same way.
import {
  labelComputedText,
  tableCountedText,
  type FolderNote,
  type LineAt,
  type SaveReport,
} from "@agentic-office/contracts/folder";
import type { LineOfAnchor } from "./held-lines.ts";

type Taken = Extract<FolderNote, { note: "look_taken" }>;

/** Line numbers as runs, "4-9, 11". */
function runs(lines: readonly number[]): string {
  const out: string[] = [];
  const sorted = [...new Set(lines)].sort((a, b) => a - b);
  for (let i = 0; i < sorted.length;) {
    let j = i;
    while (j + 1 < sorted.length && sorted[j + 1] === (sorted[j] ?? 0) + 1) j++;
    out.push(j === i ? `${sorted[i]}` : `${sorted[i]}-${sorted[j]}`);
    i = j + 1;
  }
  return out.join(", ");
}

/** Lines by file, as "body/00-start.md line 4" or "body/00-start.md lines 4-9, 11". */
export function where(ats: readonly LineAt[]): string {
  const files = [...new Set(ats.map((a) => a.file))];
  return files
    .map((f) => {
      const lines = ats.filter((a) => a.file === f).map((a) => a.line);
      return `${f} line${lines.length === 1 ? "" : "s"} ${runs(lines)}`;
    })
    .join(", ");
}

const atKey = (at: LineAt): string => `${at.file}:${at.line}`;
const ABOVE = /^[\d.]+ pt before$/u;

/** Each set of words with its lines, and the line that has them: "[centered] on body.md lines 4-5, as line 2 has". */
function byWords(notes: readonly Taken[]): string[] {
  const by = new Map<string, { readonly ats: LineAt[]; readonly like: LineAt | undefined }>();
  for (const n of notes) {
    const like = n.like === undefined ? "" : atKey(n.like);
    const key = `[${n.words.join(" · ")}] ${like}`;
    if (n.words.length > 0)
      by.set(key, { ats: [...(by.get(key)?.ats ?? []), n.at], like: n.like });
  }
  return [...by].map(([key, { ats, like }]) => {
    const words = key.slice(0, key.lastIndexOf("]") + 1);
    if (like === undefined) return `${words} on ${where(ats)}`;
    const same = ats.every((a) => a.file === like.file);
    return `${words} on ${where(ats)}, as ${same ? `line ${like.line}` : where([like])} has`;
  });
}

/** The note lines for the save's look_taken notes: the looks taken, and the space a line under a new table was given. */
function takenLines(notes: readonly FolderNote[]): string[] {
  const under = new Set(notes.flatMap((n) => (n.note === "table_spaced" ? [atKey(n.at)] : [])));
  const all = notes.filter((x): x is Taken => x.note === "look_taken");
  const spaced = (n: Taken): boolean => n.wrote !== undefined && under.has(atKey(n.wrote));
  const taken = byWords(
    all.map((n) => ({ ...n, words: n.words.filter((w) => !(spaced(n) && ABOVE.test(w))) })),
  );
  const space = byWords(
    all.filter(spaced).map(({ like: _like, ...n }) => ({
      ...n,
      words: n.words.filter((w) => ABOVE.test(w)),
    })),
  );
  return [
    ...(taken.length === 0
      ? []
      : [
          `- note: new lines took look words you did not write, from the document's lines like them: ${taken.join("; ")}. Delete a word from a line's [ ] to take it off.`,
        ]),
    ...(space.length === 0
      ? []
      : [`- note: a new line under a new table was given space above it, to stand off the table: ${space.join("; ")}.`]),
  ];
}

/** One note line for the lines whose straight quotes the save typed curly (diff/quotes.ts), of those it wrote. */
function typedLines(r: Exclude<SaveReport, { outcome: "refused" }>): string[] {
  const left = new Set(
    r.outcome === "partial"
      ? [
          ...r.problems.flatMap((p) => (p.at === null ? [] : [atKey(p.at)])),
          ...r.held.flatMap((h) => ("lines" in h ? h.lines.map(atKey) : [])),
        ]
      : [],
  );
  const lines = (kind: FolderNote["note"]): LineAt[] =>
    r.notes.flatMap((n) => (n.note === kind && !left.has(atKey(n.at)) ? [n.at] : []));
  const own = lines("quotes_typed");
  const word = lines("quotes_word");
  const said = [
    ...(own.length === 0 ? [] : [`as the document has them, on ${where(own)}`]),
    ...(word.length === 0
      ? []
      : [`as Word types them where the document had none of that kind, on ${where(word)}`]),
  ];
  if (said.length === 0) return [];
  return [
    `- note: straight quotes and apostrophes in new words were written curly (“ ” ‘ ’), ${said.join(", and ")}; a line changed only in its quotes keeps them as you typed them.`,
  ];
}

/** Each table whose ⟦table · …⟧ was typed with a count its row lines do not give, with the count they give. */
const countedLines = (notes: readonly FolderNote[]): string[] =>
  notes.flatMap((n) =>
    n.note === "table_counted" ? [`- note: ${where([n.at])}: ${tableCountedText(n.words)}`] : [],
  );

/** Each number typed in ⟨…⟩ that is not the one the document gives the line, with that one. */
const computedLines = (notes: readonly FolderNote[]): string[] =>
  notes.flatMap((n) =>
    n.note === "label_computed"
      ? [`- note: ${where([n.at])}: ${labelComputedText(n.typed, n.now)}`]
      : [],
  );

type Renumbered = Extract<FolderNote, { note: "renumbered" }>;
const isRenumbered = (n: FolderNote): n is Renumbered => n.note === "renumbered";

/** Whether the save changed the number of an item: its words stay, so its block counts as unchanged. */
export const numbersMoved = (notes: readonly FolderNote[]): boolean => notes.some(isRenumbered);

/** One note line for the items, or the captions, whose numbers the save changed, by their lines now, since words may name one. */
function renumberedLines(all: readonly FolderNote[], lineOf: LineOfAnchor, captions: boolean): string[] {
  const label = (x: string): string => (captions ? x : `⟨${x}⟩`);
  const notes = all.filter(isRenumbered).filter((n) => (n.captions === true) === captions);
  const said = notes.flatMap(({ items }) => {
    const [first, last] = [items[0], items.at(-1)];
    if (first === undefined || last === undefined) return [];
    const [from, to] = [lineOf(first.anchor) ?? first.at, lineOf(last.anchor) ?? last.at];
    if (first === last) return [`${where([from])}, ${label(first.was)}, is now ${label(first.now)}`];
    const lines = from.line === to.line ? where([from]) : `${from.file} lines ${from.line}-${to.line}`;
    return [
      `${lines}, ${label(first.was)} to ${label(last.was)}, are now ${label(first.now)} to ${label(last.now)}`,
    ];
  });
  return said.length === 0
    ? []
    : [`- note: this save changed the numbers of ${captions ? "captions" : "items"}: ${said.join("; ")}.`];
}

/**
 * The notes a receipt says in one line each, whatever it lists: look words new lines took, a table's count or a line's
 * number typed wrong, items the save gave other numbers, quotes typed curly.
 */
export const saidOnce = (
  r: Exclude<SaveReport, { outcome: "refused" }>,
  lineOf: LineOfAnchor,
): string[] => [
  ...takenLines(r.notes),
  ...countedLines(r.notes),
  ...computedLines(r.notes),
  ...renumberedLines(r.notes, lineOf, false),
  ...renumberedLines(r.notes, lineOf, true),
  ...typedLines(r),
];
