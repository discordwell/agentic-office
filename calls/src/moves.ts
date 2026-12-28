// A line that an edit put elsewhere, told as one change. A save writes a move as a line gone and one come, and of two
// ways to the same order takes the one with less to write: for a table that goes up, the paragraphs it passes go down.
// Whatever it wrote, the change is the asked one, with all its revisions, so that one decision takes the move back.
import { lineBefore } from "./changes.ts";
import { within, type Laid, type Layout } from "./layout.ts";
import type { WordChange } from "./types.ts";

type Bare = Omit<WordChange, "id">;

/** A line's words without its number in a list and the names of its cells' paragraphs, which a move may change. */
const bare = (text: string | null): string => (text ?? "").replace(/⟨[^⟩]*⟩ |\{[0-9a-z]{6}\}/gu, "");

/** Those words without the look that is written before them. */
const worded = (text: string): string => bare(text).replace(/^\[(?:[^\]\\]|\\.)*\] ?/u, "").trim();

/** `changes` with one for each move in the place of what it was written as. */
export function movesTold(
  changes: readonly Bare[],
  moved: ReadonlyMap<Laid, number>,
  before: Layout,
  after: Layout,
  nowOf: ReadonlyMap<Laid, Laid>,
): Bare[] {
  if (moved.size === 0) return [...changes];
  const above = ({ lines }: Layout, l: Laid): Laid | undefined => lines[lines.indexOf(l) - 1];
  const stayed = (l: Laid, now: Laid): boolean => {
    let up = above(before, l);
    while (up !== undefined && !nowOf.has(up)) up = above(before, up);
    return (up === undefined ? undefined : nowOf.get(up)) === above(after, now);
  };
  const left = new Set(changes);
  const told = new Map<string, Bare>();
  const take = (some: readonly Bare[]): number[] => {
    for (const c of some) left.delete(c);
    return [...new Set(some.flatMap((c) => c.revisions))].sort((a, b) => a - b);
  };
  const byName = new Map(after.lines.map((l) => [l.line as string, l] as const));
  const passed: [Laid, number, Laid][] = [];
  for (const [l, edit] of moved) {
    const own = new Set([l, ...before.lines.filter((x) => within(x, l))].map((x) => x.line as string));
    const now = nowOf.get(l);
    // A last line that went leaves its paragraph, emptied, or as it was where it had no words.
    const left = now === undefined || (worded(now.text) === "" && (worded(l.text) !== "" || stayed(l, now)));
    const come = left ? comeOf(changes, l, edit) : undefined;
    const head = byName.get(come?.line ?? "") ?? now;
    if (head === undefined) continue;
    if (come === undefined) {
      passed.push([l, edit, head]);
      continue;
    }
    const all = new Set([head, ...after.lines.filter((x) => within(x, head))].map((x) => x.line as string));
    const gone = changes.filter((c) => c.comment === undefined && c.oldLine !== null && own.has(c.oldLine) && (c.kind === "removed" || worded(c.now ?? "") === "" || c.revisions.some((r) => come.revisions.includes(r))));
    told.set(head.line, movedTo(l, head, after, edit, take([...changes.filter((c) => c.kind === "added" && all.has(c.line ?? "")), ...gone])));
  }
  for (const [l, edit, now] of passed) {
    const others = [...left].filter((c) => c.edit === undefined && c.comment === undefined);
    // Of a part's last line that went up the emptied paragraph is left.
    const gone = others.filter((c) => c.kind === "removed" || (c.kind === "text" && worded(c.now ?? "") === ""));
    const come = others.filter((c) => c.kind === "added");
    const beside = gone.flatMap((g) => {
      const same = come.findIndex((c) => bare(c.now) === bare(g.was));
      return same < 0 ? [] : [g, ...come.splice(same, 1)];
    });
    const same = [...left].filter((c) => c.comment === undefined && c.line === now.line);
    told.set(now.line, movedTo(l, now, after, edit, take([...beside, ...same])));
  }
  // Each where its line stands now, the others in the order they had.
  const at = new Map(after.lines.map((l, k) => [l.line as string, k] as const));
  const out = [...left];
  for (const [line, c] of told) {
    const k = out.findIndex((x) => x.kind !== "removed" && (at.get(x.line ?? "") ?? -1) >= (at.get(line) ?? 0));
    out.splice(k < 0 ? out.length : k, 0, c);
  }
  return out;
}

/** The line that a moved one came as: the edit's own, or where no save says whose it is, the first with its words. */
const comeOf = (changes: readonly Bare[], l: Laid, edit: number): Bare | undefined => {
  const added = changes.filter((c) => c.kind === "added");
  return added.find((c) => c.edit === edit) ?? added.find((c) => c.edit === undefined && bare(c.now) === bare(l.text));
};

const movedTo = (l: Laid, now: Laid, after: Layout, edit: number, revisions: number[]): Bare => ({
  kind: "moved",
  part: now.part,
  line: now.line,
  para: now.para,
  oldLine: l.line,
  oldPara: l.para,
  after: lineBefore(after, now),
  was: l.text,
  now: now.text,
  revisions,
  edit,
});
