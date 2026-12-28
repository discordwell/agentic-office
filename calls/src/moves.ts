// A line that an edit put elsewhere, told as one change. A save writes a move as a line gone and one come, and of two
// ways to the same order takes the one with less to write: for a table that goes up, the paragraphs it passes go down.
// Whatever it wrote, the change is the asked one, with all its revisions, so that one decision takes the move back.
import { lineBefore, type SaidChange } from "./changes.ts";
import type { Written } from "./edits.ts";
import { placed, within, type Laid, type Layout } from "./layout.ts";

/** A line's words without its number in a list and the names of its cells' paragraphs, which a move may change. */
const bare = (text: string | null): string => (text ?? "").replace(/⟨[^⟩]*⟩ |\{[0-9a-z]{6}\}/gu, "");
/** Those words without the look and the sign that is written before them. */
const worded = (text: string | null): string => bare(text).replace(/^\s*(?:\[(?:[^\]\\]|\\.)*\] ?)?(?:#{1,9} |- )?/u, "").trim();

/** What a move is written as: a decision, a comment and a page's setup beside it are changes of their own. */
const WRITTEN: ReadonlySet<SaidChange["kind"]> = new Set(["added", "removed", "text", "format", "moved"]);
const numbers = (all: readonly (readonly number[])[]): number[] => [...new Set(all.flat())].sort((a, b) => a - b);

export interface Moves {
  readonly written: Pick<Written, "moved" | "named" | "removed">;
  readonly before: Layout;
  readonly after: Layout;
  readonly nowOf: ReadonlyMap<Laid, Laid>;
}

/** `changes` with one for each move in the place of what it was written as. */
export function movesTold(changes: readonly SaidChange[], m: Moves): SaidChange[] {
  const { written, before, after, nowOf } = m;
  if (written.moved.size === 0) return [...changes];
  const byName = new Map(after.lines.map((l) => [l.line as string, l] as const));
  const left = new Set(changes);
  const told: SaidChange[] = [];
  const take = (some: readonly SaidChange[]): number[] => {
    for (const c of some) left.delete(c);
    return numbers(some.map((c) => c.revisions));
  };
  const parts = (...kinds: readonly SaidChange["kind"][]): SaidChange[] => [...left].filter((c) => c.comment === undefined && WRITTEN.has(c.kind) && kinds.includes(c.kind));
  const emptied = (c: SaidChange): boolean => c.kind === "removed" || (c.kind === "text" && worded(c.now) === "");
  const passed: [Laid, readonly number[], Laid][] = [];
  for (const [l, edits] of written.moved) {
    const [edit = 0] = edits;
    const now = nowOf.get(l);
    const blank = worded(l.text) === "";
    const come = now === undefined || worded(now.text) === "" ? cameAs(parts("added").filter((c) => byName.get(c.line ?? "")?.kind === l.kind), l, edit) : undefined;
    const head = come === undefined ? undefined : byName.get(come.line ?? "");
    // An empty last line that stays where it is, and stands there too: a line more, which the change says.
    if (now !== undefined && blank && come !== undefined && stood(m, l, now)) continue;
    if (come === undefined || head === undefined || (blank && now !== undefined)) {
      // Where it stands as it did, no save has moved it, and the call says that the edit changed nothing.
      if (now !== undefined && (written.moved.size > 1 || !stood(m, l, now))) passed.push([l, edits, now]);
      continue;
    }
    const own = [l, ...before.lines.filter((x) => within(x, l))];
    const names = new Set(own.map((x) => x.line as string));
    const there = [head, ...after.lines.filter((x) => within(x, head))];
    const came = parts("added").filter((c) => there.some((x) => x.line === c.line));
    const gone = parts("removed", "text").filter((c) => c.oldLine !== null && names.has(c.oldLine) && (emptied(c) || c.revisions.some((r) => come.revisions.includes(r))));
    // A row of a moved table that another edit gave other words is a change of its own.
    if (own.length === there.length)
      for (const [k, x] of own.entries()) {
        const y = there[k];
        if (k === 0 || y === undefined || bare(x.text) === bare(y.text)) continue;
        told.push(reworded(x, y, came.find((c) => c.line === y.line)?.revisions ?? [], written));
      }
    told.push(movedTo(l, head, after, edits, take([...came, ...gone])));
    // Its comments go with it, which is no change of theirs.
    for (const c of left) if (c.comment !== undefined && c.kind === "moved" && c.followed === true && c.line === head.line) left.delete(c);
  }
  for (const [l, edits, now] of passed) {
    const some: SaidChange[] = parts("text", "format", "moved").filter((c) => c.line === now.line);
    for (const g of parts("removed", "text").filter(emptied)) {
      const old = before.lines.find((x) => x.line === g.oldLine);
      if (old === undefined || written.removed.has(old) || written.moved.has(old)) continue;
      const by = written.named.get(old);
      const come = parts("added").find((c) => !some.includes(c) && (by === undefined ? c.edit === undefined && bare(c.now) === bare(g.was) : c.edit === by));
      const there = come === undefined ? undefined : byName.get(come.line ?? "");
      if (come === undefined || there === undefined) continue;
      some.push(g, come);
      if (by !== undefined) told.push(reworded(old, there, numbers([g.revisions, come.revisions]), written));
    }
    told.push(movedTo(l, now, after, edits, take(some)));
  }
  return inOrder([...left], withFollowed(told, [...left], m), after);
}

/**
 * The line that a moved one came as, of those of its kind: the edit's own, or where no save says whose it is, the first
 * with its words, or the only one, as a row that a column of the same call changed.
 */
function cameAs(added: readonly SaidChange[], l: Laid, edit: number): SaidChange | undefined {
  const own = added.find((c) => c.edit === edit && (worded(c.now) !== "" || worded(l.text) === ""));
  const ofNone = added.filter((c) => c.edit === undefined);
  return own ?? ofNone.find((c) => bare(c.now) === bare(l.text)) ?? (l.kind === "row" && ofNone.length === 1 ? ofNone[0] : undefined);
}

/** Whether a line stands after the same line as before. */
function stood({ before, after, nowOf }: Moves, l: Laid, now: Laid): boolean {
  const above = before.lines[before.lines.indexOf(l) - 1];
  if (above !== undefined && !nowOf.has(above)) return false;
  return (above === undefined ? undefined : nowOf.get(above)) === after.lines[after.lines.indexOf(now) - 1];
}

/**
 * The moves with the revisions of what followed, as the reference that names a moved clause, where nothing else was
 * asked: one decision takes all of it back. What is left of an earlier move of the line is one with it.
 */
function withFollowed(told: readonly SaidChange[], left: readonly SaidChange[], { before, after }: Moves): SaidChange[] {
  const alone = told.length === 1 && left.every((c) => c.followed === true);
  const there = new Set(after.lines.flatMap((l) => l.pending.flatMap((p) => p.id.split("+").map(Number))));
  return told.map((c) => {
    if (c.kind !== "moved" || c.revisions.length === 0) return c;
    const earlier = before.lines.find((l) => l.line === c.oldLine)?.pending.filter((p) => p.kind === "move") ?? [];
    const more = earlier.flatMap((p) => p.id.split("+").map(Number)).filter((x) => there.has(x));
    return { ...c, revisions: numbers([c.revisions, more, ...(alone ? left.map((x) => x.revisions) : [])]) };
  });
}

/** Each change that is told anew where its line stands, the others in the order they had. */
function inOrder(left: readonly SaidChange[], told: readonly SaidChange[], after: Layout): SaidChange[] {
  const at = new Map(after.lines.map((l, k) => [l.line as string, k] as const));
  const out = [...left];
  for (const c of told) {
    const k = out.findIndex((x) => x.kind !== "removed" && (at.get(x.line ?? "") ?? -1) >= (at.get(c.line ?? "") ?? 0));
    out.splice(k < 0 ? out.length : k, 0, c);
  }
  return out;
}

function reworded(old: Laid, now: Laid, revisions: readonly number[], { named }: Pick<Written, "named">): SaidChange {
  const edit = named.get(old);
  return { kind: "text", ...placed(now, old), was: old.text, now: now.text, revisions, ...(edit === undefined ? { followed: true as const } : { edit }) };
}

const movedTo = (l: Laid, now: Laid, after: Layout, edits: readonly number[], revisions: number[]): SaidChange => ({
  kind: "moved",
  ...placed(now, l),
  after: lineBefore(after, now),
  was: l.text,
  now: now.text,
  revisions,
  edit: edits[0] ?? 0,
  ...(edits.length < 2 ? {} : { edits: [...edits].sort((a, b) => a - b) }),
});
