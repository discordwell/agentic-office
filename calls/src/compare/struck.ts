// What became of the lines that wait to go, between two versions of a file: a file's lines leave them out, so that no pair
// of lines tells it. One whose strike was accepted is gone, one whose strike was refused stands again, and one can come
// back struck, as an undo brings it. It is worked out where a strike was decided or a new one came, and nowhere else.
import { takingLines } from "@agentic-office/service/core";
import type { SaidChange } from "../changes.ts";
import type { Laid, Layout } from "../layout.ts";
import { struckOf, type StruckLine } from "../struck.ts";
import type { Pending, Renamed } from "../types.ts";
import { revisionsKept } from "./pending.ts";
import { unitsOf, type Unit } from "./units.ts";

/** Two files' lines, each with what it is in the other. */
interface Paired {
  readonly was: ReadonlyMap<Laid, Laid>;
  readonly nowOf: ReadonlyMap<Laid, Laid>;
}

export interface StruckBetween {
  /** The struck line of the older file that a line of the newer one is, standing again. */
  readonly again: ReadonlyMap<Laid, StruckLine>;
  /** Those that went as their strike was accepted. */
  readonly gone: readonly StruckLine[];
  /** Those of the newer file that no line of the older one is. */
  readonly came: readonly StruckLine[];
  /** How a change that took lines away was decided, by what became of them; null for one that took none. */
  readonly decided: (p: Pending) => "accepted" | "rejected" | null;
}
const NOTHING: StruckBetween = { again: new Map(), gone: [], came: [], decided: () => null };

const some = (ids: Iterable<string>, has: (id: string) => boolean): boolean => [...ids].some(has);

export function struckBetween(before: Layout, after: Layout, { was, nowOf }: Paired): StruckBetween {
  const [old, now] = [takingLines(before.doc), takingLines(after.doc)];
  if (old.size + now.size === 0) return NOTHING;
  const { there, gone } = revisionsKept(before, after);
  const [isGone, isNew] = [(id: string): boolean => gone.has(id), (id: string): boolean => !there.has(id)];
  const decided = some(old, isGone) ? struckOf(before).filter((s) => some(s.by, isGone)) : [];
  const fresh = some(now, isNew) ? struckOf(after).filter((s) => some(s.by, isNew)) : [];
  if (decided.length + fresh.length === 0) return NOTHING;
  const again = new Map(onesOf(decided, after.lines.filter((l) => !was.has(l)), unitsBy(after)).map(([s, l]) => [l, s] as const));
  const back = new Set(again.values());
  const made = new Set(onesOf(fresh, before.lines.filter((l) => !nowOf.has(l)), unitsBy(before)).map(([s]) => s));
  return {
    again,
    gone: decided.filter((s) => !back.has(s) && !isMoved(s)),
    came: fresh.filter((s) => !made.has(s) && !isMoved(s)),
    decided: (p) => {
      const its = decided.filter((s) => some(p.id.split("+"), (id) => s.by.has(id)));
      return its.length === 0 ? null : its.some((s) => back.has(s)) ? "rejected" : "accepted";
    },
  };
}

/** A line on its way elsewhere is told at its new place. */
const isMoved = ({ pending }: StruckLine): boolean => pending.some((p) => p.kind === "move");

const unitsBy = (l: Layout): ((x: Laid) => Unit | undefined) => {
  const all = new Map([...unitsOf(l).values()].flat().map((u) => [u.line, u] as const));
  return (x) => all.get(x);
};

/** Which of some lines of the other file each struck line is: the one with Word's id of it, else the first that reads as it does. */
function onesOf(struck: readonly StruckLine[], lines: readonly Laid[], unitIn: (l: Laid) => Unit | undefined): (readonly [StruckLine, Laid])[] {
  const free = new Set(lines);
  const out = new Map<StruckLine, Laid>();
  const take = (s: StruckLine, fits: (l: Laid) => boolean): void => {
    const l = out.has(s) ? undefined : [...free].find((x) => x.part === s.line.part && x.kind === s.line.kind && fits(x));
    if (l === undefined) return;
    out.set(s, l);
    free.delete(l);
  };
  for (const s of struck) if (s.line.para !== null) take(s, (l) => l.para === s.line.para);
  for (const s of struck) take(s, (l) => (s.line.para === null || l.para === null) && unitIn(l)?.words === s.words);
  return [...out];
}

const placeOf = ({ name, line }: StruckLine): Pick<SaidChange, "oldLine" | "oldPara" | "oldPartName" | "oldAt"> => ({ oldLine: name, oldPara: line.para, oldPartName: line.partName, oldAt: line.at });
const numbers = (ids: ReadonlySet<string>): number[] => [...ids].map(Number).sort((a, b) => a - b);

/**
 * `changes` with what became of the struck lines, each at its place: one that is gone, one that waits to go again, and by
 * its old name one that stands again. `order`: the lines of both files, the newer one's and those that are gone. Of a save,
 * an edit that accepted a strike is that of the line too, and what no edit asked for followed.
 */
export function struckTold(changes: readonly SaidChange[], { again, gone, came }: StruckBetween, order: readonly Laid[], { nowOf }: Pick<Paired, "nowOf">, isSave = false): SaidChange[] {
  if (again.size + gone.length + came.length === 0) return [...changes];
  const old = new Map([...again].map(([l, s]) => [l.line as string, s] as const));
  const all = changes.map((c): SaidChange => {
    const s = c.kind === "added" && c.comment === undefined ? old.get(c.line ?? "") : undefined;
    return s === undefined ? c : { ...c, ...placeOf(s), struck: true };
  });
  const place = new Map(order.map((l, k) => [l, k] as const));
  const [here, there] = [new Map(order.map((l, k) => [l.line as string, k] as const)), new Map([...nowOf].map(([o, l]) => [o.line as string, place.get(l) ?? -1] as const))];
  const at = all.map((c) => (c.line === null ? Number.POSITIVE_INFINITY : (here.get(c.line) ?? there.get(c.oldLine ?? "") ?? -1)));
  const put = (c: SaidChange, behind: number): void => {
    const k = at.findIndex((x) => x > behind);
    all.splice(k < 0 ? all.length : k, 0, c);
    at.splice(k < 0 ? at.length : k, 0, behind);
  };
  for (const s of gone) {
    const { oldLine: line, oldPara: para, oldPartName: partName, oldAt } = placeOf(s);
    const by = changes.find((c) => c.kind === "accepted" && c.revisions.some((r) => s.by.has(String(r))));
    const how = by?.edit !== undefined ? { edit: by.edit } : isSave ? { followed: true as const } : {};
    const l = s.after === null ? undefined : (nowOf.get(s.after) ?? s.after);
    put({ kind: "removed", part: s.line.part, line, para, partName, at: oldAt, ...placeOf(s), was: s.line.text, now: null, struck: true, revisions: numbers(s.by), ...how }, l === undefined ? -1 : (place.get(l) ?? -1));
  }
  for (const s of came) {
    const { line } = s;
    put(
      { kind: "added", part: line.part, line: s.name, para: line.para, partName: line.partName, at: line.at, oldLine: null, oldPara: null, oldPartName: null, oldAt: null, after: s.after?.part === line.part ? s.after.line : null, was: null, now: line.text, struck: true, revisions: numbers(s.by) },
      s.after === null ? -1 : (place.get(s.after) ?? -1),
    );
  }
  return all;
}

/** The struck lines that the newer file calls otherwise, and those struck since, which had another name as they stood. */
export function struckRenamed(before: Layout, after: Layout, { nowOf }: Pick<Paired, "nowOf">, { again }: StruckBetween): Renamed[] {
  if (takingLines(before.doc).size + takingLines(after.doc).size === 0) return [];
  const [old, now] = [struckOf(before), struckOf(after)];
  const free = new Set(now);
  const out: Renamed[] = [...again].map(([l, s]) => ({ from: s.name, to: l.line }));
  const stood = new Set(again.values());
  const from = [
    ...old.flatMap((s) => (stood.has(s) ? [] : [{ name: s.name, part: s.line.part, kind: s.line.kind, para: s.line.para, words: s.words }])),
    ...((unitIn) => before.lines.flatMap((l) => (nowOf.has(l) ? [] : [{ name: l.line as string, part: l.part, kind: l.kind, para: l.para, words: unitIn(l)?.words ?? "" }])))(unitsBy(before)),
  ];
  for (const isById of [true, false])
    for (const x of from) {
      if (isById && x.para === null) continue;
      const s = [...free].find((o) => o.line.part === x.part && o.line.kind === x.kind && (isById ? o.line.para === x.para : o.words === x.words));
      if (s === undefined || out.some((r) => r.from === x.name)) continue;
      free.delete(s);
      out.push({ from: x.name, to: s.name });
    }
  return out.filter((r) => r.from !== r.to);
}
