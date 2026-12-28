// Which sheet of a newer workbook each of an older one's is: the one of its name, but where that is a new one and its own
// goes by another name; then the one the file numbers alike; then one that holds what it held.
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { rowLines } from "./signs.ts";

const nameOf = (s: SheetModel): string => s.name.toLowerCase();

/** How much of what the fuller of two sheets holds stands in both, wherever it stands, or `ofOld` of what the older one does; 1 for two empty ones. */
function likeness(a: SheetModel, b: SheetModel, ofOld = false): number {
  if (a.cells === b.cells) return 1;
  const bag = new Map<string, number>();
  let [had, has, both] = [0, 0, 0];
  for (const l of rowLines(a))
    for (const s of l.signs) {
      had++;
      bag.set(s, (bag.get(s) ?? 0) + 1);
    }
  for (const l of rowLines(b))
    for (const s of l.signs) {
      has++;
      const n = bag.get(s) ?? 0;
      if (n === 0) continue;
      both++;
      bag.set(s, n - 1);
    }
  const all = ofOld ? had : Math.max(had, has);
  return all === 0 ? 1 : both / all;
}

/** By how much more a sheet of another name must hold what one held than the sheet of its name does. */
const CLEARLY = 0.2;
/** From which likeness on a sheet of another name is the same one, renamed. */
const RENAMED = 0.5;

/** From which share of what it held on a sheet of another name, which the file numbers alike, is the same one. */
const NUMBERED = 0.25;

/** Each sheet of `old` with the one it is in `now`. */
export function pairSheets(old: WorkbookModel, now: WorkbookModel): Map<SheetModel, SheetModel> {
  const out = new Map<SheetModel, SheetModel>();
  const taken = new Set<SheetModel>();
  const pair = (a: SheetModel, b: SheetModel | undefined): void => {
    if (b === undefined || out.has(a) || taken.has(b)) return;
    out.set(a, b);
    taken.add(b);
  };
  const named = (a: SheetModel): SheetModel | undefined => now.sheets.find((b) => nameOf(b) === nameOf(a));
  const numbered = (a: SheetModel): SheetModel | undefined => now.sheets.find((b) => b.key === a.key && b.kind === a.kind);
  for (const a of old.sheets) {
    const [name, key] = [named(a), numbered(a)];
    if (name === undefined || key === undefined || name === key) continue;
    if (a.used !== null && likeness(a, key) > Math.max(RENAMED, likeness(a, name) + CLEARLY)) pair(a, key);
  }
  for (const a of old.sheets) pair(a, named(a));
  for (const a of old.sheets) {
    const key = out.has(a) ? undefined : numbered(a);
    if (key === undefined || taken.has(key)) continue;
    const kept = likeness(a, key, true);
    // Of a small one half of the columns may be gone, where no other sheet, as a copy of it, holds clearly more of it.
    if (kept >= RENAMED || (kept >= NUMBERED && now.sheets.every((b) => b === key || taken.has(b) || likeness(a, b, true) < kept + CLEARLY))) pair(a, key);
  }
  const free = now.sheets.filter((b) => !taken.has(b));
  for (const a of old.sheets) {
    if (out.has(a) || free.length === 0) continue;
    const [best] = free
      .filter((b) => !taken.has(b) && b.kind === a.kind && (a.used !== null || b.used === null))
      .map((b) => ({ b, s: likeness(a, b) }))
      .sort((x, y) => y.s - x.s);
    if (best !== undefined && best.s >= RENAMED && a.used !== null) pair(a, best.b);
  }
  return out;
}
