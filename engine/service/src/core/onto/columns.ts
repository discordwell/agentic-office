// The columns of a table that both sides changed, laid in one row of columns.
import { elements } from "./tracked.ts";

/** A column of a table that both sides changed, by its place in each; null where a side has it not. */
export interface Column {
  readonly theirs: number | null;
  readonly now: number | null;
}
export function fitting(theirs: ReadonlyMap<number, number>, now: ReadonlyMap<number, number>, twins: ReadonlyMap<number, number>, nT: number, nN: number): Column[] {
  const [inT, inN] = [new Set([...theirs.values(), ...twins.keys()]), new Map([...now].map(([b, n]) => [n, b] as const))];
  const twinOf = new Map([...twins].map(([t, n]) => [n, t] as const));
  // The columns of `now`, less those `theirs` took out, and after each what `theirs` put in there.
  const out: Column[] = Array.from({ length: nN }, (_, k) => ({ now: k, theirs: inN.has(k) ? (theirs.get(inN.get(k) as number) ?? -1) : (twinOf.get(k) ?? null) })).filter((c) => c.theirs !== -1);
  for (let j = 0; j < nT; j++) {
    if (inT.has(j)) continue;
    const before = out.findLastIndex((c) => c.theirs !== null && c.theirs < j);
    out.splice(before + 1, 0, { theirs: j, now: null });
  }
  return out;
}
/** What waits in a cell, or of its look: that is of the cell that has it. */
const WAITS = /<w:(?:ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge)\b[^>]*\/>|<w:(rPrChange|pPrChange|tcPrChange)\b.*?<\/w:\1>/gsu;
/** A cell of the same look with no words. */
export function emptied(cell: string): string {
  const open = /^<[^>]*>/u.exec(cell)?.[0] ?? "<w:tc>";
  const parts = elements(cell.slice(open.length, cell.length - "</w:tc>".length));
  const pPr = /<w:pPr>.*?<\/w:pPr>/su.exec(parts.find((p) => p.startsWith("<w:p")) ?? "")?.[0] ?? "";
  return `<w:tc>${parts.find((p) => p.startsWith("<w:tcPr")) ?? ""}<w:p>${pPr}</w:p></w:tc>`.replace(WAITS, "");
}
