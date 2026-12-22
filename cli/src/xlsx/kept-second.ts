// The lines a save did not write because another line of the file writes what they name: a second line for a row or a
// cell, and a list typed beside another's rows whose cells clash with it. Each has that other line's name in the new
// layout, and put in its place the next save would write it over what stands there. So a row line goes last, under the
// heading it was typed under, and a line of a cell or a note right after the one read; where the layout has no line of
// that name to be the first, the next save would write it, so the folder does not hold it and the receipt quotes it.
import {
  besideText,
  blockOf,
  headingArea,
  headingLine,
  keptAt,
  keyed,
  lineKey,
  mapped,
  parseSheet,
  rowKey,
  type Headed,
  type Keyed,
  type Parsed,
  type SheetEdit,
  type Unwritten,
} from "@agentic-office/service/ao/xlsx";
import type { Wrote } from "./kept-new.ts";

export interface Seconds {
  /** Every such line of the agent's file. */
  readonly lines: ReadonlySet<number>;
  /** Those the folder holds. */
  readonly kept: ReadonlySet<number>;
  /** The lines that stand right after the line of their key. */
  readonly after: ReadonlyMap<string, readonly string[]>;
  /** The row lines, each run under its heading. */
  readonly end: readonly string[];
}

/** The area and header row of a heading where the save's inserts and deletes left them; null where one took an end. */
export function headedNow(h: Headed | undefined, made: readonly SheetEdit[]): Headed | null {
  if (h === undefined) return null;
  const [top, bottom] = [mapped(h.top, "rows", made), mapped(h.bottom, "rows", made)];
  const [left, right] = [mapped(h.left, "cols", made), mapped(h.right, "cols", made)];
  if (top === null || bottom === null || left === null || right === null) return null;
  return { top, bottom, left, right, header: h.header === null ? null : mapped(h.header, "rows", made) };
}

/** The nearest heading above a line of the file. */
function headOver(parsed: readonly Parsed[], line: number): Headed | undefined {
  const p = parsed.findLast((x) => x.line < line && headingArea(x) !== null);
  return p === undefined ? undefined : (headingArea(p) ?? undefined);
}

/** The lines of `w` the save read as a second line for what another writes; `lists`: those typed beside others. */
export function secondsKept(w: Wrote, lists: readonly Unwritten[]): Seconds {
  const mine = w.problems.filter((x) => x.file === w.path && x.second === true);
  const lines = new Set(mine.flatMap((x) => [...(x.line === null ? [] : [x.line]), ...(x.also ?? [])]));
  const [kept, after, end] = [new Set<number>(), new Map<string, string[]>(), [] as string[]];
  let under = "";
  const beside = new Map(lists.flatMap((x) => x.lines.map((l) => [l.p.line, l] as const)));
  for (const line of [...lines].toSorted((a, b) => a - b)) {
    const l = beside.get(line);
    const p: Parsed | undefined =
      l === undefined ? w.parsed.find((x) => x.line === line) : { kind: "row", line, row: l.row, cells: [] };
    if (p === undefined || !keyed(p)) continue;
    const text = l === undefined ? (w.lines[line - 1] ?? "") : besideText(l, w.lines);
    const there = keptAt(text, p, w.fills.get(line), w.made, w.sheet);
    const q = there === null ? undefined : parseSheet(there)[0];
    if (there === null || q === undefined || !keyed(q)) continue;
    const key = lineKey(q);
    if (w.laid.entries.get(key)?.kind !== q.kind) continue;
    kept.add(line);
    if (q.kind !== "row") {
      after.set(key, [...(after.get(key) ?? []), there]);
      continue;
    }
    const head = headedNow(l?.head ?? headOver(w.parsed, line), w.made) ?? blockOf(w.laid.blocks, q.row);
    const heading = head === undefined ? "" : headingLine(head);
    if (heading !== under) end.push(heading);
    under = heading;
    end.push(there);
  }
  return { lines, kept, after, end };
}

/** Whether the save left the cell of a list's line unwritten: one a problem names, or any where one names none. */
export function cellsUnwritten(w: Wrote): (p: Keyed) => boolean {
  const out = new Map<number, Set<string>>();
  const note = (line: number, at: string): void => void out.set(line, (out.get(line) ?? new Set()).add(at));
  for (const x of w.problems)
    if (x.file === w.path && x.line !== null && x.anew !== true) note(x.line, /^([A-Z]{1,3}\d+): /u.exec(x.text)?.[1] ?? "");
  for (const { edit: e } of w.refused)
    if (e.from.file === w.path) for (const l of e.from.lines) note(l, e.kind === "set" ? e.at : e.kind === "fill" ? e.range : "");
  return (p) => {
    const at = out.get(p.line);
    return at !== undefined && (at.has("") || at.has(lineKey(p)));
  };
}
