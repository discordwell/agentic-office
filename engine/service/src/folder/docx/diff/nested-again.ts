// The lines of a table in a cell typed again without their anchors, as in a text an agent wrote out anew: they are that
// table's lines again, as a save makes no table in a cell. Its line goes to the table the most rows are the same of,
// or alike (rows-alike.ts); the rows pair in turn where there are as many as the table has.
import type { FolderLine } from "@agentic-office/contracts/folder";
import type { AnchorId } from "@agentic-office/types";
import { type Anchored, type BaseEntry, type BaseView, groupOf } from "./base.ts";
import { alikeInOrder } from "./rows-alike.ts";

type Lines = ReadonlyMap<string, readonly FolderLine[]>;

interface Table {
  readonly group: string;
  readonly line: BaseEntry;
  readonly rows: readonly BaseEntry[];
}

/** The tables in cells that no line of the agent's names, nor any row of theirs. */
function missingTables(view: BaseView, now: Lines): Table[] {
  const held = new Set([...now.values()].flat().flatMap((l) => (l.kind === "attach" ? [] : [l.anchor])));
  return [...view.groups].flatMap(([group, entries]) =>
    entries.flatMap((line) => {
      if (line.line.kind !== "fixed" || line.line.nested !== true || held.has(line.anchor)) return [];
      const rows = entries.filter((r) => r.block.kind === "row" && r.block.table === line.anchor);
      return rows.some((r) => held.has(r.anchor)) ? [] : [{ group, line, rows }];
    }),
  );
}

const isTyped = (l: FolderLine | undefined): l is Anchored =>
  l !== undefined && l.kind !== "attach" && l.anchor === "new" && l.kind !== "block" && l.nested === true;

/** Where the table in a cell whose line is at `k` ends: after its rows and the ↳ lines under them. */
function endOf(lines: readonly FolderLine[], k: number): number {
  let end = k + 1;
  for (; end < lines.length; end++) {
    const l = lines[end] as FolderLine;
    if (l.kind !== "attach" && !(isTyped(l) && l.kind === "row")) break;
  }
  return end;
}

/** The anchors the lines `run`, a table's own first, take from the one of `left` they are most like; it is taken out. */
function anchorsOf(run: readonly Anchored[], left: Table[]): Map<Anchored, AnchorId> {
  const [head, ...rows] = run;
  const scored = left.map((t) => ({ t, pairs: alikeInOrder(rows, t.rows.map((r) => r.line)) }));
  const best = scored.sort((x, y) => y.pairs.size - x.pairs.size)[0];
  const given = new Map<Anchored, AnchorId>();
  if (head === undefined || best === undefined || best.pairs.size === 0) return given;
  left.splice(left.indexOf(best.t), 1);
  given.set(head, best.t.line.anchor);
  const whole = rows.length === best.t.rows.length;
  rows.forEach((row, k) => {
    const had = best.t.rows[whole ? k : (best.pairs.get(k) ?? -1)];
    if (had !== undefined) given.set(row, had.anchor);
  });
  return given;
}

/** The lines with the anchors of the tables in cells given back. */
export function nestedLinesBack(view: BaseView, now: Lines): Lines {
  const missing = missingTables(view, now);
  if (missing.length === 0) return now;
  const back = (path: string, lines: readonly FolderLine[]): readonly FolderLine[] => {
    const left = missing.filter((t) => t.group === groupOf(path));
    const given = new Map<FolderLine, AnchorId>();
    lines.forEach((l, k) => {
      if (!isTyped(l) || l.kind !== "fixed") return;
      const run = lines.slice(k, endOf(lines, k)).filter(isTyped);
      for (const [line, a] of anchorsOf(run, left)) given.set(line, a);
    });
    return lines.map((l) => {
      const anchor = given.get(l);
      return anchor === undefined || l.kind === "attach" ? l : { ...l, anchor };
    });
  };
  return new Map([...now].map(([path, lines]) => [path, back(path, lines)]));
}
