// A save's sort lines go last, once every other line is written: the rows the save adds are sorted with the rest, and
// every other line names its cells as the folder showed them. A sheet that keeps a line the save could not write waits
// with its sort, as that line names a row by its number. A sort not made is kept at the end of its sheet's file.
import {
  linesMoved,
  mapped,
  nowNamed,
  sortedSaid,
  sortFound,
  unvalued,
  whyNot,
  type Problem,
  type SheetEdit,
  type SortLine,
} from "@agentic-office/service/ao/xlsx";
import { formatA1 } from "@agentic-office/types";
import { readHost } from "@agentic-office/host/state";
import { NOTHING } from "./copies-first.ts";
import { sheetPath, type WorkbookLayout } from "./layout.ts";
import type { Sent } from "./send.ts";
import { turned, type Turn, type Turned } from "./turned.ts";

export interface Last {
  readonly after: Turned["after"];
  /** The sorts made, and those that asked for the order the rows had. */
  readonly sent: Sent;
  readonly problems: readonly Problem[];
  /** What each sort did, for the receipt. */
  readonly said: readonly string[];
  /** The sort lines not made, by the path of their sheet's file now: each as the rows are numbered now, and as written. */
  readonly kept: ReadonlyMap<string, readonly Kept[]>;
}
interface Kept {
  readonly now: string;
  readonly was: string;
}

type Sort = Extract<SheetEdit, { kind: "sort" }>;

/** The sheet whose `## ` heading a line of format.md or charts.md stands under; null for none. */
function sheetOver(text: string, line: number): string | null {
  const heads = text.split("\n").slice(0, line).flatMap((l) => /^## ([^:]+)$/u.exec(l.trimEnd())?.[1] ?? []);
  return heads.at(-1) ?? null;
}

/** Whether the save left a line unwritten that names a row of the sheet. */
function unwritten(sheet: string, turn: Turn, t: Turned, problems: readonly Problem[]): boolean {
  const ofSheet = (e: SheetEdit): boolean => e.kind !== "tab" && e.sheet === sheet;
  const names = (p: Problem): boolean => {
    if (p.file === sheetPath(sheet)) return true;
    if (p.line === null || (p.file !== "format.md" && p.file !== "charts.md")) return false;
    return (sheetOver(turn.wrote(p.file) ?? "", p.line) ?? sheet) === sheet;
  };
  return problems.some(names) || t.sent.refused.some((r) => ofSheet(r.edit)) || t.cut.edits.some(ofSheet);
}

/** The line's rows and columns as the save's inserts and deletes left them; new rows right under its last are of the list too. */
function rowsNow({ ask, sheet }: SortLine, written: readonly SheetEdit[]): SortLine["ask"] {
  if (ask.rows === null) return ask;
  const moves = linesMoved(written, sheet);
  const col = (n: number): number => mapped(n, "cols", moves) ?? n;
  const [first, last] = ask.rows;
  let [top, next] = [first, last + 1];
  while (top < last && mapped(top, "rows", moves) === null) top++;
  while (next > top + 1 && mapped(next, "rows", moves) === null) next--;
  const under = mapped(next, "rows", moves) ?? next;
  return {
    ...ask,
    rows: [mapped(top, "rows", moves) ?? top, next === last + 1 ? under - 1 : under],
    cols: ask.cols === null ? null : [col(ask.cols[0]), col(ask.cols[1])],
  };
}

function lineOf({ rows, cols, by }: SortLine["ask"]): string {
  if (rows === null) return `sort by ${by}`;
  const [top, bottom] = rows;
  const what = cols === null ? `rows ${top} to ${bottom}` : formatA1({ top, bottom, left: cols[0], right: cols[1] }, null);
  return `sort ${what} by ${by}`;
}

const overlaps = (a: Sort["op"], b: Sort["op"]): boolean =>
  a.sheet === b.sheet &&
  a.rows[0] <= b.rows[1] && b.rows[0] <= a.rows[1] &&
  a.cols[0] <= b.cols[1] && b.cols[0] <= a.cols[1];

/** A sort's call as one that changed no cell of its own, for the receipt, which names what it did under its heading. */
const quiet = (sent: Sent): Sent["applied"] =>
  sent.applied.map(({ edits, result }) => ({
    edits,
    result: { ...result, cells: [], structure: [], layout: [], charts: [], notes: [], departures: { added: [], fixed: [] } },
  }));

const WAITS = "it waits until every other line of its sheet is written, as those name rows by their numbers: fix them and save again";

/** The sorts made on the file as `t` left it; `problems`: the save's lines no edit was read from, or that wait. */
export async function sortsLast(
  turn: Turn,
  t: Turned,
  lines: readonly SortLine[],
  problems: readonly Problem[],
): Promise<Last> {
  const { layout } = t.after;
  const written = t.sent.applied.flatMap((a) => a.edits);
  const named = nowNamed(turn.now.model, layout.model);
  const left: Problem[] = [];
  const kept = new Map<string, Kept[]>();
  const sorts: Sort[] = [];
  const stays = (l: SortLine, why: string): void => {
    const path = sheetPath(named(l.sheet));
    const file = kept.get(path);
    const line = { now: lineOf(rowsNow(l, written)), was: l.from.after };
    if (file === undefined) kept.set(path, [line]);
    else file.push(line);
    left.push({ file: l.from.file, line: l.from.lines[0] ?? null, text: l.from.after, why: `${why}. The line stays at the end of the sheet's file` });
  };
  for (const l of lines) {
    const sheet = layout.model.sheets.find((s) => s.name === named(l.sheet));
    if (sheet === undefined) continue;
    if (unwritten(l.sheet, turn, t, problems)) {
      stays(l, WAITS);
      continue;
    }
    const found = sortFound(layout.model, sheet.key, rowsNow(l, written));
    if ("why" in found) stays(l, found.why);
    else if (sorts.some((s) => overlaps(s.op, found.op)))
      stays(l, "another line sorts those rows: write one line with both columns, as `sort by Boat, then Day`");
    else sorts.push({ kind: "sort", sheet: sheet.name, op: found.op, from: l.from });
  }
  const none = { after: t.after, sent: NOTHING, problems: left, said: [], kept };
  if (sorts.length === 0) return none;
  const h = readHost(turn.p) ?? turn.h;
  const base = { ...turn.base, version: t.after.version };
  const s = await turned({ ...turn, h, base, now: layout }, sorts);
  const line = (e: SheetEdit): SortLine | undefined => lines.find((l) => l.from === e.from);
  for (const r of s.sent.refused) {
    const l = line(r.edit);
    if (l !== undefined) stays(l, whyNot(r.reason));
  }
  for (const e of s.cut.edits) {
    const l = line(e);
    if (l !== undefined) stays(l, `ao answers within ${s.cut.seconds} s and its time ran out first: a save again sorts them`);
  }
  const made = s.sent.applied.flatMap(({ edits, result }) =>
    result.structure.flatMap(({ sorted }) => {
      const e = edits.find((x): x is Sort => x.kind === "sort" && x.op.sheet === sorted?.sheet && x.op.rows[0] === sorted.first);
      return sorted === undefined || e === undefined
        ? []
        : [{ before: layout.model, after: s.after.layout.model, op: e.op, rows: sorted }];
    }),
  );
  const said = sortedSaid(made);
  const [held, holds] = [unvalued(layout.model), unvalued(s.after.layout.model)];
  if (holds.count > held.count)
    said.push(`${holds.count - held.count} more formula cells hold no stored value, as ao does not work them out for the new order: ${holds.areas.slice(0, 6).join(", ")}; Excel does when it opens the file`);
  return { after: s.after, sent: { ...s.sent, applied: quiet(s.sent), refused: [] }, problems: left, said, kept };
}

/** The files the folder keeps, with each sort line not made at the end of its sheet's, where the file has it no more. */
export function withSorts(
  files: ReadonlyMap<string, string>,
  last: Last | null,
  laid: WorkbookLayout,
): ReadonlyMap<string, string> {
  if (last === null || last.kept.size === 0) return files;
  const out = new Map(files);
  for (const [path, lines] of last.kept) {
    const text = out.get(path) ?? laid.files.get(path)?.text;
    if (text === undefined) continue;
    const has = new Set(text.split("\n").map((l) => l.trim()));
    const add = lines.filter((l) => !has.has(l.was)).map((l) => l.now);
    if (add.length > 0) out.set(path, `${text.replace(/\n*$/u, "")}\n\n${add.join("\n")}\n`);
  }
  return out;
}
