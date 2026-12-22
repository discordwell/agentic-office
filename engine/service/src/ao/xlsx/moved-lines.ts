// What the rows and columns a workbook save put in and took out moved with them, a line each: where the lines below now
// stand, the formulas, names and charts moved, and what grew or went with them. A save of many says in full the first,
// the first on each sheet, and each that did more than move the lines below it, and counts the rest by sheet.
import type { SheetApplied, StructureFact } from "@agentic-office/contracts";
import type { WorkbookModel } from "../../core/sml/index.ts";
import { formatA1, parseA1 } from "@agentic-office/types";

/** More than LISTED lines are told by the first FIRST and a count. */
const LISTED = 30;
const FIRST = 12;

const counted = (n: number, one: string, many: string): string[] =>
  n === 0 ? [] : [`${n} ${n === 1 ? one : many}`];

const BETWEEN =
  /^((?:'(?:[^']|'')*'|[^'\s!]+)![A-Z]+\d+(?::[A-Z]+\d+)?) (?:takes|take|left empty)\b/u;

/**
 * Whether an insert's fact on its new cells between two formulas ("Sheet1!E5 takes the formula of E4 and E6") still
 * holds: a later call of the save that wrote one of them, as a new row's line does, has the last word.
 */
function standing(fact: string, call: number, wrote: ReadonlyMap<string, number>): boolean {
  const m = BETWEEN.exec(fact);
  const p = m === null ? null : parseA1(m[1] ?? "");
  if (p?.ok !== true) return true;
  for (let row = p.range.top; row <= p.range.bottom; row++) {
    const at = formatA1({ ...p.range, top: row, bottom: row }, p.sheet ?? null);
    if ((wrote.get(at) ?? -1) > call) return false;
  }
  return true;
}

/** An insert's fact that its rows are in no total: the save names every such row, once all its calls are made (left-out.ts). */
const NO_TOTAL = /^rows? .* in no total: /u;

/** The facts of an insert that say more than where its new rows took their looks from. */
const saysMore = (s: StructureFact, facts: readonly string[]): boolean =>
  s.widened.length > 0 || s.removed.length > 0 || facts.some((f) => !f.startsWith("classes from"));

interface MovedLine {
  readonly text: string;
  /** The sheet it is on, and whether it says no more than where its lines went. */
  readonly sheet: string;
  readonly plain: boolean;
}

function lineOf(s: StructureFact, facts: readonly string[], sheets: readonly string[]): MovedLine {
  const r = s.rewritten;
  const moved = [
    ...counted(r.formulas, "formula", "formulas"),
    ...counted(r.names, "name", "names"),
    ...counted(r.tables, "table", "tables"),
    ...counted(r.ranges, "range of formats, lists or filters", "ranges of formats, lists and filters"),
    ...counted(r.keptParts, "chart or other part", "charts and other parts"),
  ];
  const widened = s.widened.map(
    (w) => `${w.at.replace(/^name _xlnm\.Print_Area$/u, "the print area")} to ${w.to}`,
  );
  const text = [
    `${s.what}: ${s.moved}`,
    ...(moved.length === 0 ? [] : [`moved with it: ${moved.join(", ")}`]),
    ...(widened.length === 0
      ? []
      : [
          `grown to take the rows: ${widened.slice(0, 8).join(", ")}${widened.length > 8 ? ` and ${widened.length - 8} more` : ""}`,
        ]),
    ...(s.removed.length === 0 ? [] : [`gone with it: ${s.removed.join(", ")}`]),
    // The sheet session says "classes" for the looks a new row copies; the folder says looks.
    ...facts.map((f) => f.replace(/^classes from/u, "looks from")),
  ].join("; ");
  const on = sheets.filter((n) => s.what.startsWith(`${n} `)).sort((a, b) => b.length - a.length)[0] ?? "";
  return { text, sheet: on, plain: !saysMore(s, facts) };
}

/** `29 on each of 10 sheets`, or `40 on Shed 1, 12 on Shed 2`. */
function bySheet(lines: readonly MovedLine[]): string {
  const counts = [...Map.groupBy(lines, (l) => l.sheet)].map(([sheet, all]) => ({ sheet, n: all.length }));
  const n = counts[0]?.n ?? 0;
  return counts.length > 3 && counts.every((c) => c.n === n)
    ? `${n} on each of ${counts.length} sheets`
    : counts.map((c) => `${c.n} on ${c.sheet}`).join(", ");
}

/** The line of each insert and delete the calls made; `wrote`: each cell's last writer among them. */
export function movedLines(
  applied: readonly SheetApplied[],
  after: WorkbookModel,
  wrote: ReadonlyMap<string, number>,
): string[] {
  const sheets = after.sheets.map((s) => s.name);
  const all = applied.flatMap((a, call) =>
    a.structure
      .filter((s) => s.copied !== true)
      .map((s) => lineOf(s, s.facts.filter((f) => standing(f, call, wrote) && !NO_TOTAL.test(f)), sheets)),
  );
  if (all.length <= LISTED) return all.map((l) => l.text);
  const plain = all.filter((l) => l.plain);
  const firsts = new Set([...plain.slice(0, FIRST), ...[...Map.groupBy(plain, (l) => l.sheet).values()].flatMap((x) => x.slice(0, 1))]);
  const more = plain.filter((l) => !firsts.has(l));
  return [
    ...all.filter((l) => !l.plain || firsts.has(l)).map((l) => l.text),
    ...(more.length === 0
      ? []
      : [`and ${more.length} more, each of which moved the lines below it and nothing else, as the sheets' files now number them: ${bySheet(more)}`]),
  ];
}
