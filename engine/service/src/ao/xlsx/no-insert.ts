// The lines right under an insert line no save reads, `insert 1 row between 3 and 4`. Each names a cell of the row that
// line was to add by its new number, which until then is the number of a row the folder shows; and a file that gives
// the rows below their new numbers too names each by the number of another. Read alone, such a line would write over
// that row, so it waits with the insert line, and the row keeps what it holds. A line the folder laid out is its own.
import { columnNumber } from "@agentic-office/types";
import type { Problem } from "./edits.ts";
import { asLaidOut } from "./named-twice.ts";
import { keyed, laidOut, lineKey, type Keyed } from "./new-lines.ts";
import type { Parsed } from "./parse.ts";
import { cellKey, rowKey, type SheetLayout } from "./sheet.ts";

type Unread = Extract<Parsed, { kind: "unknown" }>;
const INSERT = /^\s*insert\b/iu;

/** What an insert line no save reads may add, as far as its words say: how many lines, along which axis, and where. */
interface MayAdd {
  readonly line: number;
  readonly cols: boolean;
  readonly count: number;
  /** The lines its words name; none where they name none. */
  readonly places: readonly number[];
}

function mayAdd(p: Unread): MayAdd {
  const text = p.text.split(" · ")[0] ?? "";
  const cols = /\bcol/iu.test(text);
  const numbers = [...text.matchAll(/\b\d+\b/gu)].map((m) => Number(m[0]));
  const letters = [...text.matchAll(/\b[A-Z]{1,3}\b/gu)].map((m) => columnNumber(m[0]));
  const counted = cols ? numbers.length > 0 : numbers.length > 1;
  const places = cols ? letters : counted ? numbers.slice(1) : numbers;
  return { line: p.line, cols, count: counted ? (numbers[0] ?? 1) : 1, places };
}

/** Whether a line names a line the insert line may add. */
function namesOne(p: Keyed, { cols, count, places }: MayAdd): boolean {
  if (places.length === 0) return true;
  if (p.kind === "row" && cols) return false;
  const [row, col] = p.kind === "range" ? [p.area.top, p.area.left] : [p.row, p.kind === "row" ? 0 : p.col];
  const n = cols ? col : row;
  return places.some((at) => n >= at && n <= at + count);
}

/** Whether a line says of its row what the folder shows in the row the insert line would push down to that number. */
function pushedDown(p: Keyed, { cols, count }: MayAdd, base: SheetLayout): boolean {
  if (cols) return false;
  if (p.kind === "cell") return laidOut({ ...p, row: p.row - count, key: cellKey(p.row - count, p.col) }, base);
  if (p.kind !== "row") return false;
  const label = (row: number): string | undefined => {
    const e = base.entries.get(rowKey(row));
    return e?.kind === "row" ? e.cells.find((t) => t !== "") : undefined;
  };
  const mine = p.cells.find((t) => t !== "");
  return mine !== undefined && mine === label(p.row - count) && mine !== label(p.row);
}

/**
 * The file's lines without those that wait with an insert line no save reads, the folder's own line in the place of one
 * that is the only line for its cells; and what the receipt says of each.
 */
export function underNoInsert(
  path: string,
  parsed: readonly Parsed[],
  base: SheetLayout,
  lines: readonly string[],
): { readonly parsed: readonly Parsed[]; readonly problems: readonly Problem[] } {
  if (!parsed.some((p) => p.kind === "unknown" && INSERT.test(p.text))) return { parsed, problems: [] };
  const times = new Map<string, number>();
  for (const p of parsed) if (keyed(p)) times.set(lineKey(p), (times.get(lineKey(p)) ?? 0) + 1);
  const problems: Problem[] = [];
  let open: MayAdd | null = null;
  const out: Parsed[] = [];
  for (const p of parsed) {
    if (p.kind === "unknown") open = INSERT.test(p.text) ? mayAdd(p) : null;
    const waits: boolean =
      open !== null && keyed(p) && !laidOut(p, base) && (namesOne(p, open) || pushedDown(p, open, base));
    if (open === null || !keyed(p) || !waits) {
      if (keyed(p)) open = null;
      out.push(p);
      continue;
    }
    const why = `it stands under line ${open.line}, an insert line no save reads, so it may be of the ${open.cols ? "column" : "row"} that line was to add: put the insert line right, or write both again`;
    const text = (lines[p.line - 1] ?? "").trim();
    problems.push({ file: path, line: p.line, text, why, whole: true, anew: true, under: open.line });
    const e = times.get(lineKey(p)) === 1 ? base.entries.get(lineKey(p)) : undefined;
    if (e !== undefined) out.push({ ...asLaidOut(e), line: p.line });
  }
  return { parsed: out, problems };
}
