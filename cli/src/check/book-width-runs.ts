// Where a line asks for the width of a column that stands inside a run of the file's list of widths: openpyxl keeps the
// run under its first column alone, and writes the one a script sets a second time, which Excel does not open
// (service/ao/check/book-column-runs.ts). Said beside the width, as whoever does as the line says would meet it then.
import { columnRuns, listed, runEnded, runName, widthsAgain, type BookRead, type Finding } from "@agentic-office/service/ao/check";
import type { SheetModel } from "@agentic-office/service/core/sml";
import { columnNumber } from "@agentic-office/types";
import { ofLibreOffice, takenAsOn } from "@agentic-office/service/ao/found";

/** "make columns A and G 25 wide", "set that width on F", "Set width 20 on B", "Set the width of column A to 60, E to 30". */
const ASKS = [/\bmake columns? (.+?) wide\b/giu, /\bwidth(?: [\d.]+)? on ([A-Z]{1,3})\b/gu, /\bSet the width of column (.+?)(?=, and |, or |$)/gu];

const columnsAsked = (words: string): number[] =>
  ASKS.flatMap((r) => [...words.matchAll(r)].flatMap(([, cols = ""]) => (cols.match(/\b[A-Z]{1,3}\b/gu) ?? []).map(columnNumber)));

/** How a script ends each run of the sheet that has one of these columns behind its first; not where it stands twice already, which has a line of its own. */
function endings({ doc }: BookRead, sheet: SheetModel, asked: readonly number[]): { readonly run: string; readonly end: string; readonly again: readonly string[] }[] {
  const runs = columnRuns(doc, sheet);
  return runs.flatMap((run) => {
    const own = asked.filter((c) => c > run.first && c <= run.last && !runs.some((r) => r !== run && r.first <= c && c <= r.last));
    if (own.length === 0) return [];
    const next = Math.min(...own);
    const others = Array.from({ length: run.last - next }, (_, i) => next + 1 + i).filter((c) => !own.includes(c));
    return [{ run: runName(run), end: `\`${runEnded(run, next)}\``, again: widthsAgain(run, others) }];
  });
}

/** The findings, with what a script has to do first beside each width that it would write twice; as they are for a file that neither openpyxl saved nor LibreOffice, which a script has work out its formulas. */
export function runsFirst(now: BookRead, found: readonly Finding[]): Finding[] {
  if (!takenAsOn(now.doc) && !ofLibreOffice(now.doc)) return [...found];
  return found.map((f) => {
    const asked = columnsAsked(f.fix);
    const on = asked.length === 0 ? [] : now.model.sheets.filter((s) => [f.at, f.fix].some((w) => w.includes(`"${s.name}"`)));
    const all = on.flatMap((s) => endings(now, s, asked));
    const runs = [...new Map(all.map((e) => [`${e.run} ${e.end}`, e])).values()];
    if (runs.length === 0) return f;
    const [is, them] = runs.length === 1 ? ["is one entry", "it"] : ["are one entry each", "them"];
    const again = runs.flatMap((r) => r.again);
    return { ...f, fix: `${f.fix}. In openpyxl ${listed(runs.map((r) => r.run))} ${is} in the list of widths: end ${them} first (${runs.map((r) => r.end).join(", ")})${again.length === 0 ? "" : ` and set ${listed(again)} again`}, or a column stands there twice and Excel does not open the file` };
  });
}
