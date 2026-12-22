// Charts whose series read words among their figures, which Excel draws as 0 (ao/xlsx/chart-texts.ts). A formula whose
// value the file does not hold, as a script leaves it, is worked out first: the empty text it gives is a word too.
import { chartTextsNew, readsUnvalued, type ChartTexts } from "@agentic-office/service/ao/xlsx";
import type { Finding } from "@agentic-office/service/ao/check";
import { chartTextsFault } from "../xlsx/charts-over.ts";
import type { BookLook } from "./parts.ts";

/** What a line chart of #N/A needs besides, which a save of ao writes itself. */
const JOINED = 'For #N/A join its empty cells by a line too (openpyxl: display_blanks = "span"), or LibreOffice draws it as 0';

function finding(x: ChartTexts): Finding {
  const { fix, ...fault } = chartTextsFault(x);
  const joins = x.draws === "line" && x.chart.kind !== "scatter" && fix.includes("NA()");
  return { key: `chart texts ${x.sheet.name} ${x.chart.n} ${x.draws}`, ...fault, fix: joins ? `${fix}. ${JOINED}` : fix };
}

/** The charts that read words among their figures and did not in the old file. */
export async function chartTexts({ was, now, worked }: BookLook): Promise<Finding[]> {
  const written = readsUnvalued(now.model) ? (await worked()).written : [];
  const sheets = new Map(now.model.sheets.map((s) => [s.key, s.cells] as const));
  const values = new Map(
    written.flatMap((w) => {
      const cell = sheets.get(w.at.sheet)?.get(w.at.row, w.at.col);
      return cell === undefined ? [] : [[cell, w.now] as const];
    }),
  );
  return chartTextsNew(was?.model ?? null, now.model, values).map(finding);
}
