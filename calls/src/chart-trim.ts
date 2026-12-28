// The edit { chart, trim: true }: the workbook behind a chart keeps only what the chart is drawn from. The other edits of
// the call are made first, by what makes them in a Word file or a deck; then the workbooks of the file they give are
// trimmed, so that a name which goes out of a chart in the same call goes out of its workbook too.
import type { OpenDocument } from "@agentic-office/contracts";
import { savePackage } from "@agentic-office/service/core";
import { chartTrimmed } from "@agentic-office/service/core/chart-book";
import type { PartName } from "@agentic-office/types";
import type { DeckChanged } from "./deck/types.ts";
import type { ChangeOptions, Edit, Note, Refusal, Refused, WordChanged } from "./types.ts";

/** A chart of a file, by the name that an edit gives it. */
export interface NamedChart {
  readonly id: string;
  readonly line: string;
  readonly part: PartName;
}
type Change<C> = (file: Uint8Array, edits: readonly Edit[], options: ChangeOptions) => Promise<C | Refused>;
type Charts = (file: Uint8Array) => Promise<{ readonly doc: OpenDocument; readonly charts: readonly NamedChart[] } | null>;

const isTrim = (e: unknown): e is { readonly chart: unknown; readonly trim: unknown } => typeof e === "object" && e !== null && "chart" in e && "trim" in e;
const counted = (n: number, one: string): string => `${n} ${one}${n === 1 ? "" : "s"}`;

/** `change` of a format with charts, which trims as well. */
export const trimming = <C extends WordChanged | DeckChanged>(change: Change<C>, chartsIn: Charts): Change<C> => async (file, edits, options) => {
  if (!Array.isArray(edits) || !edits.some(isTrim)) return change(file, edits, options);
  const refused: Refusal[] = [];
  const [trims, places, rest]: [{ edit: number; part: PartName }[], number[], Edit[]] = [[], [], []];
  const here = await chartsIn(file);
  for (const [k, e] of (edits as readonly Edit[]).entries()) {
    if (isTrim(e)) {
      const { trim, ...more } = e;
      const at = here?.charts.find((c) => c.id === e.chart);
      // A file that does not open is refused by the call itself, with why.
      if (trim !== true) refused.push({ edit: k, code: "edit_unread", said: "`trim` is true, and left out where the workbook behind a chart stays whole." });
      else if (at === undefined && here !== null) refused.push({ edit: k, code: "chart_unknown", said: `The file has no chart ${String(e.chart)}.` });
      else if (at !== undefined) trims.push({ edit: k, part: at.part });
      if (Object.keys(more).length < 2) continue;
      places.push(k);
      rest.push(more as Edit);
    } else {
      places.push(k);
      rest.push(e);
    }
  }
  if (refused.length > 0 && options.allOrNothing !== false) return { ok: false, refused };
  const own = (k: number): number => places[k] ?? k;
  const numbered = (r: Refusal): Refusal => (r.edit === null ? r : { ...r, edit: own(r.edit) });
  const made = await change(file, rest, options);
  if (!made.ok) return { ok: false, refused: made.refused.map(numbered) };
  const now = trims.length === 0 ? null : await chartsIn(made.file);
  let doc = now?.doc;
  const notes: Note[] = [];
  const bare = new Set<string>();
  for (const { edit, part } of trims) {
    const line = now?.charts.find((c) => c.part === part)?.line ?? null;
    const done = doc === undefined || line === null ? null : chartTrimmed(doc, part);
    if (done === null) notes.push({ code: "nothing_to_change", line: null, said: `Edit ${edit} changed nothing: the chart is out of the file.` });
    else if (!done.ok) refused.push({ edit, code: done.why === "no_workbook" ? "chart_no_workbook" : "chart_not_trimmed", said: `The workbook behind the chart stays whole: ${done.said}.` });
    else if (done.doc === doc) notes.push({ code: "nothing_to_change", line, said: `Edit ${edit} changed nothing: the workbook behind the chart has only what the chart draws.` });
    else {
      doc = done.doc;
      bare.add(line ?? "");
      const went = [...(done.sheets > 0 ? [counted(done.sheets, "sheet")] : []), ...(done.cells > 0 ? [counted(done.cells, "cell")] : []), ...(done.more ? ["what else it had beside its cells"] : [])];
      notes.push({ code: "chart_trimmed", line, said: `The workbook behind the chart has only what the chart draws: ${went.join(", ").replace(/, ([^,]*)$/u, " and $1")} went out of it.` });
    }
  }
  if (refused.length > 0 && options.allOrNothing !== false) return { ok: false, refused };
  const { changes } = made;
  const renumbered = changes.map((c) => ({ ...c, ...(c.edit === undefined ? {} : { edit: own(c.edit) }), ...("edits" in c && c.edits !== undefined ? { edits: c.edits.map(own) } : {}) }));
  const told = made.notes.filter((n) => n.code !== "in_chart_book" || !bare.has(n.line ?? "")).map((n) => ({ ...n, said: n.said.replace(/^Edit (\d+)/u, (_, k: string) => `Edit ${own(Number(k))}`) }));
  return {
    ...made,
    file: doc === undefined || doc === now?.doc ? made.file : savePackage(doc),
    changes: renumbered,
    notes: [...told, ...notes],
    refused: [...made.refused.map(numbered), ...refused].sort((a, b) => (a.edit ?? -1) - (b.edit ?? -1)),
  };
};
