// A workbook's chart that draws nothing, or a series of it that does: the cells it names are gone, hold words or nothing,
// or stand in hidden rows, which a chart leaves out. Nothing is said where a cell may still come to a figure: a formula
// with no value stored is the workbook's own line.
import { cut, listed } from "@agentic-office/service/ao/check";
import { heldBy, leavesHidden, type ChartRead, type ChartSeries, type HeldBy } from "@agentic-office/service/core/charts";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import type { XmlTokens } from "@agentic-office/service/core/xml";
import type { ChartFault } from "@agentic-office/service/ao/found";

export const DRAWS_NOTHING = "draws nothing";
export const SERIES_NOTHING = "series nothing";

type Said = Pick<ChartFault, "what" | "seen" | "fix" | "rank">;

const plain = (ref: string): string => ref.replace(/\$/gu, "");
/** A figure somebody typed as words: "310 t", "£1,200". */
const FIGURE = /^(?:[A-Z]{3} ?|[^\p{L}\d]{1,3})?\d/u;
const POINT = "Point it at the cells that hold its figures";

interface Read {
  readonly ref: string;
  readonly name: string;
  readonly held: HeldBy | "gone";
}

const called = (s: ChartSeries, i: number): string => (s.name?.text.trim() ? `"${cut(s.name.text)}"` : `series ${i + 1}`);

/** Why cells give a chart nothing to draw; null where they give it something, or may. */
function whyNone({ ref, held }: Read, hides: boolean): Pick<Said, "seen" | "fix"> | null {
  if (held === "gone") return { seen: `${plain(ref)} is no longer there`, fix: POINT };
  if (held.unknown > 0) return null;
  if (held.figures > 0)
    return hides && held.hidden === held.figures
      ? { seen: `${plain(ref)} stands in hidden rows or columns, which a chart leaves out`, fix: "Show them, or keep those figures on a sheet that is hidden whole" }
      : null;
  const [word] = held.words;
  if (word === undefined) return { seen: `${plain(ref)} is empty`, fix: POINT };
  return { seen: `${plain(ref)} holds words, not numbers ("${cut(word)}")`, fix: held.words.every((w) => FIGURE.test(w)) ? "Store them as numbers, the unit in the heading or the number format" : POINT };
}

export function drawsNothing(t: XmlTokens, read: ChartRead, book: WorkbookModel): Said | null {
  const series = read.series.map((s, i): Read | null => {
    const held = s.values.ref === null || s.values.literal ? null : heldBy(book, s.values.ref);
    return held === null ? null : { ref: s.values.ref ?? "", name: called(s, i), held };
  });
  const hides = leavesHidden(t);
  const none = series.flatMap((s) => {
    const why = s === null ? null : whyNone(s, hides);
    return s === null || why === null ? [] : [{ ...s, why }];
  });
  const [first] = none;
  if (first === undefined) return null;
  if (none.length === series.length) return { what: DRAWS_NOTHING, seen: `it draws nothing: ${first.why.seen}`, fix: first.why.fix, rank: 1 };
  // One series with no figures yet among others is a month to come; one that reads words or cells that are gone is not.
  const wrong = none.filter((s) => s.held === "gone" || s.held.words.length > 0);
  const [bad] = wrong;
  if (bad === undefined) return null;
  return { what: SERIES_NOTHING, seen: `${listed(wrong.map((s) => s.name))} ${wrong.length === 1 ? "draws" : "draw"} nothing: ${bad.why.seen}`, fix: bad.why.fix, rank: 1 };
}
