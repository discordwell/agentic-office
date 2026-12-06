// What a duplicated slide took with it, read from what the write did: the parts the batch added that the copy's
// slide part reaches through its relationships, one step and then the next, so a chart copied with its own data and
// workbook, a notes slide and any other part are each said, and nothing the write did not copy is.
import type { PartName } from "@agentic-office/types";
import { relationshipsOf } from "../../core/opc/index.ts";
import type { DeckState } from "../../core/pieces/index.ts";

const plural = (n: number, one: string): string => `${n} ${one}${n === 1 ? "" : "s"}`;

/** The new parts the copy's slide part reaches, nearest first. */
function reached(next: DeckState, slide: PartName, fresh: ReadonlySet<string>): PartName[] {
  const out: PartName[] = [];
  const walk = (from: PartName, depth: number): void => {
    for (const r of relationshipsOf(next.doc, from))
      if (r.part !== null && r.part !== slide && fresh.has(r.part) && !out.includes(r.part)) {
        out.push(r.part);
        if (depth < 2) walk(r.part, depth + 1);
      }
  };
  walk(slide, 0);
  return out;
}

/** "its notes slide", "1 chart with its own data (/ppt/charts/chart2.xml, …)": the parts the copy took. */
export function copiedWith(
  next: DeckState,
  slide: PartName,
  newParts: readonly PartName[],
): string[] {
  const parts = reached(next, slide, new Set(newParts));
  const of = (re: RegExp): PartName[] => parts.filter((p) => re.test(p));
  const notes = of(/\/notesSlides\//u);
  const charts = of(/\/charts\/chart[^/]*\.xml$/u);
  const books = of(/\/embeddings\//u);
  const known = new Set([...notes, ...charts, ...books]);
  const rest = parts.filter((p) => !known.has(p) && !/\/charts\/(colors|style)/u.test(p));
  const chartWords =
    charts.length === 0
      ? []
      : [
          `${plural(charts.length, "chart")} with its own copy of the data${books.length === 0 ? "" : " and workbook"} (${[...charts, ...books].join(", ")})`,
        ];
  return [
    ...(notes.length === 0 ? [] : ["its notes slide"]),
    ...chartWords,
    ...(rest.length === 0 ? [] : [`${plural(rest.length, "other part")} (${rest.join(", ")})`]),
  ];
}
