// What a chart's lines show of its look: the size each of its texts draws at, its own or the one it inherits, on its
// `text size:` line, and each series' colour on its series line where it is one colour the folder can name: a theme
// colour (with "darker" or "lighter" where shaded) or six hex digits. A save writes both.
import type { OpenDocument } from "@agentic-office/contracts";
import { chartTextSizes, readChart } from "../../core/charts/index.ts";
import { partXml } from "../../core/opc/index.ts";
import { chartColours } from "../../core/pieces/chart.ts";
import type { PieceModel } from "../../core/pml/index.ts";

export interface ChartLook {
  /** The `text size:` line's value, "title 18 pt · value axis 10 pt"; "" for a chart with no text. */
  readonly sizes: string;
  /** Each shown series' colour, in the order of its lines; null where it has none the folder names. */
  readonly colours: readonly (string | null)[];
}

const NAMED =
  /^(?:[0-9A-F]{6}|[dl]k[12]|lt[12]|tx[12]|bg[12]|accent[1-6]|hlink|folHlink)(?:, (?:darker|lighter))?$/u;

/** A size in points as a line writes it: 18, 10.5, 18.62. */
export const ptText = (sz: number): string => String(Math.round(sz) / 100);

/** A chart piece's look; null for any other piece, or a chart whose part does not read. */
export function chartLookOf(doc: OpenDocument, p: PieceModel): ChartLook | null {
  const part = p.kind === "chart" ? p.kept?.parts[0] : undefined;
  const x = part === undefined ? undefined : partXml(doc, part);
  if (x?.ok !== true) return null;
  const read = readChart(x.xml.tokens);
  if (read.ex || read.plots.length === 0) return null;
  const sizes = chartTextSizes(x.xml.tokens, read)
    .map((s) => `${s.part} ${ptText(s.sz)} pt`)
    .join(" · ");
  const colours = (chartColours(doc, p) ?? []).map((c) => (NAMED.test(c) ? c : null));
  return { sizes, colours };
}
