// A number and its unit that a box made or narrowed here breaks across two lines, "19.6" over "km": a viewer reads the
// figure apart from its measure. The ⚑ names the no-break space that keeps the pair on one line where the box holds
// the pair so, else the width that does, else a wider box or smaller text; it asks for an answer, as the split is
// the save's.
import { oneLine } from "@agentic-office/service/ao/deck";
import { layoutBody, packMetrics, type BodyFit } from "@agentic-office/service/core/fit";
import type { DeckModel, PieceModel, SlideModel, TextBody } from "@agentic-office/service/core/pml";
import type { Emu } from "@agentic-office/types";
import { oneLineWidth } from "./one-line.ts";

const IN = 914_400;
const NUMBER = /^[-+−]?[£$€¥]?\d[\d,.]*$/u;
/** Units a figure is written with, as they follow it. */
const UNITS: ReadonlySet<string> = new Set(
  (
    "km m cm mm µm nm mi ft in yd kg g mg t kt Mt lb lbs oz l L ml kWh MWh GWh TWh W kW MW GW V A Hz kHz MHz GHz " +
    "h hrs min s ms °C °F K mph km/h m/s m² m³ km² ha ac bn k GB MB TB kB pt px dB"
  ).split(" "),
);

/** A paragraph's lines as the fit laid them, or null where its counts do not cover its text. */
export function linesOf(text: string, counts: readonly number[]): string[] | null {
  const chars = Array.from(text);
  if (counts.reduce((a, b) => a + b, 0) !== chars.length) return null;
  let at = 0;
  return counts.map((n) => {
    const line = chars.slice(at, at + n).join("");
    at += n;
    return line.trim();
  });
}

/** The first number and unit the lines break between: a number ending one line, its unit starting the next. */
function splitPair(lines: readonly string[] | null): readonly [string, string] | null {
  if (lines === null) return null;
  for (const [k, line] of lines.entries()) {
    const n = line.split(/\s+/u).at(-1) ?? "";
    const u = (lines[k + 1] ?? "").split(/\s+/u)[0] ?? "";
    if (NUMBER.test(n) && UNITS.has(u.replace(/[.,;:)]$/u, ""))) return [n, u];
  }
  return null;
}

/** Paragraph i of `text` as the one run `words`, in the look of the run that holds the pair, or null. */
function pairAlone(text: TextBody, i: number, n: string, u: string): TextBody | null {
  const para = text.paragraphs[i];
  const run = para?.runs.find((r) => r.kind === "text" && r.text.includes(`${n} ${u}`));
  if (para === undefined || run === undefined || run.kind !== "text") return null;
  const one = { ...para, runs: [{ ...run, text: `${n} ${u}` }] };
  return { ...text, paragraphs: text.paragraphs.map((x, j) => (j === i ? one : x)) };
}

interface Laid {
  readonly deck: DeckModel;
  readonly slide: SlideModel;
  readonly p: PieceModel;
  readonly path: readonly number[];
  readonly body: BodyFit;
}

/** The ⚑ of paragraph i of a box made or narrowed here, `old` its lines before, where it splits a number from its unit. */
export function unitSplit(c: Laid, i: number, text: string, old: readonly number[] | null): string | null {
  const { deck, slide, p, path, body } = c;
  const pair = splitPair(linesOf(text, body.layout.counts[i] ?? []));
  if (p.text === null || pair === null) return null;
  if (old !== null && splitPair(linesOf(text, old)) !== null) return null;
  const [n, u] = pair;
  const all = p.text;
  const at = { piece: path };
  const counts = (t: TextBody, w: number): readonly number[] =>
    layoutBody(t, { ...body.box, w: w as Emu }, deck, slide, at, packMetrics()).counts[i] ?? [];
  // A no-break space keeps the pair together where the pair alone takes one line of the box.
  const alone = pairAlone(all, i, n, u);
  const fits = alone !== null && counts(alone, body.box.w).length === 1;
  const lines = (w: number): number => (splitPair(linesOf(text, counts(all, w))) === null ? 1 : 2);
  const one = oneLineWidth(p, path, slide.pieces, deck.size.cx, body.box.w, lines);
  const answer = fits
    ? `write ${n}⍽${u} in its words: the no-break space keeps them on one line`
    : typeof one === "number"
      ? `w ${((p.box.w + one - body.box.w) / IN).toFixed(2)} keeps them on one line`
      : one === "beside"
        ? "smaller text keeps them on one line, as a wider box runs into the piece beside it"
        : "a wider box or smaller text keeps them on one line";
  return `⚑ "${oneLine(text)}" breaks "${n}" from its unit "${u}" onto the next line: ${answer}`;
}
