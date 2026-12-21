// What a receipt says of a Word file, workbook or deck drawn as pages: what its pages hold in a reader's words, what
// was left out and how to take it in, and what drew it, with each face drawn with another.
import type { Brought } from "@agentic-office/service/ao/pdf";
import type { Drawn } from "@agentic-office/service/print";

const plural = (n: number, one: string, many = `${one}s`): string =>
  `${n} ${n === 1 ? one : many}`;
const and = (xs: readonly (string | number)[]): string =>
  xs.length <= 1 ? String(xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${String(xs.at(-1))}`;

const PROGRAM = { deck: "PowerPoint", workbook: "Excel", word: "Word" } as const;

/** What the pages of a drawn file hold: `the 6 slides of "talk.pptx", 3 to a page, 9 ruled lines beside each`. */
export function drawnWhat(name: string, d: Drawn): string {
  const f = d.facts;
  const n = f.hiddenDrawn ? f.slides : f.slides - f.hidden.length;
  const of = `the ${n === 1 ? "slide" : `${n} slides`} of "${name}"`;
  const p = f.pages;
  if (p.as === "slides") return `${of}, one a page at the slide's size`;
  if (p.as === "notes") return `${of}, each a page with its speaker notes under it`;
  const rules =
    f.rules === null ? "" : `, ${plural(f.rules.each, "ruled line")} ${f.rules.at} each`;
  return `${of}, ${p.perPage} to a page${rules}`;
}

/** A handout's paper and why: "Letter portrait". */
export const paperOf = (d: Drawn): string | null =>
  d.facts.paper === null ? null : `${d.facts.paper} portrait`;

/** What else a reader of the receipt must know of the drawing, a line each. */
export function drawnLines(name: string, d: Drawn): string[] {
  const f = d.facts;
  const hidden = f.hidden.map((h) => h);
  const slides = (xs: readonly number[]): string => `${xs.length === 1 ? "slide" : "slides"} ${and(xs)}`;
  const kept =
    hidden.length === 0
      ? []
      : f.hiddenDrawn
        ? [`Drawn as asked: the hidden ${slides(hidden)} of "${name}".`]
        : [
            `Left out: the hidden ${slides(hidden)} of "${name}" (end its line \`· hidden slides too\` to take ${hidden.length === 1 ? "it" : "them"} in).`,
          ];
  const asked = f.pages.as === "handout" ? f.pages.paper : null;
  const paper =
    f.paper === null || asked !== null
      ? []
      : [
          `Paper: ${f.paper}, ${f.language === null ? "as the deck marks no language" : `by the deck's language, ${f.language}`}; \`· ${f.paper === "A4" ? "Letter" : "A4"}\` gives ${f.paper === "A4" ? "Letter" : "A4"}.`,
        ];
  return [...kept, ...paper, drawnBy(d)];
}

/** "Drawn by LibreOffice 24.2, not PowerPoint: Calibri drawn with Carlito (same widths)." */
export function drawnBy(d: Drawn): string {
  const by = `Drawn by ${d.producer ?? "the converter"}, not ${PROGRAM[d.facts.kind]}`;
  const faces = d.faces.map((s) =>
    s.sameWidths
      ? `${s.named} drawn with ${s.drawnWith ?? "another face"} (same widths)`
      : `"${s.named}" is not installed here, drawn with ${s.drawnWith ?? "another face"}, so its lines may end elsewhere`,
  );
  return faces.length === 0 ? `${by}.` : `${by}: ${faces.join("; ")}.`;
}

/** "slides 4-6", "slides 3, 5 and 6", "slide 2". */
function slidesSaid(xs: readonly number[]): string {
  if (xs.length === 1) return `slide ${xs[0] ?? ""}`;
  const run = xs.every((x, i) => i === 0 || x === (xs[i - 1] ?? 0) + 1);
  return run ? `slides ${xs[0] ?? ""}-${xs.at(-1) ?? ""}` : `slides ${and(xs)}`;
}

/** What each page of a drawn file holds of it, for page-order.md's `from` lines. */
export function drawnFrom(name: string, d: Drawn): Brought[] {
  const f = d.facts;
  const p = f.pages;
  const per = p.as === "handout" ? p.perPage : 1;
  return Array.from({ length: d.pages }, (_, k) => {
    const on = f.numbers.slice(k * per, (k + 1) * per);
    const what = on.length === 0 ? `page ${k + 1}` : `${slidesSaid(on)}${p.as === "notes" ? " with notes" : ""}`;
    return { file: name, page: k + 1, what };
  });
}
