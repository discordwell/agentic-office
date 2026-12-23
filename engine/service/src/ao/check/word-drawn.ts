// The drawings of a Word file's story, told apart as a person sees them: a chart, a diagram, a picture, a text box, a
// watermark, an equation, an embedded object.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { attr, namedPart, outermost, type Named } from "../../core/index.ts";
import { readChart } from "../../core/charts/index.ts";
import { formOf, mathParts } from "../../core/wml/math.ts";
import { textContent, TOKEN } from "../../core/xml/index.ts";
import { mediaSign, partAt } from "./media.ts";
import type { Thing } from "./things.ts";

export type Drawn = Pick<Thing, "kind" | "same" | "words"> & { readonly at: number };

const spaced = (t: string): string => t.replace(/\s+/gu, " ").trim();
const CHART = /\}:chart$/u;
const DIAGRAM = /\}:relIds$/u;

/** The first element inside `el` that `is` says, or -1. */
function inside(n: Named, el: number, is: (name: string) => boolean): number {
  const end = n.t.kind[el] === TOKEN.start ? (n.t.pair[el] ?? el) : el;
  for (let i = el + 1; i < end; i++) if (is(n.name[i] ?? "")) return i;
  return -1;
}

/** Its paragraphs' words, one after the other. */
const wordsIn = (n: Named, el: number): string =>
  spaced(outermost(n, el, "w:p").map((p) => outermost(n, p, "w:t").map((t) => textContent(n.t, t)).join("")).join(" "));

function chartOf(doc: OpenDocument, part: PartName, n: Named, at: number): string {
  const held = namedPart(doc, partAt(doc, part, attr(n, at, "r", "id") ?? null));
  return held === null ? "" : spaced(readChart(held.t).title?.text ?? "");
}

function drawing(doc: OpenDocument, part: PartName, n: Named, at: number): Drawn {
  const props = inside(n, at, (x) => x === "wp:docPr" || x === "v:shape");
  const alt = props < 0 ? "" : (attr(n, props, "", "descr") ?? attr(n, props, "", "alt") ?? "").trim();
  const chart = inside(n, at, (x) => CHART.test(x));
  if (chart >= 0) {
    const title = chartOf(doc, part, n, chart);
    return { at, kind: "chart", same: title || alt, words: title || alt };
  }
  if (inside(n, at, (x) => DIAGRAM.test(x)) >= 0) return { at, kind: "diagram", same: alt, words: alt };
  const words = outermost(n, at, "w:txbxContent").map((c) => wordsIn(n, c)).join(" ").trim();
  if (words !== "") return { at, kind: "text box", same: words, words };
  const art = inside(n, at, (x) => x === "v:textpath");
  if (art >= 0) {
    const mark = attr(n, art, "", "string") ?? "";
    return { at, kind: "watermark", same: mark, words: mark };
  }
  const blip = inside(n, at, (x) => x === "a:blip" || x === "v:imagedata");
  const media = blip < 0 ? null : partAt(doc, part, attr(n, blip, "r", "embed") ?? attr(n, blip, "r", "id") ?? null);
  return blip < 0 ? { at, kind: "shape", same: alt, words: alt } : { at, kind: "picture", same: mediaSign(doc, media) || alt, words: alt };
}

/** Every drawing, object and equation of a story's part, by the token it begins at. */
export function drawnIn(doc: OpenDocument, part: PartName, n: Named): Drawn[] {
  const of = (name: string): number[] => outermost(n, n.t.root, name);
  return [
    ...[...of("w:drawing"), ...of("w:pict")].map((at) => drawing(doc, part, n, at)),
    ...of("w:object").map((at): Drawn => ({ at, kind: "object", same: "", words: "" })),
    ...of("m:oMath").map((at): Drawn => {
      const [same, parts] = [spaced(textContent(n.t, at)), mathParts(n, at)];
      return { at, kind: "equation", same, words: parts === null ? same : spaced(formOf(parts)) };
    }),
  ];
}
