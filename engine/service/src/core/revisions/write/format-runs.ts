// A run a format splits: its content cut at the formatted span's ends, each part in a run of its own with the run's
// start tag, the part inside under its new properties and the parts outside under the properties it had. Every child
// the cut does not split is copied as it was, and text keeps its characters.
import type { Named } from "../../wml/index.ts";
import { childElements, elementRange, tokenText } from "../../xml/index.ts";
import type { CharSeg, TextSeg } from "../../ops/layout.ts";
import type { RunRewrite } from "./format.ts";
import { textElement, type W } from "./xml.ts";

interface Part {
  readonly cut: number;
  readonly xml: string;
}

/** The cut index that holds [from, to), or -1. */
function cutOf(rewrite: RunRewrite, from: number, to: number): number {
  return rewrite.cuts.findIndex((c) => c.from <= from && to <= c.to);
}

function partsOf(
  n: Named,
  w: W,
  rewrite: RunRewrite,
  segs: ReadonlyMap<number, TextSeg | CharSeg>,
): Part[] {
  const parts: Part[] = [];
  let current = -1;
  for (const c of childElements(n.t, rewrite.run)) {
    if (n.name[c] === "w:rPr") continue;
    const range = elementRange(n.t, c);
    const src = n.t.source.slice(range.from, range.to);
    const seg = segs.get(c);
    if (seg === undefined) {
      parts.push({ cut: current, xml: src });
      continue;
    }
    if (seg.k === "char") {
      current = cutOf(rewrite, seg.from, seg.to);
      parts.push({ cut: current, xml: src });
      continue;
    }
    const points = new Set([seg.from, seg.to]);
    for (const cut of rewrite.cuts)
      for (const x of [cut.from, cut.to]) if (x > seg.from && x < seg.to) points.add(x);
    const sorted = [...points].sort((a, b) => a - b);
    for (let k = 0; k + 1 < sorted.length; k++) {
      const from = sorted[k] ?? 0;
      const to = sorted[k + 1] ?? 0;
      current = cutOf(rewrite, from, to);
      const whole = from === seg.from && to === seg.to;
      parts.push({
        cut: current,
        xml: whole ? src : textElement(w, seg.text.slice(from - seg.from, to - seg.from), false),
      });
    }
  }
  return parts;
}

/** The run's new markup: one run per stretch of parts under one cut, or under none. */
export function rewriteFormattedRun(
  n: Named,
  w: W,
  rewrite: RunRewrite,
  segs: ReadonlyMap<number, TextSeg | CharSeg>,
): string {
  const run = rewrite.run;
  const open = tokenText(n.t, run);
  const close = tokenText(n.t, n.t.pair[run] ?? run);
  const rPrAt = childElements(n.t, run).find((c) => n.name[c] === "w:rPr");
  const original =
    rPrAt === undefined
      ? ""
      : n.t.source.slice(elementRange(n.t, rPrAt).from, elementRange(n.t, rPrAt).to);
  const out: string[] = [];
  let group: { cut: number; xml: string[] } | null = null;
  const flush = (): void => {
    if (group === null) return;
    const rPr = group.cut < 0 ? original : (rewrite.cuts[group.cut]?.rPr ?? original);
    out.push(`${open}${rPr}${group.xml.join("")}${close}`);
    group = null;
  };
  for (const part of partsOf(n, w, rewrite, segs)) {
    const g: { cut: number; xml: string[] } | null = group;
    if (g === null || g.cut !== part.cut) {
      flush();
      group = { cut: part.cut, xml: [] };
    }
    group?.xml.push(part.xml);
  }
  flush();
  return out.join("");
}
