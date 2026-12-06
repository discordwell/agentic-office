// Formatting since an earlier version, as Word records it, on the later version's blocks whose text both versions
// share: a paragraph's properties in w:pPrChange, its mark's and each run's in w:rPrChange, a section's in
// w:sectPrChange, each recording the earlier version's properties. A run whose characters looked more than one way
// before, a property already pending, and a section whose headers or footers changed stay as they are, untracked.
import type { PartName } from "@agentic-office/types";
import { layoutOf, type Segment } from "../ops/layout.ts";
import { wAt } from "../revisions/write/xml.ts";
import { child, children, type Named, type WDoc, type WPara } from "../wml/index.ts";
import { elementRange, TOKEN, tokenText, type XmlSplice } from "../xml/index.ts";
import { canonical } from "./format.ts";
import {
  appended,
  canonicalNow,
  changed,
  changeOf,
  propertiesNow,
  samePrefix,
  sourceOf,
  type Pass,
} from "./since-pass.ts";

/** One side of a paragraph pair: its story's markup and model, and the paragraph. */
export interface ParaAt {
  readonly n: Named;
  readonly wdoc: WDoc;
  readonly para: WPara;
}

const OUTSIDE_BASE = new Set(["w:rPr", "w:sectPr", "w:pPrChange"]);
const REFERENCES = new Set(["w:headerReference", "w:footerReference"]);

/** An element's start tag, as a start tag even when it is written empty. */
function openTag(n: Named, el: number): string {
  const tag = tokenText(n.t, el);
  return n.t.kind[el] === TOKEN.empty ? `${tag.slice(0, tag.length - 2).trimEnd()}>` : tag;
}

/** The mark's run properties of the later paragraph, with the earlier ones recorded when they differ. */
function markXml(p: Pass, t: ParaAt, mt: number, ma: number, a: ParaAt): string {
  const change = changeOf(t.n, t.para.at, "w:rPr", propertiesNow(a.n, ma), p);
  if (mt < 0)
    return `<${wAt(t.n.t, t.para.at).el("rPr")}>${change}</${wAt(t.n.t, t.para.at).el("rPr")}>`;
  const s = appended(t.n, mt, change);
  const r = elementRange(t.n.t, mt);
  const text = sourceOf(t.n, mt);
  return `${text.slice(0, s.from - r.from)}${s.text}${text.slice(s.to - r.from)}`;
}

/** The later paragraph's w:pPr written whole with its changes; null when its properties match; false when it cannot. */
function paragraphSplice(p: Pass, t: ParaAt, a: ParaAt): XmlSplice | null | false {
  const pt = child(t.n, t.para.at, "w:pPr");
  const pa = child(a.n, a.para.at, "w:pPr");
  const mt = pt < 0 ? -1 : child(t.n, pt, "w:rPr");
  const ma = pa < 0 ? -1 : child(a.n, pa, "w:rPr");
  const own = canonicalNow(t.n, pt) !== canonicalNow(a.n, pa);
  const mark = canonicalNow(t.n, mt) !== canonicalNow(a.n, ma);
  if (!own && !mark) return null;
  if ((own && changed(t.n, pt)) || (mark && changed(t.n, mt))) return false;
  const kids = pt < 0 || t.n.t.kind[pt] !== TOKEN.start ? [] : children(t.n, pt);
  const of = (keep: (name: string) => boolean): string =>
    kids
      .filter((c) => keep(t.n.name[c] ?? ""))
      .map((c) => sourceOf(t.n, c))
      .join("");
  const base = of((name) => !OUTSIDE_BASE.has(name));
  const rPr = mark ? markXml(p, t, mt, ma, a) : of((name) => name === "w:rPr");
  const ownChange = own
    ? changeOf(t.n, t.para.at, "w:pPr", propertiesNow(a.n, pa), p)
    : of((name) => name === "w:pPrChange");
  const w = wAt(t.n.t, t.para.at);
  const inner = `${base}${rPr}${of((name) => name === "w:sectPr")}${ownChange}`;
  if (pt >= 0)
    return { ...elementRange(t.n.t, pt), text: `${openTag(t.n, pt)}${inner}</${w.el("pPr")}>` };
  const pPr = `<${w.el("pPr")}>${inner}</${w.el("pPr")}>`;
  if (t.n.t.kind[t.para.at] === TOKEN.empty)
    return {
      ...elementRange(t.n.t, t.para.at),
      text: `${openTag(t.n, t.para.at)}${pPr}</${w.el("p")}>`,
    };
  const at = t.n.t.start[t.para.at + 1] ?? 0;
  return { from: at, to: at, text: pPr };
}

const shows = (s: Segment): s is Extract<Segment, { k: "text" | "char" }> =>
  s.k === "text" || s.k === "char";

/** Each run's w:rPrChange where its characters had one other look before; false when one had several. */
function runSplices(p: Pass, t: ParaAt, a: ParaAt): { splices: XmlSplice[]; ok: boolean } {
  const lt = layoutOf(t.para, t.wdoc, (el) => t.n.name[el] === "w:t");
  const la = layoutOf(a.para, a.wdoc, (el) => a.n.name[el] === "w:t");
  if (lt === null || la === null || lt.text !== la.text) return { splices: [], ok: false };
  const before: (number | undefined)[] = [];
  for (const s of la.segments.filter(shows))
    for (let i = s.from; i < s.to; i++) before[i] = child(a.n, s.leaf.run, "w:rPr");
  const runs = new Map<number, number[]>();
  for (const s of lt.segments.filter(shows))
    for (let i = s.from; i < s.to; i++) runs.set(s.leaf.run, [...(runs.get(s.leaf.run) ?? []), i]);
  const splices: XmlSplice[] = [];
  let ok = true;
  for (const [run, chars] of runs) {
    const earlier = new Map(
      chars.flatMap((i) => {
        const r = before[i];
        return r === undefined ? [] : [[canonicalNow(a.n, r), r] as const];
      }),
    );
    const rt = child(t.n, run, "w:rPr");
    const [only, ...more] = [...earlier];
    if (only === undefined || only[0] === canonicalNow(t.n, rt)) continue;
    if (more.length > 0 || changed(t.n, rt) || t.n.t.kind[run] !== TOKEN.start) {
      ok = false;
      continue;
    }
    const change = changeOf(t.n, run, "w:rPr", propertiesNow(a.n, only[1]), p);
    const at = t.n.t.start[run + 1] ?? 0;
    const w = wAt(t.n.t, run);
    splices.push(
      rt >= 0
        ? appended(t.n, rt, change)
        : { from: at, to: at, text: `<${w.el("rPr")}>${change}</${w.el("rPr")}>` },
    );
  }
  return { splices, ok };
}

/** A paragraph pair's formatting written as tracked changes; true when nothing of it is left untracked. */
export function paragraphSince(p: Pass, part: PartName, t: ParaAt, a: ParaAt): boolean {
  if (!samePrefix(t.n, t.para.at, a.n, a.para.at)) return false;
  const own = paragraphSplice(p, t, a);
  const runs = runSplices(p, t, a);
  p.add(part, ...(own === null || own === false ? [] : [own]), ...runs.splices);
  return own !== false && runs.ok;
}

const references = (n: Named, s: number): string =>
  children(n, s)
    .filter((c) => REFERENCES.has(n.name[c] ?? ""))
    .map((c) => canonical(n, c))
    .join("");

/** A section's properties, `st` of the later version and `sa` of the earlier, as a tracked change; false if it cannot. */
export function sectionSince(
  p: Pass,
  part: PartName,
  t: Named,
  st: number,
  a: Named,
  sa: number,
): boolean {
  if (st < 0 || sa < 0 || !samePrefix(t, st, a, sa)) return false;
  if (canonicalNow(t, st) === canonicalNow(a, sa)) return references(t, st) === references(a, sa);
  if (references(t, st) !== references(a, sa) || changed(t, st)) return false;
  p.add(part, appended(t, st, changeOf(t, st, "w:sectPr", propertiesNow(a, sa), p)));
  return true;
}
