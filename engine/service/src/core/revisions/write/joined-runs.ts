// Changes accepted (review.ts), as a direct save's own are once written, leave the words they put in and the pieces of
// the runs they cut side by side, a run to each stretch of words. Those of one look that such a change parted are one
// run again, so a sentence reworded reads in the file as one typed; two runs of one look the file held side by side
// stay two.
import { attr, child, children, type Named } from "../../wml/index.ts";
import { elementRange, TOKEN, tokenText, type XmlSplice } from "../../xml/index.ts";
import { ordinals } from "./survivors.ts";

/** A paragraph's runs once its changes are accepted: how many, and which start where a change stood. */
export interface Seams {
  readonly runs: number;
  readonly at: ReadonlySet<number>;
}

/** What a run may hold and be joined: its text and the signs a line of text shows, a page's or column's break not. */
const TEXT = new Set(["w:t", "w:tab", "w:br", "w:cr", "w:noBreakHyphen", "w:softHyphen"]);
const RSID = /\s+[\w-]+:rsid\w*="[^"]*"/gu;
const NAMES = /\s+xmlns(?::[\w.-]+)?="[^"]*"/gu;

/** The paragraphs that hold the changes at `els`, by their order in the part, each with its seams. */
export function seamsOf(n: Named, els: readonly number[]): Map<number, Seams> {
  const changes = new Set(
    els.filter(
      (el) =>
        (n.name[el] === "w:ins" || n.name[el] === "w:del") &&
        n.name[n.t.parent[el] ?? -1] === "w:p",
    ),
  );
  const out = new Map<number, Seams>();
  if (changes.size === 0) return out;
  const order = ordinals(n, "w:p");
  for (const p of new Set([...changes].map((el) => n.t.parent[el] ?? -1))) {
    const at = new Set<number>();
    let runs = 0;
    let parted = false;
    for (const c of children(n, p)) {
      const change = changes.has(c);
      if (change) parted = true;
      const kept = n.name[c] === "w:r" ? 1 : change && n.name[c] === "w:ins" ? runsIn(n, c) : 0;
      for (let k = 0; k < kept; k++) {
        if (parted) at.add(runs);
        runs += 1;
        parted = change;
      }
    }
    out.set(order.get(p) ?? -1, { runs, at });
  }
  return out;
}

const runsIn = (n: Named, el: number): number =>
  children(n, el).filter((c) => n.name[c] === "w:r").length;

/** The w:id of a pending format change, which the pieces of one run have each of their own (split-formats.ts). */
const CHANGE_ID = /(?<=<(?:[\w.-]+:)?rPrChange\b[^>]*?)\s+(?:[\w.-]+:)?id="[^"]*"/gu;

/**
 * A run's look as its source states it: its start tag, less its editing sessions' marks and the namespaces it
 * declares, and its properties.
 */
function lookOf(n: Named, run: number): string {
  const rPr = child(n, run, "w:rPr");
  const props = rPr < 0 ? null : elementRange(n.t, rPr);
  const own = props === null ? "" : n.t.source.slice(props.from, props.to);
  return `${tokenText(n.t, run).replace(RSID, "").replace(NAMES, "")}${own.replace(CHANGE_ID, "")}`;
}

/** Whether every prefix has at `a` the namespace it has at `b`, so what stands in the one may stand in the other. */
const namesAlike = (n: Named, a: number, b: number): boolean =>
  [...(n.scope[b] ?? [])].every(([prefix, ns]) => n.scope[a]?.get(prefix) === ns);

/** A run's text and signs, in order; null for a run that holds anything else. */
function textsOf(n: Named, run: number): readonly number[] | null {
  const held = children(n, run).filter((c) => n.name[c] !== "w:rPr");
  const text = (c: number): boolean =>
    TEXT.has(n.name[c] ?? "") && attr(n, c, "w", "type") === undefined;
  return held.length > 0 && held.every(text) ? held : null;
}

/** The splices that join paragraph `p`'s runs at its seams, `p` as it stands once its changes are accepted. */
export function joinedRuns(n: Named, p: number, seams: Seams): XmlSplice[] {
  const t = n.t;
  const runs = children(n, p).filter((c) => n.name[c] === "w:r");
  if (runs.length !== seams.runs) return [];
  const out: XmlSplice[] = [];
  // The w:t the next words go into: its start tag stands, whatever run it began in.
  let open = -1;
  runs.forEach((b, k) => {
    const a = runs[k - 1];
    const [had, has] = [a === undefined ? null : textsOf(n, a), textsOf(n, b)];
    const [last, first] = [had?.at(-1) ?? -1, has?.[0] ?? -1];
    const beside = a !== undefined && elementRange(t, a).to === (t.start[b] ?? 0);
    const alike = beside && lookOf(n, a) === lookOf(n, b) && namesAlike(n, a, b);
    if (!seams.at.has(k) || !alike || last < 0 || first < 0) {
      open = -1;
      return;
    }
    const words = [last, first].every((x) => n.name[x] === "w:t" && t.kind[x] === TOKEN.start);
    if (!words) {
      open = -1;
      out.push({ from: t.start[t.pair[a] ?? a] ?? 0, to: t.start[first] ?? 0, text: "" });
      return;
    }
    if (open < 0 || had?.length !== 1) {
      open = last;
      const tag = tokenText(t, last);
      if (!/\sxml:space=/u.test(tag)) {
        const end = (t.start[last + 1] ?? 0) - 1;
        out.push({ from: end, to: end, text: ' xml:space="preserve"' });
      }
    }
    out.push({ from: t.start[t.pair[last] ?? last] ?? 0, to: t.start[first + 1] ?? 0, text: "" });
  });
  return out;
}
