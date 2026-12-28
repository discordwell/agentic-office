// A paragraph whose mark goes in a review (an accepted deletion of the mark, a rejected insertion of it) joins the
// paragraph after it, which keeps its own properties, as Word joins them. A paragraph with no run left goes whole,
// and only the range markers whose other end is elsewhere move, so no range is left open.
import { carried } from "../../ops/carry.ts";
import type { Named } from "../../wml/index.ts";
import { attr, child, children } from "../../wml/index.ts";
import { elementRange, TOKEN, type XmlSplice } from "../../xml/index.ts";

export const MARKERS: ReadonlySet<string> = new Set([
  "w:bookmarkStart",
  "w:bookmarkEnd",
  "w:commentRangeStart",
  "w:commentRangeEnd",
  "w:permStart",
  "w:permEnd",
  "w:moveFromRangeStart",
  "w:moveFromRangeEnd",
  "w:moveToRangeStart",
  "w:moveToRangeEnd",
]);

export function source(n: Named, el: number): string {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
}

function hasRun(n: Named, p: number): boolean {
  for (let i = p + 1; i < (n.t.pair[p] ?? p); i++) if (n.name[i] === "w:r") return true;
  return false;
}

/** Markers among `kids` whose partner, by kind and w:id, is not also there. */
export function openMarkers(n: Named, kids: readonly number[]): number[] {
  const markers = kids.filter((c) => MARKERS.has(n.name[c] ?? ""));
  const key = (c: number): string =>
    `${(n.name[c] ?? "").replace(/(Start|End)$/, "")}|${attr(n, c, "w", "id") ?? ""}`;
  return markers.filter((m) => markers.filter((o) => key(o) === key(m)).length === 1);
}

/** Whether an element shows nothing once the paragraphs `going` are gone: a control of such alone, or a mark round one. */
function goesWith(n: Named, el: number, going: ReadonlySet<number>): boolean {
  if (/^w:customXml\w+Range(?:Start|End)$/u.test(n.name[el] ?? "")) return true;
  if (n.name[el] !== "w:sdt") return false;
  for (let i = el; i < (n.t.pair[el] ?? el); i++)
    if ((n.name[i] === "w:p" && n.t.kind[i] !== TOKEN.end && !going.has(i)) || n.name[i] === "w:tbl") return false;
  return true;
}

function sibling(n: Named, p: number, step: 1 | -1, going: ReadonlySet<number>): number | null {
  const kids = children(n, n.t.parent[p] ?? -1);
  for (let k = kids.indexOf(p) + step; k >= 0 && k < kids.length; k += step) {
    const c = kids[k] ?? -1;
    if (n.name[c] === "w:p") return c;
    if (!MARKERS.has(n.name[c] ?? "") && !goesWith(n, c, going)) return null;
  }
  return null;
}

export interface Merge {
  readonly splices: XmlSplice[];
  /** The source ranges whose elements are gone: the paragraph, less what moved. */
  readonly removed: { readonly from: number; readonly to: number }[];
  /** The paragraph that takes p's content, or null when p goes whole. */
  readonly into: number | null;
}

/**
 * The splices that take paragraph p out, moving its content into a neighbour; null when it has none. A section break's
 * paragraph gives its header and footer references to the next section, where that has none of their kind, as a
 * deletion of its line does (ops/carry.ts): a break written under tracking left them to it alone. `going`: the
 * paragraphs whose marks go too, past a control of which alone the neighbour is.
 */
export function mergeParagraph(n: Named, p: number, going: ReadonlySet<number>): Merge | null {
  const m = joined(n, p, going);
  const sect = child(n, child(n, p, "w:pPr"), "w:sectPr");
  const carry = m === null || sect < 0 ? null : carried(n, sect);
  if (m === null || carry === null || "lost" in carry) return m;
  return { ...m, splices: [...m.splices, { from: carry.at, to: carry.at, text: carry.xml }] };
}

function joined(n: Named, p: number, going: ReadonlySet<number>): Merge | null {
  const t = n.t;
  const kids = children(n, p).filter((c) => n.name[c] !== "w:pPr");
  const moved = hasRun(n, p) ? kids : openMarkers(n, kids);
  const text = moved.map((c) => source(n, c)).join("");
  const range = elementRange(t, p);
  const removed = [range];
  const next = sibling(n, p, 1, going);
  const prev = next === null ? sibling(n, p, -1, going) : null;
  if (text === "") return { splices: [{ ...range, text: "" }], removed, into: null };
  if (next !== null) {
    if (t.kind[next] === TOKEN.empty) return null;
    const pPr = child(n, next, "w:pPr");
    const at = pPr >= 0 ? elementRange(t, pPr).to : (t.start[next + 1] ?? 0);
    // A next paragraph left with no run (a rejected insertion after p) only lends p its mark: p's block lives on.
    const lives = hasRun(n, next)
      ? holes(n, p, moved)
      : [{ from: t.start[next] ?? 0, to: t.start[next + 1] ?? 0 }, ...holes(n, p, moved).slice(1)];
    return {
      splices: [
        { ...range, text: "" },
        { from: at, to: at, text },
      ],
      removed: lives,
      into: next,
    };
  }
  if (prev === null || t.kind[prev] === TOKEN.empty) return null;
  const at = t.start[t.pair[prev] ?? prev] ?? 0;
  return {
    splices: [
      { from: at, to: at, text },
      { ...range, text: "" },
    ],
    removed: holes(n, p, moved),
    into: prev,
  };
}

/** The ranges of p that are gone when `moved` lives on elsewhere: p's own tags, its properties, what did not move. */
function holes(n: Named, p: number, moved: readonly number[]): { from: number; to: number }[] {
  const t = n.t;
  const out: { from: number; to: number }[] = [{ from: t.start[p] ?? 0, to: t.start[p + 1] ?? 0 }];
  for (const c of children(n, p)) if (!moved.includes(c)) out.push(elementRange(t, c));
  return out;
}
