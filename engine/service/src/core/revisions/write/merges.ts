// A paragraph whose mark goes in a review (an accepted deletion of the mark, a rejected insertion of it) joins the
// paragraph after it, which keeps its own properties, as Word joins them. A paragraph with no run left goes whole,
// and only the range markers whose other end is elsewhere move, so no range is left open. One whose words have no
// paragraph to go on in stays, its mark decided.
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

/** Whether an element holds a run, or a formula, which can stand in a line without one. */
export function hasRun(n: Named, p: number): boolean {
  for (let i = p + 1; i < (n.t.pair[p] ?? p); i++) if (n.name[i] === "w:r" || n.name[i] === "m:oMath") return true;
  return false;
}

/** Markers among `kids` whose partner, by kind and w:id, is not also there. */
export function openMarkers(n: Named, kids: readonly number[]): number[] {
  const markers = kids.filter((c) => MARKERS.has(n.name[c] ?? ""));
  const key = (c: number): string =>
    `${(n.name[c] ?? "").replace(/(Start|End)$/, "")}|${attr(n, c, "w", "id") ?? ""}`;
  return markers.filter((m) => markers.filter((o) => key(o) === key(m)).length === 1);
}

const REVISED = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo"]);

/** Whether a control was itself put in or struck, as the marks at its tags say, or all of its words were. */
function pendingControl(n: Named, el: number): boolean {
  if (n.name[el] !== "w:sdt") return false;
  if (children(n, child(n, el, "w:sdtContent")).some((c) => /^w:customXml(?:Ins|Del)Range/u.test(n.name[c] ?? ""))) return true;
  const revised = (i: number): boolean => i > el && (REVISED.has(n.name[i] ?? "") || revised(n.t.parent[i] ?? -1));
  let words = false;
  for (let i = el; i < (n.t.pair[el] ?? el); i++) {
    if (n.name[i] !== "w:r" || n.t.kind[i] === TOKEN.end) continue;
    if (!revised(i)) return false;
    words = true;
  }
  return words;
}

/** Whether an element shows nothing once the paragraphs `going` are gone: a control of such alone, or a mark round one. */
function goesWith(n: Named, el: number, going: ReadonlySet<number>): boolean {
  if (/^w:customXml\w+Range(?:Start|End)$/u.test(n.name[el] ?? "")) return true;
  if (n.name[el] !== "w:sdt") return false;
  for (let i = el; i < (n.t.pair[el] ?? el); i++)
    if ((n.name[i] === "w:p" && n.t.kind[i] !== TOKEN.end && !going.has(i)) || n.name[i] === "w:tbl") return false;
  return true;
}

/** The paragraph beside `p`, past what shows nothing and `past` more; null for none, or where another block parts them. */
function sibling(n: Named, p: number, step: 1 | -1, going: ReadonlySet<number>, past: (el: number) => boolean = () => false): number | null {
  const kids = children(n, n.t.parent[p] ?? -1);
  for (let k = kids.indexOf(p) + step; k >= 0 && k < kids.length; k += step) {
    const c = kids[k] ?? -1;
    if (n.name[c] === "w:p") return c;
    if (!MARKERS.has(n.name[c] ?? "") && !goesWith(n, c, going) && !past(c)) return null;
  }
  return null;
}

/**
 * The paragraph that the words of `p` go on in without its mark: the one after it, past a control that is itself
 * pending, or, for the last paragraph left in such a control, or in any where it has no words, the one after that.
 */
function after(n: Named, p: number, going: ReadonlySet<number>): number | null {
  const next = sibling(n, p, 1, going, (el) => pendingControl(n, el));
  const content = n.t.parent[p] ?? -1;
  const round = n.t.parent[content] ?? -1;
  const last = children(n, content).filter((c) => n.name[c] === "w:p").length === 1;
  const goes = n.name[round] === "w:sdt" && last && (!hasRun(n, p) || pendingControl(n, round));
  return next === null && goes ? after(n, round, going) : next;
}

/** Whether a table or a control that stays comes after `p`, whose words were there before its mark was put in. */
function stands(n: Named, p: number): boolean {
  const kids = children(n, n.t.parent[p] ?? -1);
  const blocked = kids.slice(kids.indexOf(p) + 1).some((c) => n.name[c] === "w:tbl" || n.name[c] === "w:sdt");
  return blocked && children(n, p).some((c) => n.name[c] === "w:r" || (!REVISED.has(n.name[c] ?? "") && hasRun(n, c)));
}

/** `p` as it stands, its mark no longer pending: nothing beside it can take its words. */
function settled(n: Named, p: number): Merge | null {
  const mark = child(n, child(n, p, "w:pPr"), "w:rPr");
  const gone = (mark < 0 ? [] : children(n, mark)).filter((c) => n.name[c] === "w:ins" || n.name[c] === "w:del");
  return gone.length === 0 ? null : { splices: gone.map((c) => ({ ...elementRange(n.t, c), text: "" })), removed: [], into: null };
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
  // A cell that stays ends with a paragraph, though the last one in it was new.
  const beside = children(n, n.t.parent[p] ?? -1).filter((c) => c !== p && !going.has(c) && (n.name[c] === "w:p" || (n.name[c] === "w:sdt" && !goesWith(n, c, going))));
  if (text === "" && n.name[n.t.parent[p] ?? -1] === "w:tc" && beside.length === 0) return settled(n, p);
  const next = after(n, p, going);
  const prev = next === null && !stands(n, p) ? sibling(n, p, -1, going) : null;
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
  if (prev === null || t.kind[prev] === TOKEN.empty) return settled(n, p);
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
