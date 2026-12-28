// The lines that go with places which are given nothing at all, as the company in an address that names none: a
// paragraph, or its part between two line breaks, where nothing but such places stands on it. A cell, a head, a box and
// the text itself keep their last paragraph, and one stays where it parts two tables or ends a section.
import { attr, child, children, placesOf, type Named } from "../wml/index.ts";
import { elementRange, type XmlSplice } from "../xml/index.ts";
import type { Place } from "./places.ts";
import { isTick } from "./shown.ts";
import { cutsOf } from "./signs.ts";
import { atomsIn, past, type Atom } from "./words.ts";

export interface LinesGone {
  readonly splices: readonly XmlSplice[];
  /** The places that went with what held them, which nothing is written into. */
  readonly places: ReadonlySet<Place>;
  /** The line breaks that go with a line of a paragraph that stays. */
  readonly breaks: readonly Atom[];
}

/** One end of what may have its other end in another paragraph. */
const ENDS = ["w:bookmarkStart", "w:bookmarkEnd", "w:commentRangeStart", "w:commentRangeEnd"];
const UNSEEN = new Set([...ENDS, "w:proofErr"]);

/** The ends in a stretch of a part whose other ends stand outside it: they stay where the stretch goes. */
export function endsLeft(n: Named, from: number, to: number): string {
  const inside = ENDS.flatMap((name) => placesOf(n, name)).filter((el) => (n.t.start[el] ?? 0) >= from && (n.t.start[el] ?? 0) < to);
  const pairs = Map.groupBy(inside, (el) => `${(n.name[el] ?? "").replace(/Start$|End$/u, "")} ${attr(n, el, "w", "id") ?? ""}`);
  return [...pairs.values()].flatMap((own) => (own.length === 1 ? own : [])).toSorted((a, b) => a - b).map((el) => ((r) => n.t.source.slice(r.from, r.to))(elementRange(n.t, el))).join("");
}

interface Line {
  /** Nothing shows on it but places that are given nothing. */
  bare: boolean;
  readonly places: Set<Place>;
  /** The break at its end; null for a paragraph's last. */
  end: Atom | null;
}

const isBreak = (n: Named, a: Atom): boolean => n.name[a.el] === "w:br" && ["", "textWrapping"].includes(attr(n, a.el, "w", "type") ?? "");

/** The place among these that holds the letter `at` of an atom. */
const placeAt = (n: Named, places: readonly Place[], a: Atom, at: number): Place | undefined =>
  places.find((p) => {
    if (p.k === "typed") return cutsOf(p).some((c) => c.el === a.el && at >= c.from && at < c.to);
    const el = p.k === "control" ? p.at : p.k === "merge" ? p.simple : -1;
    return el >= 0 ? a.el > el && a.el < past(n, el) : p.k !== "control" && p.atoms.some((x) => x.el === a.el);
  });

/** `nothing`: those of the places that are given nothing. */
function linesOf(n: Named, para: number, places: readonly Place[], nothing: ReadonlySet<Place>): Line[] {
  const lines: Line[] = [];
  let line: Line = { bare: true, places: new Set(), end: null };
  for (const a of atomsIn(n, para)) {
    for (let k = 0; k < (a.kind === "text" ? a.text.length : 1); k++) {
      const p = placeAt(n, places, a, k);
      if (p !== undefined) line.places.add(p);
      if (p !== undefined ? !nothing.has(p) : a.kind === "text" ? /\S/u.test(a.text[k] ?? "") : !isBreak(n, a) && n.name[a.el] !== "w:tab") line.bare = false;
    }
    if (!isBreak(n, a)) continue;
    line.end = a;
    lines.push(line);
    line = { bare: true, places: new Set(), end: null };
  }
  return [...lines, line];
}

/** `isNothing`: whether a place is given null; `isLeaving`: whether an element may go with a list of no rows. */
export function linesGone(n: Named, places: readonly Place[], isNothing: (p: Place) => boolean, isLeaving: (el: number) => boolean): LinesGone {
  const splices: XmlSplice[] = [];
  const went = new Set<Place>();
  const breaks: Atom[] = [];
  const gone = new Set<number>();
  /** The element goes, but for the ends of what begins or ends elsewhere. */
  const take = (el: number): void => {
    const { from, to } = elementRange(n.t, el);
    for (const p of places) if (p.at >= el && p.at < past(n, el)) went.add(p);
    splices.push({ from, to, text: endsLeft(n, from, to) });
    gone.add(el);
  };
  const may = (el: number): boolean => mayGo(n, el, (c) => gone.has(c) || isLeaving(c));
  const nothing = places.filter((p) => p.k !== "worked" && !isTick(p) && !(p.k === "control" && p.section) && isNothing(p));
  // The controls round whole paragraphs first: what stands in one that goes is no line of its own.
  for (const [para, all] of [...Map.groupBy(nothing, (p) => p.para)].toSorted(([a], [b]) => Math.min(a, 0) - Math.min(b, 0))) {
    const own = all.filter((p) => !went.has(p));
    if (own.length === 0) continue;
    if (para < 0) {
      // As Word makes one of a line that is a place.
      for (const p of own) {
        if (went.has(p) || p.k !== "control" || !children(n, p.props.content).every((c) => n.name[c] === "w:p" && child(n, child(n, c, "w:pPr"), "w:sectPr") < 0) || !may(p.at)) continue;
        take(p.at);
      }
      continue;
    }
    const here = places.filter((p) => p.para === para);
    const lines = linesOf(n, para, here, new Set(own));
    // An empty field shows no letter that says on which line it stands.
    const seen = new Set(lines.flatMap((l) => [...l.places]));
    if (here.some((p) => !seen.has(p) && (p.k === "control" || p.k === "older"))) continue;
    if (lines.every((l) => l.bare) && may(para)) {
      take(para);
      continue;
    }
    // An older field is filled where it stands, and one that runs over several lines too: their lines stay.
    const isWhole = (p: Place): boolean => p.k === "typed" || p.k === "merge" || (p.k === "control" && lines.filter((l) => l.places.has(p)).length === 1 && !lines.some((l) => l.end !== null && placeAt(n, [p], l.end, 0) !== undefined));
    const goes = lines.map((l) => l.bare && l.places.size > 0 && [...l.places].every(isWhole));
    const first = goes.every(Boolean) ? 0 : -1;
    lines.forEach((l, k) => {
      if (goes[k] !== true || k === first) return;
      // It goes with the break at its end, and the last with that of the line which is then the last.
      const end = l.end ?? lines.slice(0, k).findLast((_, i) => goes[i] !== true || i === first)?.end ?? null;
      if (end === null) return;
      breaks.push(end);
      for (const p of l.places) if (p.k === "control") take(p.at);
    });
  }
  return { splices, places: went, breaks };
}

/** Whether what holds a paragraph, or a control round some, still ends in a paragraph without it, and no two tables meet. */
function mayGo(n: Named, el: number, isGone: (el: number) => boolean): boolean {
  if (child(n, child(n, el, "w:pPr"), "w:sectPr") >= 0) return false;
  const kin = children(n, n.t.parent[el] ?? -1).filter((c) => c === el || (!UNSEEN.has(n.name[c] ?? "") && !isGone(c)));
  const at = kin.indexOf(el);
  if (n.name[kin[at - 1] ?? -1] === "w:tbl" && n.name[kin[at + 1] ?? -1] !== "w:p") return false;
  return kin.some((c) => c !== el && n.name[c] === "w:p");
}
