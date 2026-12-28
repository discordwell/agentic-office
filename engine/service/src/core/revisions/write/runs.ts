// Rewriting one run: its content split at the edit's boundaries into fragments, each deleted fragment wrapped in a
// w:del with its text as w:delText, and new runs placed between fragments. Every child the edit does not cut is
// copied as it was, and every fragment keeps the run's start tag and properties. A deleted fragment of the turn's own
// insertion is dropped, not wrapped: Word removes your own inserted words when you delete them.
import { ownStamp, type TurnStamp } from "@agentic-office/types";
import type { Named, ObjectPiece, Piece, Revision, WPara } from "../../wml/index.ts";
import { attr, children } from "../../wml/index.ts";
import {
  childElements,
  elementRange,
  escapeAttribute,
  escapeText,
  prefixOf,
  resolvePrefix,
  spliceXml,
  tagName,
  TOKEN,
  tokenText,
  type XmlSplice,
} from "../../xml/index.ts";
import type { AtomSeg, CharSeg, Layout, TextSeg } from "../../ops/layout.ts";
import { readRevision } from "../read/shape.ts";
import type { RevisionIds } from "./ids.ts";
import { holdsChange, pieceProps } from "./split-formats.ts";
import { closeRevision, openRevision, textElement, wAt, type W } from "./xml.ts";

/** What an edit does inside one run, in match offsets. */
export interface RunWork {
  readonly run: number;
  readonly dels: { from: number; to: number }[];
  /** New markup placed after the content ending at `at`, or before the content starting there. */
  readonly inserts: { at: number; side: "after" | "before"; xml: string }[];
  /** Children shown by no text the edit cuts, deleted whole: the elements of an atom the edit leaves out. */
  readonly atoms?: Set<number>;
  /** The run sits in the turn's own insertion: what it deletes goes, unmarked. */
  readonly drop?: boolean;
}

/** What a child of a run shows, in match offsets: text an edit may cut, or one character. */
export type RunSeg =
  | Pick<TextSeg, "k" | "from" | "to" | "text">
  | Pick<CharSeg, "k" | "from" | "to">;

interface Unit {
  readonly from: number;
  readonly to: number;
  readonly deleted: boolean;
  readonly xml: (deleted: boolean) => string;
  readonly shows: boolean;
}

function cutsOf(work: RunWork, from: number, to: number): number[] {
  const points = new Set<number>([from, to]);
  for (const d of work.dels) for (const x of [d.from, d.to]) if (x > from && x < to) points.add(x);
  for (const i of work.inserts) if (i.at > from && i.at < to) points.add(i.at);
  return [...points].sort((a, b) => a - b);
}

const inDel = (work: RunWork, from: number, to: number): boolean =>
  work.dels.some((d) => d.from <= from && to <= d.to);

const DELETED_NAMES: Readonly<Record<string, string>> = {
  "w:t": "delText",
  "w:instrText": "delInstrText",
};

/**
 * The source of tokens from..to with each run's w:t and w:instrText renamed as deleted text, as a w:del holds them.
 * Text in a drawing's text box is not the run's own, so only a run's direct children are renamed.
 */
export function deletedSource(n: Named, from: number, to: number): string {
  const t = n.t;
  const base = t.start[from] ?? 0;
  const out: string[] = [];
  let at = base;
  for (let i = from; i < to; i++) {
    const local = DELETED_NAMES[n.name[i] ?? ""];
    if (local === undefined || t.kind[i] === TOKEN.end) continue;
    if (n.name[t.parent[i] ?? -1] !== "w:r") continue;
    const prefix = prefixOf(tagName(t, i));
    const name = prefix === "" ? local : `${prefix}:${local}`;
    const tags = t.kind[i] === TOKEN.start ? [i, t.pair[i] ?? i] : [i];
    for (const tag of tags) {
      const nameFrom = (t.start[tag] ?? 0) + (tag === i ? 1 : 2);
      out.push(t.source.slice(at, nameFrom), name);
      at = t.nameEnd[tag] ?? nameFrom;
    }
  }
  out.push(t.source.slice(at, t.start[to] ?? t.source.length));
  return out.join("");
}

/** The run's children as units: text cut at every boundary, other shown elements whole, the rest zero width. */
function unitsOf(
  n: Named,
  w: W,
  work: RunWork,
  segs: ReadonlyMap<number, RunSeg>,
): Unit[] {
  const units: Unit[] = [];
  let pos = -1;
  for (const c of childElements(n.t, work.run)) {
    if (n.name[c] === "w:rPr") continue;
    const range = elementRange(n.t, c);
    const src = n.t.source.slice(range.from, range.to);
    const seg = segs.get(c);
    if (seg === undefined) {
      const at = pos < 0 ? Number.NaN : pos;
      const gone = work.atoms?.has(c) === true;
      const end = n.t.pair[c] ?? c;
      units.push({
        from: at,
        to: at,
        deleted: gone,
        xml: (deleted) => (deleted ? deletedSource(n, c, end + 1) : src),
        shows: false,
      });
      continue;
    }
    pos = seg.to;
    if (seg.k === "char") {
      units.push({
        from: seg.from,
        to: seg.to,
        deleted: inDel(work, seg.from, seg.to),
        xml: () => src,
        shows: true,
      });
      continue;
    }
    const cuts = cutsOf(work, seg.from, seg.to);
    // A deleted run's text cut at a comment's marker stays deleted text (comments/struck.ts).
    const struck = n.name[c] === "w:delText";
    for (let k = 0; k + 1 < cuts.length; k++) {
      const from = cuts[k] ?? 0;
      const to = cuts[k + 1] ?? 0;
      const whole = from === seg.from && to === seg.to;
      const text = seg.text.slice(from - seg.from, to - seg.from);
      units.push({
        from,
        to,
        deleted: inDel(work, from, to),
        xml: (deleted) => (whole && !deleted ? src : textElement(w, text, deleted || struck)),
        shows: true,
      });
    }
  }
  return units;
}

/** The run's new markup. */
export function rewriteRun(
  n: Named,
  w: W,
  work: RunWork,
  segs: ReadonlyMap<number, RunSeg>,
  ids: RevisionIds,
  stamp: TurnStamp,
): string {
  const run = work.run;
  const open = tokenText(n.t, run);
  const close = tokenText(n.t, n.t.pair[run] ?? run);
  const rPrAt = childElements(n.t, run).find((c) => n.name[c] === "w:rPr");
  const rPr =
    rPrAt === undefined
      ? ""
      : n.t.source.slice(elementRange(n.t, rPrAt).from, elementRange(n.t, rPrAt).to);
  const units = unitsOf(n, w, work, segs);
  // Its pending format change goes on in what stays of it, or in the words typed for it.
  const goesOn = units.some((u) => !u.deleted) || work.inserts.some((x) => holdsChange(rPr, x.xml));
  const out: string[] = [];
  let fragment: { deleted: boolean; parts: string[] } | null = null;
  const closeFragment = (): void => {
    if (fragment === null || fragment.parts.length === 0 || (fragment.deleted && work.drop)) {
      fragment = null;
      return;
    }
    const props =
      fragment.deleted && goesOn ? pieceProps(rPr, () => ids.unrecorded()) : rPr;
    const body = `${open}${props}${fragment.parts.join("")}${close}`;
    out.push(
      fragment.deleted
        ? `${openRevision(w, "del", ids, stamp)}${body}${closeRevision(w, "del")}`
        : body,
    );
    fragment = null;
  };
  const placed = new Set<number>();
  const insertAt = (at: number, side: "after" | "before"): void => {
    work.inserts.forEach((ins, k) => {
      if (placed.has(k) || ins.side !== side || ins.at !== at) return;
      closeFragment();
      out.push(ins.xml);
      placed.add(k);
    });
  };
  for (const u of units) {
    if (u.shows) insertAt(u.from, "before");
    const current: { deleted: boolean; parts: string[] } | null = fragment;
    if (current === null || current.deleted !== u.deleted) {
      closeFragment();
      fragment = { deleted: u.deleted, parts: [] };
    }
    fragment?.parts.push(u.xml(u.deleted));
    if (u.shows) insertAt(u.to, "after");
  }
  closeFragment();
  work.inserts.forEach((ins, k) => {
    if (!placed.has(k)) out.push(ins.xml);
  });
  return out.join("");
}

function objectsIn(pieces: readonly Piece[]): ObjectPiece[] {
  return pieces.flatMap((p) =>
    p.k === "object"
      ? [p]
      : p.k === "link" || p.k === "control"
        ? objectsIn(p.children)
        : p.k === "field"
          ? objectsIn(p.result)
          : [],
  );
}

const REMOVING = new Set(["w:del", "w:moveFrom"]);

function removedRun(n: Named, run: number, stop: number): boolean {
  for (let a = n.t.parent[run] ?? -1; a !== -1 && a !== stop; a = n.t.parent[a] ?? -1)
    if (REMOVING.has(n.name[a] ?? "")) return true;
  return false;
}

/**
 * The runs of an atom and the children of each that show it: every child no text of the line shows, in every run
 * from its first to its last, or, where one run holds two atoms, the one object the atom names.
 */
export function atomRuns(
  n: Named,
  layout: Layout,
  para: WPara,
  s: AtomSeg,
): { readonly run: number; readonly children: readonly number[] }[] {
  const peers = layout.segments.filter((x): x is AtomSeg => x.k === "atom" && x.first === s.first);
  if (s.first === s.last && peers.length > 1) {
    const el = objectsIn(para.pieces).filter((o) => o.run === s.first)[peers.indexOf(s)]?.el;
    return el === undefined ? [] : [{ run: s.first, children: [el] }];
  }
  const text = new Set(
    layout.segments.flatMap((x) => (x.k === "text" || x.k === "char" ? [x.leaf.el] : [])),
  );
  const out: { run: number; children: number[] }[] = [];
  for (let i = s.first; i <= (n.t.pair[s.last] ?? s.last); i++) {
    if (n.name[i] !== "w:r" || n.t.kind[i] !== TOKEN.start || removedRun(n, i, para.at)) continue;
    const kids = children(n, i).filter((c) => n.name[c] !== "w:rPr" && !text.has(c));
    if (kids.length > 0) out.push({ run: i, children: kids });
  }
  return out;
}

/** An equation sits beside runs, not in one, so no run of it can be deleted: it goes whole in a w:del (17.13.5.14). */
export const EQUATIONS: ReadonlySet<string> = new Set(["m:oMath", "m:oMathPara"]);

/**
 * Equation `el` in a w:del of the turn: its own insertions inside it dropped and its own deletions' words kept, as Word
 * folds your own changes into a deletion of what holds them, so no revision of the turn nests in another.
 */
export function deletedEquation(
  n: Named,
  w: W,
  el: number,
  own: (r: Revision) => boolean,
  ids: RevisionIds,
  stamp: TurnStamp,
): string {
  const t = n.t;
  const range = elementRange(t, el);
  const splices: XmlSplice[] = [];
  let gone = -1;
  for (let i = el + 1; i < (t.pair[el] ?? el); i++) {
    const name = n.name[i] ?? "";
    if (i <= gone || t.kind[i] !== TOKEN.start || (name !== "w:ins" && name !== "w:del")) continue;
    if (!own(readRevision(n, i, name === "w:ins" ? "ins" : "del"))) continue;
    const at = (k: number): XmlSplice => ({
      from: (t.start[k] ?? 0) - range.from,
      to: (t.start[k + 1] ?? 0) - range.from,
      text: "",
    });
    if (name === "w:del") splices.push(at(i), at(t.pair[i] ?? i));
    else {
      const r = elementRange(t, i);
      splices.push({ from: r.from - range.from, to: r.to - range.from, text: "" });
      gone = t.pair[i] ?? i;
    }
  }
  const xml = spliceXml(t.source.slice(range.from, range.to), splices);
  return `${openRevision(w, "del", ids, stamp)}${xml}${closeRevision(w, "del")}`;
}
const OWN_INSERTS = new Set(["w:ins", "w:moveTo"]);
const WHOLE = new Set(["w:r", "w:sdt", "w:fldSimple", ...EQUATIONS]);

/**
 * The splices that delete everything paragraph `p` shows, as Word deletes a selected paragraph: each run in a w:del,
 * an inline control or an equation whole in one, a simple field as the complex field it stands for, the turn's own
 * insertion dropped, and what a pending deletion already removes left as it is, whoever's it is. Range markers stay where
 * they are, so a comment's reference run is deleted and its range kept. `own`: nothing of p is left but the turn's own
 * insertions, so p itself may go.
 */
export function deletedParagraph(
  n: Named,
  p: number,
  ids: RevisionIds,
  stamp: TurnStamp,
): { readonly splices: XmlSplice[]; readonly own: boolean } {
  const t = n.t;
  const w = wAt(t, p);
  const splices: XmlSplice[] = [];
  let theirs = false;
  for (let i = p + 1; i < (t.pair[p] ?? p); i++) {
    const name = n.name[i] ?? "";
    if (t.kind[i] !== TOKEN.start && t.kind[i] !== TOKEN.empty) continue;
    const end = t.pair[i] ?? i;
    const range = elementRange(t, i);
    const r = OWN_INSERTS.has(name) ? readRevision(n, i, "ins") : null;
    if (r !== null && ownStamp(stamp, r.author, r.date)) splices.push({ ...range, text: "" });
    else if (name === "w:pPr") {
      // the paragraph's properties hold its mark, which the caller marks
    } else if (REMOVING.has(name)) theirs = true;
    else if (WHOLE.has(name) && t.kind[i] === TOKEN.start) {
      theirs = true;
      const text =
        name === "w:fldSimple"
          ? deletedSimpleField(n, w, i, ids, stamp)
          : EQUATIONS.has(name)
            ? deletedEquation(n, w, i, (x) => ownStamp(stamp, x.author, x.date), ids, stamp)
            : `${openRevision(w, "del", ids, stamp)}${deletedSource(n, i, end + 1)}${closeRevision(w, "del")}`;
      splices.push({ ...range, text });
    } else {
      if (name.startsWith("w:comment") || name.startsWith("w:bookmark")) theirs = true;
      continue;
    }
    i = end;
  }
  return { splices, own: !theirs };
}

/** A WordprocessingML attribute's name at `el`, and the declaration an element needs for it under a default namespace. */
function attrNames(
  n: Named,
  el: number,
): { readonly a: (local: string) => string; readonly decl: string } {
  const prefix = prefixOf(tagName(n.t, el));
  if (prefix !== "") return { a: (local) => `${prefix}:${local}`, decl: "" };
  const ns = escapeAttribute(resolvePrefix(n.t, el, "") ?? "", '"');
  return { a: (local) => `wr:${local}`, decl: ` xmlns:wr="${ns}"` };
}

/** A deleted simple field's codes as the runs of the complex field it stands for, before its result and after it. */
export function deletedSimpleCodes(n: Named, w: W, el: number): { open: string; close: string } {
  const { a, decl } = attrNames(n, el);
  const rPrAt = children(n, el)
    .filter((c) => n.name[c] === "w:r")
    .map((r) => children(n, r).find((c) => n.name[c] === "w:rPr"))
    .find((x) => x !== undefined);
  const rPr =
    rPrAt === undefined
      ? ""
      : n.t.source.slice(elementRange(n.t, rPrAt).from, elementRange(n.t, rPrAt).to);
  const flags = ["fldLock", "dirty"]
    .map((f) => [f, attr(n, el, "w", f)] as const)
    .filter((x): x is readonly [string, string] => x[1] !== undefined)
    .map(([f, v]) => ` ${a(f)}="${escapeAttribute(v, '"')}"`)
    .join("");
  const run = (inner: string): string => `<${w.el("r")}>${rPr}${inner}</${w.el("r")}>`;
  const char = (type: string, extra = ""): string =>
    run(`<${w.el("fldChar")}${decl} ${a("fldCharType")}="${type}"${extra}/>`);
  const instr = escapeText(attr(n, el, "w", "instr") ?? "");
  const del = w.el("delInstrText");
  const code = run(`<${del} xml:space="preserve">${instr}</${del}>`);
  return { open: char("begin", flags) + code + char("separate"), close: char("end") };
}

/**
 * A simple field deleted: a w:fldSimple may not sit in a w:del (CT_RunTrackChange holds runs, not w:fldSimple), so
 * it is written as the complex field it stands for, every run of it inside one w:del.
 */
export function deletedSimpleField(
  n: Named,
  w: W,
  el: number,
  ids: RevisionIds,
  stamp: TurnStamp,
): string {
  const kids = children(n, el);
  const result =
    kids.length === 0
      ? ""
      : deletedSource(n, kids[0] ?? el, (n.t.pair[kids.at(-1) ?? el] ?? el) + 1);
  const { open, close } = deletedSimpleCodes(n, w, el);
  return openRevision(w, "del", ids, stamp) + open + result + close + closeRevision(w, "del");
}
