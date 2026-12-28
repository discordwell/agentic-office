// A reference written as a tracked change: its result replaced, or the whole field where it is led to another bookmark,
// since a change of its code alone is one that no reviewer sees or takes back.
import { ownStamp, type TurnStamp } from "@agentic-office/types";
import { removes } from "../revisions/read/shape.ts";
import { deletedRun } from "../revisions/write/blocks.ts";
import type { RevisionIds } from "../revisions/write/index.ts";
import { closeRevision, newRun, openRevision, reopenTags, wAt, type W } from "../revisions/write/xml.ts";
import { attr, child, children, type Named, type Piece } from "../wml/index.ts";
import { childElements, elementRange, escapeText, tagName, textContent, TOKEN, type XmlSplice } from "../xml/index.ts";
import { mark, opened } from "./contents-runs.ts";
import { goes } from "./pointers.ts";

export type Field = Extract<Piece, { k: "field" }>;

/** The words these pieces show, a field's as its result. */
export const shown = (pieces: readonly Piece[]): string =>
  pieces
    .map((p) =>
      p.k === "text" && !removes(p.revs) ? p.text : p.k === "field" ? shown(p.result) : "",
    )
    .join("");

/** The runs under an element that hold text. */
const textRuns = (n: Named, el: number): number[] =>
  childElements(n.t, el).flatMap((c) =>
    n.name[c] !== "w:r" ? textRuns(n, c) : child(n, c, "w:t") < 0 ? [] : [c],
  );

/** The runs of a field's result: those that hold text after its separator and before its end, or in a w:fldSimple. */
function resultRuns(n: Named, f: Field): number[] {
  if (f.construct === "field.simple") return textRuns(n, f.at);
  if (f.end < 0) return [];
  let sep = -1;
  for (let i = f.at; i < f.end && sep < 0; i++)
    if (n.name[i] === "w:fldChar" && attr(n, i, "w", "fldCharType") === "separate") sep = i;
  const out: number[] = [];
  for (let i = sep + 1; sep >= 0 && i < f.end; i++)
    if (n.name[i] === "w:r" && n.t.kind[i] === TOKEN.start && child(n, i, "w:t") >= 0) out.push(i);
  return out;
}

/** The elements around run `r` up to the pending addition it stands in, innermost first; none in no addition. */
export function addition(n: Named, r: number): number[] {
  const chain: number[] = [];
  for (let a = n.t.parent[r] ?? -1; a >= 0 && n.name[a] !== "w:p"; a = n.t.parent[a] ?? -1) {
    chain.push(a);
    if (n.name[a] === "w:ins" || n.name[a] === "w:moveTo") return chain;
  }
  return [];
}

const source = (n: Named, el: number): string => {
  const r = elementRange(n.t, el);
  return n.t.source.slice(r.from, r.to);
};

/** Whether the addition of these elements, innermost first, is of the kinds named and of the turn's own. */
export function ownOf(n: Named, around: readonly number[], stamp: TurnStamp, kinds: readonly string[]): boolean {
  const outer = around.at(-1) ?? -1;
  const by = (name: string): string | undefined => attr(n, outer, "w", name);
  return kinds.includes(n.name[outer] ?? "") && ownStamp(stamp, by("author"), by("date"));
}

/** `runs` as an insertion, between the halves of the addition `around` where one holds the place: none holds another. */
export function inserted(
  n: Named,
  w: W,
  around: readonly number[],
  runs: string,
  ids: RevisionIds,
  stamp: TurnStamp,
): string {
  const shut = around.map((a) => `</${tagName(n.t, a)}>`).join("");
  const ins = `${openRevision(w, "ins", ids, stamp)}${runs}${closeRevision(w, "ins")}`;
  return `${shut}${ins}${reopenTags(n.t, around, () => ids.unrecorded())}`;
}

/** `runs` as an insertion after run `r`, whose own place then holds `text`: a whole addition that ends there stays one. */
function insertedAfter(n: Named, w: W, r: number, runs: string, text: () => string, ids: RevisionIds, stamp: TurnStamp): XmlSplice[] {
  const around = addition(n, r);
  const at = elementRange(n.t, r);
  const end = elementRange(n.t, around.at(-1) ?? r).to;
  if (around.length > 0 && around.every((a) => children(n, a).at(-1) === (around[around.indexOf(a) - 1] ?? r))) {
    const put = inserted(n, w, [], runs, ids, stamp);
    return [{ ...at, text: text() }, { from: end, to: end, text: put }];
  }
  const put = inserted(n, w, around, runs, ids, stamp);
  return [{ ...at, text: `${text()}${put}` }];
}

/** The look of a run, as markup. */
export function looksOf(n: Named, run: number): string {
  const rPr = child(n, run, "w:rPr");
  return rPr < 0 ? "" : source(n, rPr);
}

/** The direction signs a run holds and nothing beside them, as Word puts one before a number; "" for any other run. */
function signOf(n: Named, run: number | undefined): string {
  const held = run === undefined ? [] : children(n, run).filter((c) => n.name[c] !== "w:rPr");
  const text = held.map((c) => (n.name[c] === "w:t" ? textContent(n.t, c) : " ")).join("");
  return /^\p{Bidi_C}+$/u.test(text) ? text : "";
}

/** The runs of a result that `text` replaces, less those at its ends whose direction signs `text` has there too. */
function changing(
  n: Named,
  runs: readonly number[],
  text: string,
): { readonly runs: readonly number[]; readonly text: string } {
  const sign = (r: number | undefined): string => signOf(n, r);
  let [from, to, left] = [0, runs.length, text];
  for (let s = sign(runs[from]); s !== "" && left.startsWith(s); s = sign(runs[from])) {
    left = left.slice(s.length);
    from += 1;
  }
  for (let s = sign(runs[to - 1]); to > from && s !== "" && left.endsWith(s); s = sign(runs[to - 1])) {
    left = left.slice(0, -s.length);
    to -= 1;
  }
  return from === to ? { runs, text } : { runs: runs.slice(from, to), text: left };
}

/**
 * The turn's own pending change of a result taken back, or with `direct` anybody's, where `text` is what that change
 * struck: a number that moves on and then back again is not struck and typed anew. Null where there is no such change.
 */
function takenBack(n: Named, runs: readonly number[], text: string, stamp: TurnStamp, direct: boolean): XmlSplice[] | null {
  const ins = n.t.parent[runs[0] ?? -1] ?? -1;
  const by = (el: number): string => `${attr(n, el, "w", "author") ?? ""} ${attr(n, el, "w", "date") ?? ""}`;
  const own = (el: number, name: string): boolean =>
    n.name[el] === name && (direct ? by(el) === by(ins) : ownStamp(stamp, attr(n, el, "w", "author"), attr(n, el, "w", "date")));
  if (!own(ins, "w:ins") || children(n, ins).join() !== runs.join()) return null;
  const kin = children(n, n.t.parent[ins] ?? -1);
  const at = kin.indexOf(ins);
  const dels = kin.slice(kin.slice(0, at).findLastIndex((el) => !own(el, "w:del")) + 1, at);
  const struck = dels.flatMap((d) => children(n, d));
  const words = struck.flatMap((r) => (n.name[r] === "w:r" ? children(n, r).filter((c) => n.name[c] !== "w:rPr") : [-1]));
  if (words.some((c) => n.name[c] !== "w:delText") || words.map((c) => textContent(n.t, c)).join("") !== text) return null;
  const back = struck.map((r) => source(n, r).replace(/(<\/?(?:[\w.-]+:)?)delText\b/gu, "$1t")).join("");
  return [...dels.map((d, k) => ({ ...elementRange(n.t, d), text: k === 0 ? back : "" })), { ...elementRange(n.t, ins), text: "" }];
}

/**
 * A field's result taken out and `result` put in, in the look of the result's first run. In an insertion of the turn's
 * own the text takes the result's place; in another addition it goes between the halves of it, since none holds one,
 * or, with `direct`, in the result's place too, as a direct change of a number leaves no pending one.
 */
export function resultSplices(
  n: Named,
  f: Field,
  result: string,
  ids: RevisionIds,
  stamp: TurnStamp,
  direct = false,
): XmlSplice[] {
  const { runs, text } = changing(n, resultRuns(n, f), result);
  const last = runs.at(-1);
  if (last === undefined) return [];
  const back = takenBack(n, runs, text, stamp, direct);
  if (back !== null) return back;
  const w = wAt(n.t, last);
  const now = newRun(w, looksOf(n, runs[0] ?? last), text);
  const around = addition(n, last);
  if (ownOf(n, around, stamp, ["w:ins"]) || (direct && around.length > 0))
    return runs.map((r) => ({ ...elementRange(n.t, r), text: r === last ? now : "" }));
  const struck = (r: number): string => deletedRun(n, r, ids, stamp);
  return runs.flatMap((r) =>
    r === last ? insertedAfter(n, w, r, now, () => struck(r), ids, stamp) : [{ ...elementRange(n.t, r), text: struck(r) }],
  );
}

/** The runs of a field from its begin mark to its end, those a pending change takes away left out. */
function runsOf(n: Named, f: Field): number[] {
  const out: number[] = [];
  for (let i = f.at; i <= f.end; i++)
    if (n.name[i] === "w:r" && n.t.kind[i] === TOKEN.start && !goes(n, i)) out.push(i);
  return out;
}

/** The splices that give the field `f` the code `code` where it stands. */
function recoded(n: Named, f: Field, code: string): XmlSplice[] {
  const texts = runsOf(n, f).flatMap((r) => children(n, r).filter((c) => n.name[c] === "w:instrText"));
  return texts.map((c, k) => {
    const w = wAt(n.t, c);
    const text = `<${w.el("instrText")} xml:space="preserve">${escapeText(code)}</${w.el("instrText")}>`;
    return { ...elementRange(n.t, c), text: k === 0 ? text : "" };
  });
}

/**
 * The field `f` with the code `code`, and `text` for its result where that is not null: the old field struck and the
 * new one after it. In an addition of the turn's own, and with `inPlace`, the field that stands there takes the code.
 */
export function fieldSplices(
  n: Named,
  f: Field,
  code: string,
  text: string | null,
  ids: RevisionIds,
  stamp: TurnStamp,
  inPlace = false,
): XmlSplice[] {
  const own = (run: number): boolean =>
    ownOf(n, addition(n, run), stamp, ["w:ins", "w:moveTo"]);
  if (inPlace || (own(f.at) && own(f.end)))
    return [...recoded(n, f, code), ...(text === null ? [] : resultSplices(n, f, text, ids, stamp))];
  const w = wAt(n.t, f.end);
  const live = resultRuns(n, f);
  const look = looksOf(n, live[0] ?? f.at);
  const result = text === null ? live.map((r) => source(n, r)).join("") : newRun(w, look, text);
  const field = `${opened(w, code)}${result}${mark(w, "end")}`;
  const struck = (r: number): string => (own(r) ? "" : deletedRun(n, r, ids, stamp));
  return runsOf(n, f).flatMap((r) =>
    r === f.end ? insertedAfter(n, w, r, field, () => struck(r), ids, stamp) : [{ ...elementRange(n.t, r), text: struck(r) }],
  );
}
