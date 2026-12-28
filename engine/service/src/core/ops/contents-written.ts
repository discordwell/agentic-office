// The markup of a table of contents' update, paragraph by paragraph (contents-lines.ts): a changed word, number or page
// struck and written in the look of the run that shows it, inside the entry's link and its page's field; a struck entry
// whole; a new one a paragraph of its own; and the bookmark a new entry's link needs around its heading.
import type { TurnStamp } from "@agentic-office/types";
import type { TocField } from "../contents/fields.ts";
import { symbolAt } from "../contents/listed.ts";
import { deleted } from "../contents/struck.ts";
import type { RevisionIds } from "../revisions/write/index.ts";
import { changeProperties } from "../revisions/write/props.ts";
import { deletedParagraph, rewriteRun, type RunSeg, type RunWork } from "../revisions/write/runs.ts";
import {
  closeRevision,
  markRevision,
  newRun,
  openRevision,
  runContent,
  wAt,
  type W,
} from "../revisions/write/xml.ts";
import { attr, child, children, type Named, type WPara } from "../wml/index.ts";
import { elementRange, textContent, TOKEN, type XmlSplice } from "../xml/index.ts";
import type { Line, NewPara } from "./contents-lines.ts";
import type { Region } from "./diff.ts";
import { addition, inserted, looksOf, ownOf } from "./ref-written.ts";

/** A bookmark to make around the words of paragraph `para`. */
export interface NewMark {
  readonly para: number;
  readonly name: string;
}

/** What writes the changes: the turn's ids and its stamp, and whether they are to be seen as tracked. */
export interface Hand {
  readonly ids: RevisionIds;
  readonly stamp: TurnStamp;
  readonly tracked: boolean;
}

/** One new or rebuilt paragraph, tracked as inserted or plain. */
export function paragraphXml(w: W, p: NewPara, hand: Hand): string {
  const { ids, stamp } = hand;
  const mark = hand.tracked ? `<${w.el("rPr")}>${markRevision(w, "ins", ids, stamp)}</${w.el("rPr")}>` : "";
  const runs = hand.tracked
    ? `${openRevision(w, "ins", ids, stamp)}${p.runs}${closeRevision(w, "ins")}`
    : p.runs;
  const props = `${p.pPr}${mark}`;
  return `<${w.el("p")}>${props === "" ? "" : `<${w.el("pPr")}>${props}</${w.el("pPr")}>`}${runs}</${w.el("p")}>`;
}

/** The run that holds the field character `at`. */
const runOf = (n: Named, at: number): number => n.t.parent[at] ?? at;

/** The tokens of an entry in its paragraph, without the runs that begin and end the field. */
function within(n: Named, f: TocField, para: WPara): { readonly from: number; readonly to: number } {
  const close = n.t.pair[para.at] ?? para.at;
  const sep = runOf(n, f.separate);
  const from = sep > para.at && sep < close ? (n.t.pair[sep] ?? sep) + 1 : para.at + 1;
  const end = runOf(n, f.end);
  return { from, to: end > para.at && end < close ? end : close };
}

/** Whether the field's marks stand in runs of their own beside its entries, so an entry's runs can change alone. */
export const apart = (n: Named, f: TocField): boolean =>
  [f.separate, f.end].every((at) => {
    const run = runOf(n, at);
    const marks = children(n, run).every((c) => n.name[c] === "w:rPr" || n.name[c] === "w:fldChar");
    return marks && n.name[n.t.parent[run] ?? -1] === "w:p";
  });

interface Shown {
  readonly run: number;
  readonly el: number;
  readonly seg: RunSeg;
}

/** The elements that show an entry's text, as contents/fields.ts textBetween reads it. */
function shownBy(n: Named, from: number, to: number): Shown[] {
  const out: Shown[] = [];
  let at = 0;
  for (let i = from; i < to; i++) {
    const run = n.t.parent[i] ?? -1;
    const text = n.name[i] === "w:t";
    const sign = n.name[i] === "w:tab" ? "⇥" : symbolAt(n, i);
    if (n.t.kind[i] === TOKEN.end || n.name[run] !== "w:r" || (!text && sign === "")) continue;
    if (deleted(n, i)) continue;
    const words = text ? textContent(n.t, i) : sign;
    const span = { from: at, to: at + words.length };
    out.push({ run, el: i, seg: text ? { k: "text", text: words, ...span } : { k: "char", ...span } });
    at += words.length;
  }
  return out;
}

/** The regions of an entry's text struck and written, each in the look of the run it starts in. */
function editedEntry(
  n: Named,
  span: { readonly from: number; readonly to: number },
  regions: readonly Region[],
  hand: Hand,
): XmlSplice[] {
  const { ids, stamp } = hand;
  const shown = shownBy(n, span.from, span.to);
  const works = new Map<number, RunWork>();
  const workOn = (run: number): RunWork => {
    const own = ownOf(n, addition(n, run), stamp, ["w:ins"]);
    const work = works.get(run) ?? { run, dels: [], inserts: [], drop: own };
    works.set(run, work);
    return work;
  };
  for (const r of regions) {
    const struck = shown.filter((s) => s.seg.from < r.to && s.seg.to > r.from);
    for (const s of struck)
      workOn(s.run).dels.push({ from: Math.max(r.from, s.seg.from), to: Math.min(r.to, s.seg.to) });
    const before = shown.findLast((s) => s.seg.to <= r.from) ?? shown[0];
    const host = struck.at(-1) ?? before;
    if (r.text === "" || host === undefined) continue;
    const w = wAt(n.t, host.run);
    const run = newRun(w, looksOf(n, (struck[0] ?? host).run), r.text);
    const work = workOn(host.run);
    const xml = work.drop === true ? run : inserted(n, w, addition(n, host.run), run, ids, stamp);
    const at = struck.length > 0 ? Math.min(r.to, host.seg.to) : Math.min(r.from, host.seg.to);
    work.inserts.push({ at, side: at === host.seg.from ? "before" : "after", xml });
  }
  const segs = new Map(shown.map((s) => [s.el, s.seg]));
  return [...works.values()].map((work) => ({
    ...elementRange(n.t, work.run),
    text: rewriteRun(n, wAt(n.t, work.run), work, segs, ids, stamp),
  }));
}

/** An entry's runs struck and `line`'s written after them, the runs that begin and end the field left where they are. */
function retyped(n: Named, f: TocField, line: Extract<Line, { k: "retyped" }>, hand: Hand): XmlSplice[] {
  const { ids, stamp } = hand;
  const span = within(n, f, line.para);
  const from = n.t.start[span.from] ?? 0;
  const to = n.t.start[span.to] ?? 0;
  const w = wAt(n.t, line.para.at);
  const struck = deletedParagraph(n, line.para.at, ids, stamp).splices.filter(
    (s) => s.from >= from && s.to <= to,
  );
  const text = `${openRevision(w, "ins", ids, stamp)}${line.runs}${closeRevision(w, "ins")}`;
  const props =
    line.pPr === null ? null : changeProperties(n, line.para.at, "w:pPr", line.pPr, ids, stamp);
  return [...(props?.ok === true ? [props.splice] : []), ...struck, { from: to, to, text }];
}

/** The runs that end the code and the result of the last field of an entry that shows its page number, `page`, and nothing else; null for none. */
export function pageField(n: Named, para: WPara, page: string): { readonly separate: number; readonly end: number } | null {
  let found: { readonly separate: number; readonly end: number } | null = null;
  const open: { code: string; separate: number }[] = [];
  for (let i = para.at; i < (n.t.pair[para.at] ?? para.at); i++) {
    const last = open.at(-1);
    if (n.t.kind[i] === TOKEN.end || (n.name[i] !== "w:instrText" && n.name[i] !== "w:fldChar") || deleted(n, i)) continue;
    if (n.name[i] === "w:instrText" && last !== undefined) last.code += textContent(n.t, i);
    const type = attr(n, i, "w", "fldCharType");
    if (type === "begin") open.push({ code: "", separate: -1 });
    else if (type === "separate" && last !== undefined) last.separate = runOf(n, i);
    else if (type === "end") {
      const done = open.pop();
      if (done !== undefined && done.separate >= 0 && /^\s*PAGEREF\b/iu.test(done.code)) found = { separate: done.separate, end: runOf(n, i) };
    }
  }
  if (found === null || (page === "" && n.t.parent[found.separate] !== n.t.parent[found.end])) return null;
  const shown = shownBy(n, found.separate, found.end);
  const text = shown.map(({ el, seg }) => (seg.k === "text" ? seg.text : n.name[el] === "w:tab" ? "⇥" : symbolAt(n, el))).join("");
  return text === page ? found : null;
}

/** A page number written where its field shows it, in the look and in the pending change that it has there. */
function paged(n: Named, { para, was, page }: Extract<Line, { k: "paged" }>): XmlSplice[] {
  const at = pageField(n, para, was);
  if (at === null) return [];
  const w = wAt(n.t, at.separate);
  const [first, ...more] = shownBy(n, at.separate, at.end);
  if (first !== undefined)
    return [{ ...elementRange(n.t, first.el), text: runContent(w, page) }, ...more.map((s) => ({ ...elementRange(n.t, s.el), text: "" }))];
  const before = shownBy(n, para.at + 1, at.separate).at(-1)?.run;
  const { from } = elementRange(n.t, at.end);
  return [{ from, to: from, text: newRun(w, before === undefined ? "" : looksOf(n, before), page) }];
}

/** The splices that make one line of the plan of its paragraph; none for one kept, struck or new. */
export const entrySplices = (n: Named, f: TocField, line: Line, hand: Hand): XmlSplice[] =>
  line.k === "edited"
    ? editedEntry(n, within(n, f, line.para), line.regions, hand)
    : line.k === "retyped"
      ? retyped(n, f, line, hand)
      : line.k === "paged"
        ? paged(n, line)
        : [];

/** The splices that put a bookmark around a paragraph's words, as Word's _Toc ones stand around a heading's. */
export function markSplices(n: Named, mark: NewMark, ids: RevisionIds): XmlSplice[] {
  const w = wAt(n.t, mark.para);
  const pPr = child(n, mark.para, "w:pPr");
  const from = pPr < 0 ? (n.t.start[mark.para + 1] ?? 0) : elementRange(n.t, pPr).to;
  const to = n.t.start[n.t.pair[mark.para] ?? mark.para] ?? from;
  const id = `${ids.unrecorded()}`;
  const start = `<${w.el("bookmarkStart")}${w.attrs({ id, name: mark.name })}/>`;
  const end = `<${w.el("bookmarkEnd")}${w.attrs({ id })}/>`;
  return [
    { from, to: from, text: start },
    { from: to, to, text: end },
  ];
}
