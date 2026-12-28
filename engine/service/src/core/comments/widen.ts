// A thread whose range holds struck words alone is one Word does not show (visible.ts). A write that adds a comment or a
// reply to such a range lets it reach one living word more: the last before it in its paragraph, else the first after it
// there, else the first of the paragraphs that follow. The first comment and its replies keep one range. A range that
// nobody answers now stays as it is, whoever struck its words: an edit moves nobody's marks, so that its rejection gives
// back the comment on the words it was on. So does one on words a pending move took: it goes with them when the move is
// accepted. The marks never go inside an insertion, whose rejection would take the comment along: this write's own is
// split round them.
import type { ApplyContext, OpenDocument } from "@agentic-office/contracts";
import { ownStamp, type PartName, type TurnStamp } from "@agentic-office/types";
import { replaceParts } from "../opc/index.ts";
import { idFloor, RevisionIds } from "../revisions/write/ids.ts";
import { reopenTags } from "../revisions/write/xml.ts";
import { attr, readDocument, type Named, type WDoc } from "../wml/index.ts";
import { decodeText, elementRange, spliceXml, tagName, TOKEN, type XmlSplice } from "../xml/index.ts";
import { endsAfterDeletion } from "./end-after.ts";
import { rootOf } from "./threads.ts";
import { struckRanges, takenBy } from "./visible.ts";

const GONE = new Set(["w:del", "w:moveFrom"]);
/** What holds a paragraph's runs without being one thing of its own, as a link or a control is. */
const ADDING = new Set(["w:ins", "w:moveTo"]);
const OPEN = new Set(["w:p", ...ADDING]);
const WORD = /[\p{L}\p{N}]/u;

/** Living words of a paragraph: the elements `from` to `to`, side by side, and the one `text` they can be cut in. */
interface Living {
  readonly from: number;
  readonly to: number;
  readonly text: number | null;
}

function above(n: Named, i: number, name: string): number {
  let p = n.t.parent[i] ?? -1;
  while (p >= 0 && n.name[p] !== name) p = n.t.parent[p] ?? -1;
  return p;
}
const within = (n: Named, el: number): number[] => {
  const out: number[] = [];
  for (let i = el + 1; i < (n.t.pair[el] ?? el); i++) if (n.t.kind[i] === TOKEN.start || n.t.kind[i] === TOKEN.empty) out.push(i);
  return out;
};
const inner = (n: Named, el: number): string => n.t.source.slice(n.t.start[el + 1] ?? 0, n.t.start[n.t.pair[el] ?? el] ?? 0);

/** The outermost element around `i` that stands in its paragraph as one thing: a run, a link, a control. */
function pieceOf(n: Named, i: number): number {
  let at = i;
  for (let p = n.t.parent[at] ?? -1; p >= 0 && n.name[p] !== "w:p"; p = n.t.parent[p] ?? -1) if (!OPEN.has(n.name[p] ?? "")) at = p;
  return at;
}

/** A run that holds nothing but one text, and no pending change of its look, can be cut in two. */
const cuttable = (n: Named, run: number, text: number): boolean =>
  n.name[run] === "w:r" && within(n, run).every((i) => (n.t.parent[i] !== run || i === text || n.name[i] === "w:rPr") && n.name[i] !== "w:rPrChange");

/** The living words of a story in reading order, a field's as one with its codes. */
function livingWords(n: Named): Living[] {
  const out: Living[] = [];
  let [depth, field, worded] = [0, -1, false];
  for (let i = 0; i < n.t.count; i++) {
    const type = n.name[i] === "w:fldChar" ? attr(n, i, "w", "fldCharType") : null;
    if (type === "begin" && depth++ === 0) [field, worded] = [pieceOf(n, i), false];
    if (type === "end" && depth > 0 && --depth === 0) {
      const to = pieceOf(n, i);
      if (worded && n.t.parent[field] === n.t.parent[to]) out.push({ from: field, to, text: null });
    }
    if (n.name[i] !== "w:t" || n.t.kind[i] !== TOKEN.start || !WORD.test(inner(n, i)) || takenBy(n, i, GONE)) continue;
    if (depth > 0) worded = true;
    else {
      const at = pieceOf(n, i);
      out.push({ from: at, to: at, text: cuttable(n, at, i) ? i : null });
    }
  }
  return out;
}

/** What a write puts its new markup in with: its stamp, and the ids of the second halves of what it splits. */
interface Writing {
  readonly stamp: TurnStamp;
  readonly fresh: () => number;
}

/** The outermost insertion around living words, or -1. */
function insertionOf(n: Named, at: Living): number {
  let out = -1;
  for (let p = n.t.parent[at.from] ?? -1; p >= 0 && n.name[p] !== "w:p"; p = n.t.parent[p] ?? -1) if (ADDING.has(n.name[p] ?? "")) out = p;
  return out;
}

/** The splice that puts `marks` before the last living word of `at`, or after its first (`after`), and in no insertion. */
function placed(n: Named, at: Living, marks: string, after: boolean, by: Writing): XmlSplice {
  const ins = insertionOf(n, at);
  if (ins < 0) return cutAt(n, at, marks, after);
  const beside = after ? elementRange(n.t, ins).to : elementRange(n.t, ins).from;
  const outside = { from: beside, to: beside, text: marks };
  const own = n.name[ins] === "w:ins" && n.t.parent[at.from] === ins && ownStamp(by.stamp, attr(n, ins, "w", "author"), attr(n, ins, "w", "date"));
  if (!own) return outside;
  const split = cutAt(n, at, `</${tagName(n.t, ins)}>${marks}${reopenTags(n.t, [ins], by.fresh)}`, after);
  // With nothing of the insertion on the other side of the marks, they stand beside it.
  const edge = n.t.start[after ? (n.t.pair[ins] ?? ins) : ins + 1];
  return split.from === split.to && split.from === edge ? outside : split;
}

/** The splice that puts `marks` before the last living word of `at`, or after its first (`after`), cut there where it can be. */
function cutAt(n: Named, at: Living, marks: string, after: boolean): XmlSplice {
  const beside = after ? elementRange(n.t, at.to).to : elementRange(n.t, at.from).from;
  const whole = { from: beside, to: beside, text: marks };
  if (at.text === null) return whole;
  const words = inner(n, at.text);
  const tokens = [...words.matchAll(/\S+/gu)].filter((m) => WORD.test(m[0]));
  const m = after ? tokens[0] : tokens.at(-1);
  const cut = m === undefined ? 0 : after ? m.index + m[0].length : m.index;
  if (words.slice(0, cut).trim() === "" || words.slice(cut).trim() === "") return whole;
  const [run, text] = [elementRange(n.t, at.from), elementRange(n.t, at.text)];
  const tag = tagName(n.t, at.text);
  const half = (part: string): string =>
    `${n.t.source.slice(run.from, text.from)}<${tag} xml:space="preserve">${part}</${tag}>${n.t.source.slice(text.to, run.to)}`;
  return { ...run, text: `${half(words.slice(0, cut))}${marks}${half(words.slice(cut))}` };
}

/** The marks of the thread `ids` in story `n`: its range starts, its range ends, and the runs of its references in a paragraph's own words. */
function marksOf(n: Named, ids: ReadonlySet<string>): { readonly starts: number[]; readonly ends: number[]; readonly refs: number[] } {
  const out = { starts: [] as number[], ends: [] as number[], refs: [] as number[] };
  for (let i = 0; i < n.t.count; i++) {
    const name = n.name[i];
    if (name !== "w:commentRangeStart" && name !== "w:commentRangeEnd" && name !== "w:commentReference") continue;
    if (!ids.has(attr(n, i, "w", "id") ?? "")) continue;
    const run = n.t.parent[i] ?? -1;
    if (name === "w:commentRangeStart") out.starts.push(i);
    else if (name === "w:commentRangeEnd") out.ends.push(i);
    else if (n.name[n.t.parent[run] ?? -1] === "w:p" && within(n, run).every((c) => c === i || n.t.parent[c] !== run || n.name[c] === "w:rPr")) out.refs.push(run);
  }
  return out;
}

/** The splices that widen the range of the thread `ids` in story `n`, and the word it reaches; null where there is none. */
function widened(n: Named, ids: ReadonlySet<string>, by: Writing): { readonly splices: XmlSplice[]; readonly word: string } | null {
  const { starts, ends, refs } = marksOf(n, ids);
  const [first, last] = [Math.min(...starts), Math.max(...ends)];
  if (starts.length === 0 || ends.length === 0 || last < first) return null;
  const [home, box] = [above(n, first, "w:p"), above(n, first, "w:txbxContent")];
  const living = livingWords(n).filter((l) => above(n, l.from, "w:txbxContent") === box);
  const before = living.findLast((l) => l.to < first && above(n, l.from, "w:p") === home);
  const at = before ?? living.find((l) => l.from > last);
  if (at === undefined) return null;
  // A reference stands after its range's end, as Word writes it.
  const cuts = (before === undefined ? [...ends, ...refs] : starts).map((i): XmlSplice => ({ ...elementRange(n.t, i), text: "" }));
  const words = (at.text === null ? "" : decodeText(inner(n, at.text))).split(/\s+/u).filter((x) => WORD.test(x));
  return {
    splices: [...cuts, placed(n, at, cuts.map((c) => n.t.source.slice(c.from, c.to)).join(""), before === undefined, by)],
    word: (before === undefined ? words[0] : words.at(-1)) ?? "",
  };
}

/** The w:ids of the comments that have a range in the document. */
const ranged = (doc: WDoc): Set<string> =>
  new Set(doc.stories.flatMap(({ named: n }) => n.name.flatMap((name, i) => (name === "w:commentRangeStart" ? [attr(n, i, "w", "id") ?? ""] : []))));

/** The threads of `now`, each by its w:ids, that Word's reader does not see and the write from `was` began or answered. */
function hidden(was: WDoc, now: WDoc): Set<string>[] {
  const alone = new Set([...struckRanges(now)].flatMap(([id, s]) => (s.kept === null && !s.moved ? [id] : [])));
  if (alone.size === 0) return [];
  const has = ranged(now);
  return [...Map.groupBy(now.comments.keys(), (id) => rootOf(now, id)).values()]
    .map((ids) => ids.filter((id) => has.has(id)))
    .filter((ids) => ids.length > 0 && ids.every((id) => alone.has(id)))
    .filter((ids) => ids.some((id) => !was.comments.has(id)))
    .map((ids) => new Set(ids));
}

/** A thread whose range reaches a living word now, by the w:id of its first comment. */
export interface Reached {
  readonly id: string;
  readonly word: string;
}

/**
 * `doc`, written from `base`, with the range of each thread widened that the write began or answered on struck words
 * alone, the parts that changes, and those threads.
 */
export function rangesShown(base: OpenDocument, doc: OpenDocument, ctx: ApplyContext): { readonly doc: OpenDocument; readonly parts: PartName[]; readonly reached: readonly Reached[] } {
  const now = readDocument(doc);
  const threads = now.comments.size === 0 ? [] : hidden(readDocument(base), now);
  if (threads.length === 0) return { doc, parts: [], reached: [] };
  const ids = new RevisionIds(idFloor(doc, ctx.floor));
  const by: Writing = { stamp: ctx.stamp, fresh: () => ids.unrecorded() };
  let out = doc;
  const parts = new Set<PartName>();
  const reached: Reached[] = [];
  // With a living word in it, its end and reference come out of the deletion they stood in, as any comment's do.
  const outside = (xml: string, thread: ReadonlySet<string>): string => endsAfterDeletion(xml, (id) => thread.has(id), ctx.stamp, by.fresh);
  // One thread after the other: two may reach for one word, whose run the first one cuts.
  for (const thread of threads)
    for (const { part, named: n } of readDocument(out).stories) {
      const wider = widened(n, thread, by);
      const r = wider === null ? null : replaceParts(out, [{ part, text: outside(spliceXml(n.t.source, wider.splices), thread) }]);
      if (r?.ok !== true) continue;
      out = r.doc;
      parts.add(part);
      const [any] = thread;
      if (any !== undefined && wider !== null) reached.push({ id: rootOf(now, any), word: wider.word });
    }
  return { doc: out, parts: [...parts], reached };
}
