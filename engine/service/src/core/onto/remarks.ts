// The comments that `theirs` put in, took out, wrote anew or settled, in `now`: their marks go into the text with the
// paragraphs they stand in (paragraph.ts, carry.ts); here the parts that hold their words are brought up to that, and
// the marks of those taken out leave the text.
import type { OpenDocument } from "@agentic-office/contracts";
import { commentWork, copyComments, type Brought } from "../bring/comments.ts";
import { commentsPart, commentsPartName, copiedComment } from "../bring/comment-xml.ts";
import { HexIds, PARA_LIMIT, usedIds } from "../comments/ids.ts";
import { commentPartEdits, type MarkedComment } from "../comments/parts.ts";
import { RelationshipIds, replaceParts, type PartEdit } from "../opc/index.ts";
import { elementText } from "../join/parts.ts";
import { commentText } from "../projection/blocks.ts";
import { attr, children, readDocument, type Named, type Story, type WDoc } from "../wml/index.ts";
import { elementRange, spliceXml, type XmlSplice } from "../xml/index.ts";

/** What `theirs` did to comments: each by its w:id in `theirs`, and one that `now` has by its w:id there. */
export interface Remarks {
  readonly added: readonly string[];
  /** The new answers to comments that `now` has: they stand on the words that those stand on there. */
  readonly answers: readonly { readonly theirs: string; readonly to: string }[];
  readonly gone: readonly string[];
  readonly changed: readonly { readonly theirs: string; readonly now: string }[];
  readonly settled: readonly { readonly now: string; readonly done: boolean }[];
  /** Those that `theirs` has on another line than they were: their marks alone go there, and who answered them still does. */
  readonly moved: readonly { readonly theirs: string; readonly now: string }[];
  /** The comments that somebody put into `now`, wrote anew or answered there, and that `theirs` has nowhere, by their ids in `now`: they keep the lines they are on. */
  readonly wrote: readonly string[];
  /** The comments of all three, by their ids in each; `shifted`: `theirs` set it on other words of its line. */
  readonly same: readonly { readonly base: string; readonly theirs: string; readonly now: string; readonly shifted: boolean }[];
}
export const NO_REMARKS: Remarks = { added: [], answers: [], gone: [], changed: [], settled: [], moved: [], wrote: [], same: [] };

/**
 * What a compare calls new, or gone to another line, that the other two files hold all the same in a paragraph which a
 * pending change strikes whole there: that has no line, and the comment comes back with its words. `isLine`: whether an
 * element of a part of `base` is on a line.
 */
export function withStruck(ask: Remarks, { base, theirs, now }: { readonly base: WDoc; readonly theirs: WDoc; readonly now: WDoc }, isLine: (s: Story, el: number) => boolean): Remarks {
  if (ask.added.length === 0) return ask;
  const said = (w: WDoc, id: string): string => [w.comments.get(id)?.author, w.comments.get(id)?.date, commentText(w, id)].join("\u0000");
  const known = new Set(ask.same.flatMap((c) => [`b ${c.base}`, `n ${c.now}`]));
  const like = (w: WDoc, side: string, id: string): string | undefined => {
    const alike = [...w.comments.keys()].filter((x) => !known.has(`${side} ${x}`) && said(w, x) === said(theirs, id));
    return alike.includes(id) ? id : alike[0];
  };
  const struck = (id: string): boolean =>
    base.stories.some((s) => s.named.name.some((name, i) => name === "w:commentReference" && attr(s.named, i, "w", "id") === id && !isLine(s, i)));
  const back = ask.added.flatMap((id) => {
    const [b, n] = [like(base, "b", id), like(now, "n", id)];
    return b === undefined || n === undefined || !struck(b) ? [] : [{ base: b, theirs: id, now: n, shifted: true }];
  });
  if (back.length === 0) return ask;
  const isBack = (key: "theirs" | "now", id: string): boolean => back.some((c) => c[key] === id);
  return { ...ask, added: ask.added.filter((id) => !isBack("theirs", id)), gone: ask.gone.filter((id) => !isBack("now", id)), same: [...ask.same, ...back] };
}

/** Which line a part's element is on, by its element; null for one that is on none, as in a paragraph with no words. */
export interface LinesOf {
  readonly line: (side: "base" | "theirs" | "now", s: Story, el: number) => number | null;
  /** The line that a line of `base` is in the other two; undefined for one that is gone there. */
  readonly pair: (side: "theirs" | "now", scope: Story["scope"], line: number) => number | undefined;
  /** Whether a line of `theirs` is one of `base`. */
  readonly had: (s: Story, line: number) => boolean;
  /** Whether what became of these lines is asked for. */
  readonly asked: (scope: Story["scope"], base: number | null, theirs: number | null) => boolean;
}

/**
 * The comments over several lines of which `theirs` took one out, or put one in, that they began or ended on: they stand
 * there on the lines that are left, or on the new one too, and would stay behind here with a line that goes. Those that
 * `now` has elsewhere itself stay where they are, and so do those in a line that was cut in two, or made one with another.
 */
export function withFollowing(ask: Remarks, docs: { readonly base: WDoc; readonly theirs: WDoc; readonly now: WDoc }, lines: LinesOf): Remarks {
  if (ask.same.length === 0) return ask;
  interface Mark {
    readonly s: Story;
    readonly line: number | null;
  }
  const marks = (side: "base" | "theirs" | "now"): Map<string, Mark> => {
    const out = new Map<string, Mark>();
    for (const s of docs[side].stories) {
      if (!s.named.t.source.includes("<w:comment")) continue;
      s.named.name.forEach((name, i) => {
        if (MARK.test(name)) out.set(`${name} ${attr(s.named, i, "w", "id") ?? ""}`, { s, line: lines.line(side, s, i) });
      });
    }
    return out;
  };
  const [inB, inT, inN] = [marks("base"), marks("theirs"), marks("now")];
  const reads = ({ s, line }: Mark): string => (line === null ? "" : elementText(s.named, line).replace(/<[^>]*>|\s/gu, ""));
  const follows = (c: Remarks["same"][number]): boolean =>
    ["w:commentRangeStart", "w:commentRangeEnd", "w:commentReference"].some((name) => {
      const [b, t, n] = [inB.get(`${name} ${c.base}`), inT.get(`${name} ${c.theirs}`), inN.get(`${name} ${c.now}`)];
      if (b === undefined || t === undefined || n === undefined || !lines.asked(b.s.scope, b.line, t.line)) return false;
      if (b.line === null) return t.line !== null && n.line === null;
      if (lines.pair("now", b.s.scope, b.line) !== n.line) return false;
      const there = lines.pair("theirs", b.s.scope, b.line);
      if (there === undefined) return !reads(t).includes(reads(b));
      return t.line !== null && t.line !== there && (lines.had(t.s, t.line) || reads(b) === reads({ s: t.s, line: there }));
    });
  const moved = ask.same.filter(follows);
  return moved.length === 0 ? ask : { ...ask, moved: [...ask.moved, ...moved.map(({ theirs, now }) => ({ theirs, now }))], same: ask.same.filter((c) => !moved.includes(c)) };
}
const MARK = /^w:comment(?:RangeStart|RangeEnd|Reference)$/u;

/** `doc` is `now` with the text joined; `placed`: the ids there of the comments of `theirs` whose marks went in. */
export function withRemarks(now: OpenDocument, doc: OpenDocument, theirs: OpenDocument, ask: Remarks, placed: ReadonlyMap<string, string>): OpenDocument | string {
  let out = doc;
  const [mine, own] = [readDocument(doc), readDocument(theirs)];
  const edited = (edits: readonly PartEdit[]): string | null => {
    const r = replaceParts(out, edits);
    if (!r.ok) return r.refusal.detail;
    out = r.doc;
    return null;
  };
  const gone = ask.gone.flatMap((id) => [...mine.comments.values()].filter((c) => c.id === id || c.replyTo === id));
  const ids = new Set(gone.map((c) => c.id));
  // The new marks of a comment that moved have the comment's own id once its old ones are gone; where they found no place,
  // or stand the wrong way round since the other side moved lines too, the old ones stay if those are whole.
  const kept = new Map<string, string>();
  const [marks, was] = ask.moved.length === 0 ? [new Map<string, Marks>(), new Map<string, Marks>()] : [marksIn(mine), marksIn(readDocument(now))];
  for (const c of ask.moved) {
    const to = placed.get(c.theirs);
    if (to === undefined) continue;
    const [here, old] = [marks.get(to), marks.get(c.now)];
    const goes = here !== undefined && here.references === 1 && (isWhole(here) || old === undefined || !isWhole(old) || !isWhole(was.get(c.now)));
    if (goes) kept.set(to, c.now);
    ids.add(goes ? c.now : to);
  }
  // The answers that `now` has to a comment go where it goes.
  const [along, ofAnswers] = [[] as { theirs: string; to: string }[], new Map(placed)];
  const goesTo = new Set(kept.values());
  for (const c of mine.comments.values())
    if (c.replyTo !== null && goesTo.has(c.replyTo) && !goesTo.has(c.id) && !ids.has(c.id) && marks.has(c.id)) {
      ids.add(c.id);
      along.push({ theirs: `now ${c.id}`, to: c.replyTo });
      ofAnswers.set(`now ${c.id}`, c.id);
    }
  if (ids.size > 0) {
    const failed = edited(
      mine.stories.flatMap((s) => {
        const text = spliceXml(s.named.t.source, [...unmarked(s.named, ids), ...renamed(s.named, kept)]);
        return text === s.named.t.source ? [] : [{ part: s.part, text }];
      }),
    );
    if (failed !== null) return failed;
  }
  if (ask.answers.length + along.length > 0) {
    const failed = edited(
      readDocument(out).stories.flatMap((s) => {
        const beside = answering(s.named, [...ask.answers, ...along], ofAnswers);
        return beside.length === 0 ? [] : [{ part: s.part, text: spliceXml(s.named.t.source, beside) }];
      }),
    );
    if (failed !== null) return failed;
  }
  const brought = [...ask.added, ...ask.answers.map((a) => a.theirs)].flatMap((id): Brought[] => {
    const [from, to] = [own.comments.get(id), placed.get(id)];
    return from === undefined || to === undefined ? [] : [{ copy: 0, from, id: to, text: commentText(own, id) }];
  });
  const copy = copyComments(mine, doc, own, theirs, 0);
  const work = commentWork(doc, mine, [copy], brought, [], () => false);
  const marked: MarkedComment[] = ask.settled.flatMap(({ now, done }) => {
    const c = mine.comments.get(now);
    const last = c?.blocks.at(-1)?.at ?? null;
    if (c === undefined || (c.paraId === "" && last === null)) return [];
    const paraId = c.paraId === "" ? new HexIds(usedIds(doc).para, PARA_LIMIT).next(`settled:${now}`) : c.paraId;
    return [{ paraId, addParaIdAt: c.paraId === "" ? last : null, parent: null, done }];
  });
  if (brought.length + gone.length + marked.length + work.marked.length > 0) {
    const parts = mine.stories.filter((s) => /<w:commentReference\b/u.test(s.named.t.source)).map((s) => s.part);
    const failed = edited(commentPartEdits(out, { added: work.added, marked: [...work.marked, ...marked], gone }, parts));
    if (failed !== null) return failed;
  }
  for (const c of ask.changed) {
    const part = commentsPart(out);
    const [from, was] = [own.comments.get(c.theirs), readDocument(out).comments.get(c.now)];
    const el = part === null ? undefined : children(part.n, part.n.t.root).find((x) => part.n.name[x] === "w:comment" && attr(part.n, x, "w", "id") === c.now);
    if (part === null || from === undefined || was === undefined || el === undefined) continue;
    const into = { part: part.n, name: commentsPartName(out), para: new HexIds(usedIds(out).para, PARA_LIMIT), rels: new RelationshipIds(out) };
    const made = copiedComment(theirs, from, c.now, into);
    // It keeps the paragraph id by which its answers know it. One with links of its own keeps its old words.
    if (made.xml === null || made.links.length > 0) continue;
    const xml = was.paraId === "" ? made.xml : made.xml.replaceAll(made.paraId, was.paraId);
    const failed = edited([{ part: part.name, text: spliceXml(part.n.t.source, [{ ...elementRange(part.n.t, el), text: xml }]) }]);
    if (failed !== null) return failed;
  }
  return out;
}

/** The marks of a comment: how many of each, and where the first ones stand. */
interface Marks {
  starts: number;
  ends: number;
  references: number;
  start: number;
  end: number;
  reference: number;
}
function marksIn(w: WDoc): Map<string, Marks> {
  const out = new Map<string, Marks>();
  w.stories.forEach((s, k) => {
    // The parts follow each other, so that a place in one is no place in another.
    for (const m of s.named.t.source.matchAll(/<w:comment(RangeStart|RangeEnd|Reference)\b[^>]*\sw:id="([^"]*)"/gu)) {
      const own = out.get(m[2] ?? "") ?? { starts: 0, ends: 0, references: 0, start: 0, end: 0, reference: 0 };
      out.set(m[2] ?? "", own);
      const at = k * 1e9 + m.index;
      if (m[1] === "RangeStart" && own.starts++ === 0) own.start = at;
      if (m[1] === "RangeEnd" && own.ends++ === 0) own.end = at;
      if (m[1] === "Reference" && own.references++ === 0) own.reference = at;
    }
  });
  return out;
}
function paragraphOf(n: Named, el: number): number {
  let p = el;
  while (p >= 0 && n.name[p] !== "w:p") p = n.t.parent[p] ?? -1;
  return p;
}
const isWhole = (m: Marks | undefined): boolean => m !== undefined && m.starts === m.ends && m.starts <= 1 && m.references === 1 && m.start <= m.end && m.start <= m.reference;

/** The words that each comment stands on, by its id: what is between its marks in one part. */
function wordsUnder(w: WDoc): Map<string, string> {
  return new Map(
    w.stories.flatMap((s) => {
      const { source } = s.named.t;
      return [...source.matchAll(/<w:commentRangeStart\b[^>]*\sw:id="([^"]*)"[^>]*>/gu)].flatMap((m) => {
        const end = new RegExp(`<w:commentRangeEnd\\b[^>]*\\sw:id="${m[1] ?? ""}"`, "u").exec(source.slice(m.index));
        return end === null ? [] : [[m[1] ?? "", source.slice(m.index, m.index + end.index).replace(/<w:(?:delText|instrText)\b[^>]*>[^<]*|<[^>]*>/gu, "").trim()] as const];
      });
    }),
  );
}

/** `doc` with each answer on the words of its comment again, where it was in `now` and the comment's words were changed or went. */
export function withAnswers(now: OpenDocument, doc: OpenDocument): OpenDocument | string {
  const [mine, had] = [readDocument(doc), readDocument(now)];
  const replies = [...mine.comments.values()].filter((c) => c.replyTo !== null && had.comments.has(c.id));
  if (replies.length === 0) return doc;
  const [is, was, marks] = [wordsUnder(mine), wordsUnder(had), marksIn(mine)];
  const apart = replies.flatMap(({ id, replyTo }) =>
    replyTo !== null && marks.has(id) && isWhole(marks.get(replyTo)) && was.get(id) === was.get(replyTo) && is.get(id) !== is.get(replyTo) ? [{ theirs: id, to: replyTo }] : [],
  );
  if (apart.length === 0) return doc;
  const ids = new Set(apart.map((a) => a.theirs));
  const same = new Map(apart.map((a) => [a.theirs, a.theirs] as const));
  const r = replaceParts(
    doc,
    mine.stories.flatMap((s) => {
      const splices = [...unmarked(s.named, ids), ...answering(s.named, apart, same)];
      return splices.length === 0 ? [] : [{ part: s.part, text: spliceXml(s.named.t.source, splices) }];
    }),
  );
  return r.ok ? r.doc : r.refusal.detail;
}

/**
 * `doc` with the marks of its comments whole. Where both sides moved lines of one comment past each other, its end can
 * stand before its start: it stands on the words of the paragraph then that its reference is in.
 */
export function withWholeMarks(now: OpenDocument, doc: OpenDocument): OpenDocument | string {
  const [mine, had] = [readDocument(doc), readDocument(now)];
  if (had.comments.size === 0) return doc;
  const [marks, was] = [marksIn(mine), marksIn(had)];
  const [under, before] = [wordsUnder(mine), wordsUnder(had)];
  const none = (id: string): boolean => under.get(id) === "" && (before.get(id) ?? "") !== "";
  const broken = [...mine.comments.keys()].filter((id) => (!isWhole(marks.get(id)) || none(id)) && (!was.has(id) || isWhole(was.get(id))) && (marks.has(id) || was.has(id)));
  if (broken.length === 0) return doc;
  // One that has no mark left in any line went with its lines, and its answers with it.
  const held = new Set(
    mine.stories.flatMap(({ named: n }) => n.name.flatMap((name, i) => (MARK.test(name) && paragraphOf(n, i) >= 0 ? [attr(n, i, "w", "id") ?? ""] : []))),
  );
  const gone = broken.flatMap((id) => (held.has(id) ? [] : (mine.comments.get(id) ?? [])));
  const ids = new Set(broken.filter((id) => marks.has(id)));
  const runs = new Map(had.stories.flatMap(({ named: n }) => n.name.flatMap((name, i) => (name === "w:commentReference" ? [[attr(n, i, "w", "id") ?? "", elementText(n, n.t.parent[i] ?? i)] as const] : []))));
  const edits = mine.stories.flatMap(({ named: n, part }): PartEdit[] => {
    const splices = n.name.flatMap((name, i): XmlSplice[] => {
      const id = MARK.test(name) ? (attr(n, i, "w", "id") ?? "") : "";
      if (!ids.has(id)) return [];
      const p = paragraphOf(n, i);
      if (name !== "w:commentReference") {
        // The reference went with a line, and a half of the range is left: it is on the line that has that.
        const own = marks.get(id);
        if (own === undefined || own.references > 0 || p < 0 || (name === "w:commentRangeEnd" && own.starts > 0)) return [{ ...elementRange(n.t, i), text: "" }];
        const close = n.t.start[n.t.pair[p] ?? p] ?? 0;
        const pPr = children(n, p).find((c) => n.name[c] === "w:pPr");
        const open = pPr === undefined ? (n.t.start[p + 1] ?? 0) : elementRange(n.t, pPr).to;
        const [starts, reference] = [name === "w:commentRangeStart", runs.get(id) ?? `<w:r><w:commentReference w:id="${id}"/></w:r>`];
        return [
          ...(starts ? [] : [{ from: open, to: open, text: `<w:commentRangeStart w:id="${id}"/>` }, { ...elementRange(n.t, i), text: "" }]),
          { from: close, to: close, text: `<w:commentRangeEnd w:id="${id}"/>${reference}` },
        ];
      }
      const pPr = children(n, p).find((c) => n.name[c] === "w:pPr");
      const from = pPr === undefined ? (n.t.start[p + 1] ?? 0) : elementRange(n.t, pPr).to;
      let top = i;
      while ((n.t.parent[top] ?? -1) !== p && top >= 0) top = n.t.parent[top] ?? -1;
      const { from: to, to: past } = elementRange(n.t, top);
      if (p >= 0 && top >= 0 && n.name[top] === "w:r" && n.t.source.slice(from, to).replace(/<[^>]*>/gu, "").trim() === "") {
        // Nothing stands before it: it goes behind the words that follow.
        const close = n.t.start[n.t.pair[p] ?? p] ?? 0;
        return [{ from, to: from, text: `<w:commentRangeStart w:id="${id}"/>` }, { from: to, to: past, text: "" }, { from: close, to: close, text: `<w:commentRangeEnd w:id="${id}"/>${n.t.source.slice(to, past)}` }];
      }
      return p < 0 || top < 0 ? [] : [{ from, to: from, text: `<w:commentRangeStart w:id="${id}"/>` }, { from: to, to, text: `<w:commentRangeEnd w:id="${id}"/>` }];
    });
    return splices.length === 0 ? [] : [{ part, text: spliceXml(n.t.source, splices) }];
  });
  const r = replaceParts(doc, edits);
  if (!r.ok) return r.refusal.detail;
  if (gone.length === 0) return r.doc;
  const parts = readDocument(r.doc).stories.filter((s) => /<w:commentReference\b/u.test(s.named.t.source)).map((s) => s.part);
  const left = replaceParts(r.doc, commentPartEdits(r.doc, { added: [], marked: [], gone }, parts));
  return left.ok ? left.doc : left.refusal.detail;
}

/**
 * The splices that give the marks of comments other ids. A reference that came with a new line stands before the change
 * that puts the line in: the comment was there, and stays where that change is rejected.
 */
function renamed(n: Named, to: ReadonlyMap<string, string>): XmlSplice[] {
  if (to.size === 0) return [];
  const { source } = n.t;
  return n.name.flatMap((name, i): XmlSplice[] => {
    const id = MARK.test(name) ? to.get(attr(n, i, "w", "id") ?? "") : undefined;
    if (id === undefined) return [];
    const run = n.t.parent[i] ?? -1;
    const ins = n.t.parent[run] ?? -1;
    const first = name === "w:commentReference" && n.name[ins] === "w:ins" && children(n, ins)[0] === run;
    const { from, to: end } = elementRange(n.t, first ? run : i);
    const text = source.slice(from, end).replace(/(<w:comment[^>]*\sw:id=)"[^"]*"/u, `$1"${id}"`);
    if (!first) return [{ from, to: end, text }];
    const whole = elementRange(n.t, ins);
    return children(n, ins).length === 1 ? [{ ...whole, text }] : [{ from: whole.from, to: end, text: text + source.slice(whole.from, from) }];
  });
}

/** The splices that put the marks of answers beside those of the comments they are to. */
function answering(n: Named, answers: Remarks["answers"], placed: ReadonlyMap<string, string>): XmlSplice[] {
  const { source } = n.t;
  if (!source.includes("<w:comment")) return [];
  return n.name.flatMap((name, i): XmlSplice[] => {
    const own = MARK.test(name) ? attr(n, i, "w", "id") : undefined;
    const some = own === undefined ? [] : answers.flatMap((a) => (a.to === own ? (placed.get(a.theirs) ?? []) : []));
    if (some.length === 0) return [];
    const run = n.t.parent[i] ?? -1;
    const { from, to } = elementRange(n.t, name === "w:commentReference" && n.name[run] === "w:r" ? run : i);
    const xml = source.slice(from, to);
    return [{ from: to, to, text: some.map((id) => xml.replace(/(<w:comment[^>]*\sw:id=)"[^"]*"/u, `$1"${id}"`)).join("") }];
  });
}

/** The splices that take the marks of comments out of a part's text, a reference with the run that holds it alone. */
function unmarked(n: Named, ids: ReadonlySet<string>): XmlSplice[] {
  return n.name.flatMap((name, i): XmlSplice[] => {
    if (!MARK.test(name) || !ids.has(attr(n, i, "w", "id") ?? "")) return [];
    const run = n.t.parent[i] ?? -1;
    const alone = name === "w:commentReference" && n.name[run] === "w:r" && children(n, run).every((c) => c === i || n.name[c] === "w:rPr");
    const change = n.t.parent[run] ?? -1;
    const whole = alone && /^w:(?:ins|del|moveFrom|moveTo)$/u.test(n.name[change] ?? "") && children(n, change).length === 1;
    return [{ ...elementRange(n.t, whole ? change : alone ? run : i), text: "" }];
  });
}
