// The comments that `theirs` put in, took out, wrote anew or settled, in `now`: their marks go into the text with the
// paragraphs they stand in (paragraph.ts, carry.ts); here the parts that hold their words are brought up to that, and
// the marks of those taken out leave the text. At the end every comment stands on words of the text, or has left the file.
import type { OpenDocument } from "@agentic-office/contracts";
import type { TurnStamp } from "@agentic-office/types";
import { paraOf } from "../bring/atoms.ts";
import { commentWork, copyComments, type Brought } from "../bring/comments.ts";
import { commentsPart, commentsPartName, copiedComment } from "../bring/comment-xml.ts";
import { HexIds, PARA_LIMIT, usedIds } from "../comments/ids.ts";
import { commentPartEdits, type MarkedComment } from "../comments/parts.ts";
import { RelationshipIds, replaceParts, type PartEdit } from "../opc/index.ts";
import { commentText } from "../projection/blocks.ts";
import { attr, children, readDocument, type CommentInfo, type Named, type Story, type WDoc } from "../wml/index.ts";
import { elementRange, spliceXml, TOKEN, type XmlSplice } from "../xml/index.ts";
import type { PartKin } from "./onto.ts";

/** What `theirs` did to comments: each by its w:id in `theirs`, and one that `now` has by its w:id there. */
export interface Remarks {
  readonly added: readonly string[];
  /** Those of `now` that `theirs` has no more, with their ids in `base`; `went`: the line it is on went too, which may be all. */
  readonly gone: readonly { readonly base: string; readonly now: string; readonly went: boolean }[];
  /** Those of all three, by their ids in each, that `theirs` has on other words; `held`: `now` has said something to it since. */
  readonly moved: readonly { readonly base: string; readonly theirs: string; readonly now: string; readonly held: boolean }[];
  /** What `theirs` and `now` each said since `base`, by the ids there: who took out the line it is on had not seen it. */
  readonly newer: { readonly theirs: readonly string[]; readonly now: readonly string[] };
  readonly changed: readonly { readonly theirs: string; readonly now: string }[];
  readonly settled: readonly { readonly now: string; readonly done: boolean }[];
  /** The comments of all three, by their ids in each; `shifted`: `theirs` set it on other words of its line; `held`: on another line, where it stays for what `now` said to it. */
  readonly same: readonly { readonly base: string; readonly theirs: string; readonly now: string; readonly shifted: boolean; readonly held?: boolean }[];
}
export const NO_REMARKS: Remarks = { added: [], gone: [], moved: [], newer: { theirs: [], now: [] }, changed: [], settled: [], same: [] };

/** All words of a paragraph, those that a pending change strikes too. */
const lettersIn = (n: Named, p: number): string => {
  const { from, to } = elementRange(n.t, p);
  return [...n.t.source.slice(from, to).matchAll(/<w:(?:t|delText)\b[^>]*>([^<]*)</gu)].map((m) => m[1]).join("");
};
const MARK = /^w:comment(?:RangeStart|RangeEnd|Reference)$/u;
/** The elements of a part round the marks of these comments. */
export function roundMarks(n: Named, ids: ReadonlySet<string>): Set<number> {
  const out = new Set<number>();
  if (ids.size === 0 || !n.t.source.includes("<w:comment")) return out;
  n.name.forEach((name, i) => {
    if (!MARK.test(name) || !ids.has(attr(n, i, "w", "id") ?? "")) return;
    for (let at = n.t.parent[i] ?? -1; at >= 0; at = n.t.parent[at] ?? -1) out.add(at);
  });
  return out;
}

/** The paragraphs of a line that hold marks, by where in it they stand: the cell of a row, and the paragraph of that. */
function placesIn(n: Named, line: number, round: ReadonlySet<number>): string[] {
  if (n.name[line] === "w:p") return [""];
  return children(n, line).flatMap((c, k) => (!round.has(c) ? [] : n.name[c] === "w:p" ? [String(k)] : placesIn(n, c, round).map((x) => `${String(k)} ${x}`)));
}

/**
 * Those that `theirs` has on other words, told apart: where a line, or a cell of a row, that `base` has a mark of it on
 * still has one, the comment is where it was, on what is left of its words, and is one that is the same; `moved` keeps
 * those that went elsewhere.
 */
export function withMoved(ask: Remarks, { base, theirs }: { readonly base: WDoc; readonly theirs: WDoc }, parts: readonly PartKin[]): Remarks {
  // One of several lines that `theirs` has still some of was taken off them; else it goes with its line, or stays with it.
  const isOff = (c: Remarks["gone"][number]): boolean =>
    !c.went || parts.some((p) => {
      const b = base.stories.find((s) => s.scope === p.scope.base);
      const was = b === undefined ? new Set<number>() : roundMarks(b.named, new Set([c.base]));
      // A table that is there still says nothing of its rows.
      return [...p.theirs.keys()].some((x) => was.has(x) && b?.named.name[x] !== "w:tbl");
    });
  const gone = ask.gone.filter(isOff);
  if (ask.moved.length === 0) return { ...ask, gone };
  const isLeft = (c: Remarks["moved"][number]): boolean =>
    parts.some((p) => {
      const [b, t] = [base.stories.find((s) => s.scope === p.scope.base), theirs.stories.find((s) => s.scope === p.scope.theirs)];
      if (b === undefined || t === undefined) return false;
      const [was, is] = [roundMarks(b.named, new Set([c.base])), roundMarks(t.named, new Set([c.theirs]))];
      if ([...p.theirs].some(([x, y]) => was.has(x) && is.has(y) && placesIn(b.named, x, was).some((at) => placesIn(t.named, y, is).includes(at)))) return true;
      // Or one of the two reaches over a line that the other is on, from one before it to one after.
      const reach = (n: Named, id: string): readonly [number, number] => {
        const ends = n.name.flatMap((name, i) => (RANGE.test(name) && attr(n, i, "w", "id") === id ? [i] : []));
        return [ends[0] ?? 0, ends.at(-1) ?? 0];
      };
      const [[fromB, toB], [fromT, toT]] = [reach(b.named, c.base), reach(t.named, c.theirs)];
      if ([...p.theirs].some(([x, y]) => b.named.name[x] !== "w:tbl" && ((was.has(x) && fromT < y && y < toT) || (is.has(y) && fromB < x && x < toB)))) return true;
      // Struck whole as a tracked change it is no line, and holds its words still.
      const paras = (n: Named, round: ReadonlySet<number>): number[] => [...round].filter((el) => n.name[el] === "w:p");
      const old = paras(b.named, was).map((el) => lettersIn(b.named, el));
      return paras(t.named, is).some((el) => paraOf(t.named, el).mark?.kind === "del" && lettersIn(t.named, el) !== "" && old.includes(lettersIn(t.named, el)));
    });
  const left = ask.moved.flatMap((c) => (isLeft(c) ? [{ ...c, held: false }] : c.held ? [c] : []));
  return { ...ask, gone, moved: ask.moved.filter((c) => !left.some((x) => x.now === c.now)), same: [...ask.same, ...left.map((c) => ({ ...c, shifted: !c.held }))] };
}

/**
 * What a compare calls new, or gone to another line, that the other two files hold all the same in a paragraph which a
 * pending change strikes whole there: that has no line, and the comment comes back with its words. `isLine`: whether an
 * element of a part of `base` is on a line.
 */
export function withStruck(ask: Remarks, { base, theirs, now }: { readonly base: WDoc; readonly theirs: WDoc; readonly now: WDoc }, isLine: (s: Story, el: number) => boolean): Remarks {
  if (ask.added.length + ask.moved.length === 0) return ask;
  const said = (w: WDoc, id: string): string => [w.comments.get(id)?.author, w.comments.get(id)?.date, commentText(w, id)].join("\u0000");
  const known = new Set(ask.same.flatMap((c) => [`b ${c.base}`, `n ${c.now}`]));
  const like = (w: WDoc, side: string, id: string): string | undefined => {
    const alike = [...w.comments.keys()].filter((x) => !known.has(`${side} ${x}`) && said(w, x) === said(theirs, id));
    return alike.includes(id) ? id : alike[0];
  };
  const struck = (id: string): boolean =>
    base.stories.some((s) => s.named.name.some((name, i) => name === "w:commentReference" && attr(s.named, i, "w", "id") === id && !isLine(s, i)));
  const back = [...ask.added, ...ask.moved.map((c) => c.theirs)].flatMap((id) => {
    const [b, n] = [like(base, "b", id), like(now, "n", id)];
    return b === undefined || n === undefined || !struck(b) ? [] : [{ base: b, theirs: id, now: n, shifted: true }];
  });
  if (back.length === 0) return ask;
  const isBack = (key: "theirs" | "now", id: string): boolean => back.some((c) => c[key] === id);
  return { ...ask, added: ask.added.filter((id) => !isBack("theirs", id)), gone: ask.gone.filter((c) => !isBack("now", c.now)), moved: ask.moved.filter((c) => !isBack("theirs", c.theirs)), same: [...ask.same, ...back] };
}

/**
 * `doc` is `now` with the text joined; `placed`: the ids there of the comments of `theirs` whose marks went in; `twice`:
 * by its id, the comment of `now` that a line put elsewhere as a tracked change has a copy of, as Word pastes one.
 */
export function withRemarks(doc: OpenDocument, theirs: OpenDocument, ask: Remarks, placed: ReadonlyMap<string, string>, twice: ReadonlyMap<string, string>, stamp: TurnStamp | null): OpenDocument | string {
  let out = doc;
  const [mine, own] = [readDocument(doc), readDocument(theirs)];
  const edited = (edits: readonly PartEdit[]): string | null => {
    const r = replaceParts(out, edits);
    if (!r.ok) return r.refusal.detail;
    out = r.doc;
    return null;
  };
  // One that went elsewhere leaves its old place once it stands at the new one.
  // One whose words are struck as a tracked change goes when that is accepted.
  const waits = (id: string): boolean =>
    stamp !== null && mine.stories.some(({ named: n }) => n.name.some((name, i) => {
      const p = name === "w:commentReference" && attr(n, i, "w", "id") === id ? paraRound(n, i) : -1;
      const mark = p < 0 ? null : paraOf(n, p).mark;
      return mark?.kind === "del" && mark.author === stamp.author && mark.date === stamp.date;
    }));
  const left = [...ask.gone.flatMap((c) => (waits(c.now) ? [] : [c.now])), ...ask.moved.flatMap((c) => (placed.has(c.theirs) ? [c.now] : []))];
  const gone = left.flatMap((id) => [...mine.comments.values()].filter((c) => c.id === id || c.replyTo === id));
  const ids = new Set(gone.map((c) => c.id));
  if (ids.size > 0) {
    const failed = edited(
      mine.stories.flatMap((s) => {
        const text = spliceXml(s.named.t.source, unmarked(s.named, ids));
        return text === s.named.t.source ? [] : [{ part: s.part, text }];
      }),
    );
    if (failed !== null) return failed;
  }
  const brought = [...placed].flatMap(([id, to]): Brought[] => {
    const from = own.comments.get(id);
    return from === undefined ? [] : [{ copy: 0, from, id: to, text: commentText(own, id) }];
  });
  for (const [id, now] of twice) {
    const from = mine.comments.get(now);
    if (from !== undefined && !ids.has(now)) brought.push({ copy: 1, from, id, text: commentText(mine, now) });
  }
  // An answer answers the comment that its own is here, whatever words each file has for that.
  const first = copyComments(mine, doc, own, theirs, 0);
  const matched = new Map([...first.matched, ...[...ask.same, ...ask.moved].map((c) => [c.theirs, c.now] as const)]);
  const copies = [{ ...first, matched, key: (id: string) => (matched.has(id) ? `f${matched.get(id) ?? ""}` : `c0:${id}`) }, { copy: 1, wdoc: mine, doc, key: (id: string) => `again:${id}`, matched: new Map<string, string>() }];
  const work = commentWork(doc, mine, copies, brought, [], () => false);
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

/** The splices that take the marks of comments out of a part's text, a reference with the run that holds it alone. */
const unmarked = (n: Named, ids: ReadonlySet<string>): XmlSplice[] =>
  n.name.flatMap((name, i): XmlSplice[] => (MARK.test(name) && ids.has(attr(n, i, "w", "id") ?? "") ? [{ ...elementRange(n.t, around(n, i)), text: "" }] : []));

/** A comment's mark, with the run that holds a reference alone, and with the change that holds that run alone. */
function around(n: Named, mark: number): number {
  const run = n.t.parent[mark] ?? -1;
  if (n.name[mark] !== "w:commentReference" || n.name[run] !== "w:r" || !children(n, run).every((c) => c === mark || n.name[c] === "w:rPr")) return mark;
  const change = n.t.parent[run] ?? -1;
  return /^w:(?:ins|del|moveFrom|moveTo)$/u.test(n.name[change] ?? "") && children(n, change).length === 1 ? change : run;
}

const NEW = new Set(["w:ins", "w:moveTo"]);
/** What a comment can stand on. */
const SHOWN = new Set(["w:t", "w:delText", "w:drawing", "w:pict", "w:object", "w:sym", "w:footnoteReference", "w:endnoteReference", "m:t"]);

/**
 * Each comment with its marks whole, now that lines went: one that begins on a line that went begins where the next one
 * does, one that ends there ends with the last one left, and one with nothing left to stand on leaves the file, with the
 * answers to it. `now`: a comment that had no place there is as it was.
 */
export function wholeRemarks(now: OpenDocument, doc: OpenDocument): OpenDocument | string {
  const [was, is] = [readDocument(now), readDocument(doc)];
  if (is.comments.size === 0) return doc;
  const placedIn = (w: WDoc): Set<string> => new Set(w.stories.flatMap(({ named: n }) => n.name.flatMap((name, i) => (name === "w:commentReference" ? [attr(n, i, "w", "id") ?? ""] : []))));
  const [had, has] = [placedIn(was), placedIn(is)];
  const rootOf = (id: string): string => {
    const up = is.comments.get(id)?.replyTo ?? null;
    return up !== null && is.comments.has(up) && up !== id ? up : id;
  };
  const known = new Set([...is.comments.keys()].filter((id) => had.has(id) || !was.comments.has(id)));
  const stands = new Set(has);
  // Between two lines a mark is on neither: one that a line left there goes to the next words, but for one that stood so.
  const between = new Set(was.stories.flatMap(({ named: n }) => n.name.flatMap((name, i) => (RANGE.test(name) && paraRound(n, i) < 0 ? [attr(n, i, "w", "id") ?? ""] : []))));
  const splices = new Map(is.stories.map((s) => [s, marksMended(s.named, known, stands, between)] as const));
  const gone = [...is.comments.values()].filter(({ id }) => known.has(id) && !stands.has(rootOf(id)) && (known.has(rootOf(id)) || !stands.has(id)));
  const ids = new Set(gone.map((c) => c.id));
  // An answer whose own marks went stands with its comment.
  const mute = [...known].filter((id) => !stands.has(id) && !ids.has(id));
  const edits = is.stories.flatMap((s): PartEdit[] => {
    const n = s.named;
    const answers = n.name.flatMap((name, i): XmlSplice[] => {
      const some = name === "w:commentReference" ? mute.filter((id) => rootOf(id) === attr(n, i, "w", "id")) : [];
      const { to } = elementRange(n.t, around(n, i));
      return some.length === 0 ? [] : [{ from: to, to, text: some.map(reference).join("") }];
    });
    const own = splices.get(s) ?? [];
    const all = [...own, ...answers, ...unmarked(n, ids).filter((x) => !own.some((y) => y.from === x.from && y.to === x.to))];
    return all.length === 0 ? [] : [{ part: s.part, text: spliceXml(n.t.source, all.sort((x, y) => x.from - y.from || x.to - y.to)) }];
  });
  return withoutThose(doc, edits, gone);
}

/** The file with these edits of its text, which take the marks of some comments out, and without the words of these. */
function withoutThose(doc: OpenDocument, edits: readonly PartEdit[], gone: readonly CommentInfo[]): OpenDocument | string {
  if (edits.length + gone.length === 0) return doc;
  const r = replaceParts(doc, edits);
  if (!r.ok) return r.refusal.detail;
  if (gone.length === 0) return r.doc;
  const parts = readDocument(doc).stories.filter((s) => /<w:commentReference\b/u.test(s.named.t.source)).map((s) => s.part);
  const without = replaceParts(r.doc, commentPartEdits(r.doc, { added: [], marked: [], gone }, parts));
  return without.ok ? without.doc : without.refusal.detail;
}

/** The file without these comments, their marks and the answers to them. */
export function withoutRemarks(doc: OpenDocument, ids: ReadonlySet<string>): OpenDocument | string {
  const { stories, comments } = readDocument(doc);
  const gone = [...comments.values()].filter((c) => ids.has(c.id) || (c.replyTo !== null && ids.has(c.replyTo)));
  const all = new Set(gone.map((c) => c.id));
  return withoutThose(doc, stories.flatMap((s) => {
    const splices = unmarked(s.named, all);
    return splices.length === 0 ? [] : [{ part: s.part, text: spliceXml(s.named.t.source, splices) }];
  }), gone);
}

const reference = (id: string): string => `<w:r><w:commentReference w:id="${id}"/></w:r>`;

const RANGE = /^w:commentRange(?:Start|End)$/u;
/** The paragraph an element stands in; -1 for none. */
function paraRound(n: Named, i: number): number {
  for (let at = n.t.parent[i] ?? -1; at >= 0; at = n.t.parent[at] ?? -1) if (n.name[at] === "w:p") return at;
  return -1;
}

/**
 * The splices that make the marks of these comments in one part whole; `stands` gets those that a reference is put in
 * for. `between`: those that may stand between two paragraphs.
 */
function marksMended(n: Named, ids: ReadonlySet<string>, stands: Set<string>, between: ReadonlySet<string>): XmlSplice[] {
  const { t } = n;
  const by = new Map<string, { s: number[]; e: number[]; r: number[] }>();
  n.name.forEach((name, i) => {
    const id = MARK.test(name) ? (attr(n, i, "w", "id") ?? "") : "";
    if (!ids.has(id)) return;
    const own = by.get(id) ?? { s: [], e: [], r: [] };
    by.set(id, own);
    own[name === "w:commentRangeStart" ? "s" : name === "w:commentRangeEnd" ? "e" : "r"].push(i);
  });
  const paraOf = (i: number): number => paraRound(n, i);
  const drop = (i: number): XmlSplice => ({ ...elementRange(t, around(n, i)), text: "" });
  const put = (at: number, text: string): XmlSplice => ({ from: at, to: at, text });
  /** Where the content of a paragraph begins and ends. */
  const begins = (p: number): number => {
    const pPr = children(n, p).find((c) => n.name[c] === "w:pPr");
    return pPr === undefined ? (t.start[p + 1] ?? 0) : elementRange(t, pPr).to;
  };
  const ends = (p: number): number => t.start[t.pair[p] ?? p] ?? 0;
  return [...by].flatMap(([id, { s, e, r }]): XmlSplice[] => {
    const [s0, e0, r0] = [s[0], e[0], r[0]];
    if (s.length === e.length && s.length <= 1 && r.length === 1) {
      if (s0 === undefined || e0 === undefined || r0 === undefined || between.has(id) || (paraOf(s0) >= 0 && paraOf(e0) >= 0)) return [];
      const words = n.name.flatMap((name, i) => (i > s0 && i < e0 && t.kind[i] === TOKEN.start && SHOWN.has(name) && paraOf(i) >= 0 ? [i] : []));
      const [first, last] = [words[0], words.at(-1)];
      if (first === undefined || last === undefined) return [];
      return [
        ...(paraOf(s0) >= 0 ? [] : [drop(s0), put(begins(paraOf(first)), `<w:commentRangeStart w:id="${id}"/>`)]),
        ...(paraOf(e0) >= 0 ? [] : [drop(e0), put(ends(paraOf(last)), `<w:commentRangeEnd w:id="${id}"/>`)]),
      ];
    }
    // Where a line came that it reached to in `theirs`, it has two ends there: the outer one stands. Its reference is the
    // one that no pending change put in, so that it is there whether that line stays or not.
    const [start, end, ref] = [s[0], e.at(-1), r.findLast((i) => !NEW.has(n.name[t.parent[t.parent[i] ?? -1] ?? -1] ?? "")) ?? r.at(-1)];
    const extra = [...s.slice(1), ...e.slice(0, -1), ...r.filter((i) => i !== ref)].map(drop);
    const open = `<w:commentRangeStart w:id="${id}"/>`;
    const close = `<w:commentRangeEnd w:id="${id}"/>`;
    if (ref !== undefined) {
      if (start !== undefined && end === undefined) return [...extra, start < ref ? put(elementRange(t, around(n, ref)).from, close) : drop(start)];
      if (start === undefined && end !== undefined) return [...extra, paraOf(end) < 0 ? drop(end) : put(begins(paraOf(end)), open)];
      return extra;
    }
    const mark = end ?? start;
    if (mark === undefined) return extra;
    const from = start ?? (paraOf(mark) < 0 ? mark : paraOf(mark));
    const to = end ?? (paraOf(mark) < 0 ? mark : (t.pair[paraOf(mark)] ?? mark));
    const words = n.name.flatMap((name, i) => (i > from && i < to && t.kind[i] === TOKEN.start && SHOWN.has(name) ? [i] : []));
    const last = words.at(-1);
    if (last === undefined) return [...s, ...e].map(drop);
    stands.add(id);
    const first = start === undefined ? [put(begins(paraOf(mark)), open)] : [];
    if (end !== undefined && paraOf(end) >= 0) return [...extra, ...first, put(elementRange(t, end).to, reference(id))];
    return [...extra, ...first, ...(end === undefined ? [] : [drop(end)]), put(ends(paraOf(last)), `${close}${reference(id)}`)];
  });
}
