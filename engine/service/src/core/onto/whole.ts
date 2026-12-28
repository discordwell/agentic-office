// Comments and bookmarks whole at the end of a join: each half of a mark with its other, in their order, an answer on the
// words of its comment, and none on nothing. Where both sides moved lines of one past each other, or each took out one, what
// is left of it says where it stands; what `now` had broken itself is left as it is.
import type { OpenDocument } from "@agentic-office/contracts";
import { commentPartEdits } from "../comments/parts.ts";
import { elementText } from "../join/parts.ts";
import { replaceParts, type PartEdit } from "../opc/index.ts";
import { attr, children, readDocument, type Named, type WDoc } from "../wml/index.ts";
import { elementRange, spliceXml, type XmlSplice } from "../xml/index.ts";
import { answering, MARK, unmarked } from "./remarks.ts";

/** The marks of a comment: how many of each, and where the first ones stand. */
export interface Marks {
  starts: number;
  ends: number;
  references: number;
  start: number;
  end: number;
  reference: number;
}
export function marksIn(w: WDoc): Map<string, Marks> {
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
export const isWhole = (m: Marks | undefined): boolean => m !== undefined && m.starts === m.ends && m.starts <= 1 && m.references === 1 && m.start <= m.end && m.start <= m.reference;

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
 * `doc` with its bookmarks whole: one that lost its start or its end with a line is on what is left of the paragraph that
 * has the other, one name is there once, and what stands between paragraphs alone goes.
 */
export function withWholeBookmarks(now: OpenDocument, doc: OpenDocument): OpenDocument | string {
  const [mine, had] = [readDocument(doc), readDocument(now)];
  const was = new Set(had.stories.flatMap((s) => [...halvesIn(s.named)].flatMap(([id, h]) => (h.whole ? [] : [`${s.part} ${id}`]))));
  const twice = new Set<string>();
  const once = new Set<string>();
  for (const s of had.stories) for (const { name } of halvesIn(s.named).values()) if (once.size === once.add(name).size) twice.add(name);
  const names = new Set<string>();
  const edits = mine.stories.flatMap(({ named: n, part }): PartEdit[] => {
    const splices = [...halvesIn(n)].flatMap(([id, { name, starts, ends, whole }]): XmlSplice[] => {
      const again = name !== "" && !twice.has(name) && names.size === names.add(name).size;
      if ((whole && !again) || was.has(`${part} ${id}`)) return [];
      const all = [...starts, ...ends].map((el) => ({ ...elementRange(n.t, el), text: "" }));
      const el = [...starts, ...ends].find((x) => paragraphOf(n, x) >= 0);
      if (again || el === undefined || name === "") return all;
      const p = paragraphOf(n, el);
      const close = n.t.start[n.t.pair[p] ?? p] ?? 0;
      if (starts.includes(el)) return [...all.filter((s) => s.from !== elementRange(n.t, el).from), { from: close, to: close, text: `<w:bookmarkEnd w:id="${id}"/>` }];
      return all;
    });
    return splices.length === 0 ? [] : [{ part, text: spliceXml(n.t.source, splices) }];
  });
  if (edits.length === 0) return doc;
  const r = replaceParts(doc, edits);
  return r.ok ? r.doc : r.refusal.detail;
}
interface Halves {
  name: string;
  readonly starts: number[];
  readonly ends: number[];
  whole: boolean;
}
/** The bookmarks of a part by their ids, each with its marks by their elements. */
function halvesIn(n: Named): Map<string, Halves> {
  const out = new Map<string, Halves>();
  if (!n.t.source.includes("<w:bookmark")) return out;
  n.name.forEach((name, i) => {
    if (name !== "w:bookmarkStart" && name !== "w:bookmarkEnd") return;
    const id = attr(n, i, "w", "id") ?? "";
    const own = out.get(id) ?? { name: "", starts: [], ends: [], whole: false };
    out.set(id, own);
    own.name ||= attr(n, i, "w", "name") ?? "";
    (name === "w:bookmarkStart" ? own.starts : own.ends).push(i);
  });
  for (const h of out.values()) h.whole = h.starts.length === 1 && h.ends.length === 1 && (h.starts[0] ?? 0) < (h.ends[0] ?? 0);
  return out;
}
