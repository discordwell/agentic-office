// The comments that `theirs` put in, took out, wrote anew or settled, in `now`: their marks go into the text with the
// paragraphs they stand in (paragraph.ts, carry.ts); here the parts that hold their words are brought up to that, and
// the marks of those taken out leave the text.
import type { OpenDocument } from "@agentic-office/contracts";
import { commentWork, copyComments, type Brought } from "../bring/comments.ts";
import { commentsPart, commentsPartName, copiedComment } from "../bring/comment-xml.ts";
import { HexIds, PARA_LIMIT, usedIds } from "../comments/ids.ts";
import { commentPartEdits, type MarkedComment } from "../comments/parts.ts";
import { RelationshipIds, replaceParts, type PartEdit } from "../opc/index.ts";
import { commentText } from "../projection/blocks.ts";
import { attr, children, readDocument, type Story, type WDoc } from "../wml/index.ts";
import { elementRange, spliceXml, type XmlSplice } from "../xml/index.ts";

/** What `theirs` did to comments: each by its w:id in `theirs`, and one that `now` has by its w:id there. */
export interface Remarks {
  readonly added: readonly string[];
  readonly gone: readonly string[];
  readonly changed: readonly { readonly theirs: string; readonly now: string }[];
  readonly settled: readonly { readonly now: string; readonly done: boolean }[];
  /** The comments of all three, by their ids in each; `shifted`: `theirs` set it on other words of its line. */
  readonly same: readonly { readonly base: string; readonly theirs: string; readonly now: string; readonly shifted: boolean }[];
}
export const NO_REMARKS: Remarks = { added: [], gone: [], changed: [], settled: [], same: [] };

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

/** `doc` is `now` with the text joined; `placed`: the ids there of the comments of `theirs` whose marks went in. */
export function withRemarks(doc: OpenDocument, theirs: OpenDocument, ask: Remarks, placed: ReadonlyMap<string, string>): OpenDocument | string {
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
  if (ids.size > 0) {
    const failed = edited(
      mine.stories.flatMap((s) => {
        const text = spliceXml(s.named.t.source, unmarked(s.named, ids));
        return text === s.named.t.source ? [] : [{ part: s.part, text }];
      }),
    );
    if (failed !== null) return failed;
  }
  const brought = ask.added.flatMap((id): Brought[] => {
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

/** The splices that take the marks of comments out of a part's text, a reference with the run that holds it alone. */
function unmarked(n: Parameters<typeof children>[0], ids: ReadonlySet<string>): XmlSplice[] {
  return n.name.flatMap((name, i): XmlSplice[] => {
    if (!/^w:comment(?:RangeStart|RangeEnd|Reference)$/u.test(name) || !ids.has(attr(n, i, "w", "id") ?? "")) return [];
    const run = n.t.parent[i] ?? -1;
    const alone = name === "w:commentReference" && n.name[run] === "w:r" && children(n, run).every((c) => c === i || n.name[c] === "w:rPr");
    const change = n.t.parent[run] ?? -1;
    const whole = alone && /^w:(?:ins|del|moveFrom|moveTo)$/u.test(n.name[change] ?? "") && children(n, change).length === 1;
    return [{ ...elementRange(n.t, whole ? change : alone ? run : i), text: "" }];
  });
}
