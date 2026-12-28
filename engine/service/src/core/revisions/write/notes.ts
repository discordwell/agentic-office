// The passes after a decision. A footnote or endnote whose last reference the decision removed goes with it: rejecting
// an inserted reference removes its note, and so does accepting a deleted one (Word's reading). A comment whose
// reference went goes too, as Word deletes a comment with its mark, and so does one whose every marker went: with its
// range markers, its thread entries and its replies. A link or a content control the decision left empty goes:
// nothing shows it. A control of paragraphs that was itself put in or struck, as the ranges round its tags say, goes with
// those ranges, or stays without them once nothing in it is pending (17.13.5.4 to 17.13.5.7).
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { mainDocumentPart, packagePart, relationshipsOf, replaceParts } from "../../opc/index.ts";
import {
  asidesWithout,
  attr,
  children,
  nameElements,
  NOTE_PARTS,
  readDocument,
  related,
  type Named,
} from "../../wml/index.ts";
import { elementRange, spliceXml, TOKEN, type XmlSplice } from "../../xml/index.ts";
import { hasRun, MARKERS, openMarkers, source } from "./merges.ts";
import { Survivors } from "./survivors.ts";
import { holder, outermost, type Range } from "./taken.ts";

type Refs = { readonly fn: Set<string>; readonly en: Set<string> };

const REFERENCE: Readonly<Record<string, "fn" | "en">> = {
  "w:footnoteReference": "fn",
  "w:endnoteReference": "en",
};

/** The note ids every story part but the notes parts refers to. */
export function referencedNotes(doc: OpenDocument): Refs {
  const out: Refs = { fn: new Set(), en: new Set() };
  const main = mainDocumentPart(doc);
  const parts = [
    main,
    ...relationshipsOf(doc, main).flatMap((r) =>
      r.part !== null && /\/(header|footer)$/u.test(r.type) ? [r.part] : [],
    ),
  ];
  for (const part of parts) {
    const xml = packagePart(doc, part)?.xml;
    if (xml === null || xml === undefined) continue;
    const n = nameElements(xml.tokens);
    for (let i = 0; i < n.t.count; i++) {
      const kind = REFERENCE[n.name[i] ?? ""];
      if (kind !== undefined) out[kind].add(attr(n, i, "w", "id") ?? "");
    }
  }
  return out;
}

export interface Pass {
  doc: OpenDocument;
  readonly survivors: Map<PartName, Survivors>;
}
/** Writes a part's new text, as review.ts does. */
export type PartWriter = (doc: OpenDocument, part: PartName, text: string) => OpenDocument;

function named(doc: OpenDocument, part: PartName): Named | null {
  const xml = packagePart(doc, part)?.xml;
  return xml === null || xml === undefined ? null : nameElements(xml.tokens);
}

/** Removes elements whole, keeping the survivors of the part in step. */
function removeAll(
  pass: Pass,
  part: PartName,
  n: Named,
  splices: readonly XmlSplice[],
  w: PartWriter,
): void {
  if (splices.length === 0) return;
  const s = pass.survivors.get(part) ?? new Survivors(n);
  s.remove(n, splices);
  pass.survivors.set(part, s);
  pass.doc = w(pass.doc, part, spliceXml(n.t.source, splices));
}

/** Removes each normal note whose every reference the decision removed. */
export function notePass(pass: Pass, before: Refs, w: PartWriter): void {
  const after = referencedNotes(pass.doc);
  const main = mainDocumentPart(pass.doc);
  for (const kind of ["fn", "en"] as const) {
    const gone = [...before[kind]].filter((id) => !after[kind].has(id));
    if (gone.length === 0) continue;
    const k = NOTE_PARTS[kind];
    const part = related(relationshipsOf(pass.doc, main), k.rel);
    const n = part === null ? null : named(pass.doc, part);
    if (part === null || n === null) continue;
    const splices = children(n, n.t.root)
      .filter(
        (c) => n.name[c] === `w:${k.note}` && (attr(n, c, "w", "type") ?? "normal") === "normal",
      )
      .filter((c) => gone.includes(attr(n, c, "w", "id") ?? ""))
      .map((c) => ({ ...elementRange(n.t, c), text: "" }));
    removeAll(pass, part, n, splices, w);
  }
}

/**
 * `doc` without the notes that it refers to no more though `before` did, by "fn:<w:id>": a note goes with its mark also
 * where that was the author's own pending insertion, which leaves nothing struck for an acceptance to take.
 */
export function withoutLostNotes(before: OpenDocument, doc: OpenDocument): { readonly doc: OpenDocument; readonly keys: ReadonlySet<string> } {
  const [had, has] = [referencedNotes(before), referencedNotes(doc)];
  const keys = new Set((["fn", "en"] as const).flatMap((kind) => [...had[kind]].filter((id) => !has[kind].has(id)).map((id) => `${kind}:${id}`)));
  if (keys.size === 0) return { doc, keys };
  const pass: Pass = { doc, survivors: new Map() };
  notePass(pass, had, (d, part, text) => {
    const r = replaceParts(d, [{ part, text }]);
    if (!r.ok) throw new RangeError(`${part}: ${r.refusal.detail}`);
    return r.doc;
  });
  return { doc: pass.doc, keys };
}

const COMMENT_MARKS = new Set(["w:commentRangeStart", "w:commentRangeEnd", "w:commentReference"]);
const RANGE_MARKS = new Set(["w:commentRangeStart", "w:commentRangeEnd"]);
const REFERENCES = new Set(["w:commentReference"]);

/** The main part, its headers and footers, and its notes: the parts a comment's markers sit in. */
function commentStories(doc: OpenDocument): PartName[] {
  const main = mainDocumentPart(doc);
  const stories = /\/(header|footer|footnotes|endnotes)$/u;
  return [
    main,
    ...relationshipsOf(doc, main).flatMap((r) =>
      r.part !== null && stories.test(r.type) ? [r.part] : [],
    ),
  ];
}

/** The comment ids the elements named `names` carry in the story parts. */
function commentIds(doc: OpenDocument, names: ReadonlySet<string>): Set<string> {
  const out = new Set<string>();
  for (const part of commentStories(doc)) {
    const n = named(doc, part);
    if (n === null) continue;
    for (let i = 0; i < n.t.count; i++)
      if (names.has(n.name[i] ?? "")) out.add(attr(n, i, "w", "id") ?? "");
  }
  return out;
}

/** The comment ids a marker or a reference names in the main part, its headers and footers, and its notes. */
export const referredComments = (doc: OpenDocument): Set<string> => commentIds(doc, COMMENT_MARKS);

/** What a decision's comment pass compares with: the comments named before it, and those with a reference. */
export interface CommentsBefore {
  readonly named: ReadonlySet<string>;
  readonly referenced: ReadonlySet<string>;
}
export const commentsBefore = (doc: OpenDocument): CommentsBefore => ({
  named: referredComments(doc),
  referenced: commentIds(doc, REFERENCES),
});

/** The comments whose reference, or whose last marker, the decision removed, each with the replies under it. */
function droppedComments(doc: OpenDocument, before: CommentsBefore): Set<string> {
  const after = referredComments(doc);
  const refs = commentIds(doc, REFERENCES);
  const gone = new Set(
    [...before.named].filter(
      (id) => !after.has(id) || (before.referenced.has(id) && !refs.has(id)),
    ),
  );
  // Replies go only with a comment that went; with none, reading the whole document for them is wasted.
  if (gone.size === 0) return gone;
  const comments = readDocument(doc).comments;
  for (let grew = gone.size > 0; grew;) {
    grew = false;
    for (const c of comments.values())
      if (c.replyTo !== null && gone.has(c.replyTo) && !gone.has(c.id) && !after.has(c.id)) {
        gone.add(c.id);
        grew = true;
      }
  }
  return gone;
}

/** Removes the range markers the dropped comments left, so no block lists a comment that is gone. */
function rangePass(pass: Pass, gone: ReadonlySet<string>, w: PartWriter): void {
  for (const part of commentStories(pass.doc)) {
    const n = named(pass.doc, part);
    if (n === null) continue;
    const splices: XmlSplice[] = [];
    for (let i = 0; i < n.t.count; i++)
      if (RANGE_MARKS.has(n.name[i] ?? "") && gone.has(attr(n, i, "w", "id") ?? ""))
        splices.push({ ...elementRange(n.t, i), text: "" });
    removeAll(pass, part, n, splices, w);
  }
}

/**
 * Removes each dropped comment, its range markers, its commentsExtended, Ids and Extensible entries, and the entry of a
 * change set aside in it.
 */
export function commentPass(pass: Pass, before: CommentsBefore, w: PartWriter): void {
  const gone = droppedComments(pass.doc, before);
  if (gone.size === 0) return;
  rangePass(pass, gone, w);
  const infos = [...readDocument(pass.doc).comments.values()].filter((c) => gone.has(c.id));
  const paraIds = new Set(infos.map((c) => c.paraId).filter((p) => p !== ""));
  const durable = new Set(infos.flatMap((c) => (c.durableId === null ? [] : [c.durableId])));
  const rels = relationshipsOf(pass.doc, mainDocumentPart(pass.doc));
  const entries = [
    ["comments", "w:comment", (n: Named, c: number) => gone.has(attr(n, c, "w", "id") ?? "")],
    ["commentsExtended", "w15:commentEx", (n: Named, c: number) => has(paraIds, n, c, "w15")],
    ["commentsIds", "w16cid:commentId", (n: Named, c: number) => has(paraIds, n, c, "w16cid")],
    [
      "commentsExtensible",
      "w16cex:commentExtensible",
      (n: Named, c: number) => durable.has(attr(n, c, "w16cex", "durableId") ?? ""),
    ],
  ] as const;
  for (const [kind, name, goes] of entries) {
    const part = related(rels, kind);
    const n = part === null ? null : named(pass.doc, part);
    if (part === null || n === null) continue;
    const splices = children(n, n.t.root)
      .filter((c) => n.name[c] === name && goes(n, c))
      .map((c) => ({ ...elementRange(n.t, c), text: "" }));
    removeAll(pass, part, n, splices, w);
  }
  const asides = asidesWithout(pass.doc, infos);
  if (asides !== null) pass.doc = w(pass.doc, asides.part, asides.text);
}

const has = (ids: ReadonlySet<string>, n: Named, c: number, prefix: "w15" | "w16cid"): boolean =>
  ids.has((attr(n, c, prefix, "paraId") ?? "").toUpperCase());

interface Wrapper {
  readonly el: number;
  readonly content: number[];
  /** A control outside every paragraph, of paragraphs, rows or cells. */
  readonly block: boolean;
  /** The marks that its tags are inserted or deleted, round it and in it. */
  readonly ranges: readonly number[];
}
const TAG_RANGE = /^w:customXml(?:Ins|Del)Range(?:Start|End)$/u;
const REVISED = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo"]);

/** The marks at the sides of the control `sdt` whose other ends are in it, and those. */
function tagRanges(n: Named, sdt: number, body: readonly number[]): number[] {
  const id = (i: number): string => attr(n, i, "w", "id") ?? "";
  const inside = body.filter((c) => TAG_RANGE.test(n.name[c] ?? ""));
  if (inside.length === 0) return [];
  const beside = children(n, n.t.parent[sdt] ?? -1).filter((c) => TAG_RANGE.test(n.name[c] ?? ""));
  const pairs = inside.flatMap((c) => beside.filter((b) => id(b) === id(c)).map((b) => [b, c]));
  return pairs.flat();
}

function inParagraph(n: Named, i: number): boolean {
  for (let a = n.t.parent[i] ?? -1; a >= 0; a = n.t.parent[a] ?? -1)
    if (n.name[a] === "w:p") return true;
  return false;
}

/** A link, or a control: the wrappers a decision can empty. */
function wrappers(n: Named): Wrapper[] {
  const out: Wrapper[] = [];
  for (let i = 0; i < n.t.count; i++) {
    if (n.t.kind[i] !== TOKEN.start) continue;
    if (n.name[i] === "w:hyperlink") out.push({ el: i, content: children(n, i), block: false, ranges: [] });
    else if (n.name[i] === "w:sdt") {
      const body = children(n, i).find((c) => n.name[c] === "w:sdtContent");
      const inner = body === undefined ? [] : children(n, body);
      const block = !inParagraph(n, i);
      const ranges = tagRanges(n, i, inner);
      out.push({ el: i, content: inner.filter((c) => !ranges.includes(c)), block, ranges });
    }
  }
  return out;
}

/** Each wrapper outside the first pass's removed ranges, by kind in order: whether it may be left empty. */
export interface Emptied {
  readonly inline: readonly boolean[];
  readonly block: readonly boolean[];
  /** Whether a control, of words and of blocks, held a change that the decision decides, and whether one of blocks held words. */
  readonly within: readonly boolean[];
  readonly decided: readonly boolean[];
  readonly worded: readonly boolean[];
}

/**
 * Before a part's first pass: a link or an inline control the removals empty. A control of blocks is emptied by the
 * merges that take its paragraphs, after the first pass, so each that holds any is judged after every pass. The kinds
 * are matched apart, since a paragraph that goes whole takes its links along. `els`: the changes decided.
 */
export function emptied(n: Named, removed: readonly Range[], els: readonly number[]): Emptied {
  const outer = outermost(removed);
  const inside = (i: number): boolean => {
    const at = n.t.start[i] ?? 0;
    return holder(outer, { from: at, to: at + 1 }) !== null;
  };
  const kept = wrappers(n).filter((w) => !inside(w.el));
  const blocks = kept.filter((w) => w.block);
  const holds = (w: Wrapper): boolean => els.some((e) => e > w.el && e < (n.t.pair[w.el] ?? w.el));
  return {
    within: kept.filter((w) => !w.block).map((w) => w.ranges.length > 0 && holds(w)),
    decided: blocks.map(holds),
    worded: blocks.map((w) => hasRun(n, w.el)),
    inline: kept
      .filter((w) => !w.block)
      .map((w) => w.content.length > 0 && w.content.every(inside)),
    block: blocks.map((w) => w.content.length > 0),
  };
}

/** After every pass: removes the wrappers `before` marked emptied that are empty now, each kind matched by order. */
export function wrapperPass(pass: Pass, part: PartName, before: Emptied, w: PartWriter): void {
  if (![before.inline, before.block, before.within].some((x) => x.includes(true))) return;
  const n = named(pass.doc, part);
  if (n === null) return;
  const now = wrappers(n);
  const gone = (xs: readonly Wrapper[], flags: readonly boolean[]): Wrapper[] =>
    xs.length !== flags.length
      ? []
      : xs.filter((x, k) => flags[k] === true && x.content.every((c) => x.block && MARKERS.has(n.name[c] ?? "")));
  const blocks = now.filter((x) => x.block);
  const settled = (x: Wrapper): boolean => {
    for (let i = x.el; i < (n.t.pair[x.el] ?? x.el); i++) if (REVISED.has(n.name[i] ?? "")) return false;
    return true;
  };
  const same = blocks.length === before.decided.length;
  const done = blocks.filter((x, k) => same && before.decided[k] === true && x.ranges.length > 0 && settled(x));
  // One put in or struck goes with the last of its words too, whatever paragraph without any is left in it.
  const wordless = done.filter((x) => before.worded[blocks.indexOf(x)] === true && !hasRun(n, x.el));
  const empty = [...new Set([...gone(blocks, before.block), ...wordless])];
  const stays = done.filter((x) => !empty.includes(x));
  // A range's mark in an emptied control whose other end is elsewhere stays, where the control stood.
  const left = new Map(empty.map((x) => [x.el, openMarkers(n, x.content).map((c) => source(n, c)).join("")]));
  const inline = now.filter((x) => !x.block);
  const bare = gone(inline, before.inline);
  const kept = inline.length !== before.within.length ? [] : inline.filter((x, k) => before.within[k] === true && !bare.includes(x) && settled(x));
  const round = (x: Wrapper): number[] => x.ranges.filter((r) => r < x.el || r > (n.t.pair[x.el] ?? x.el));
  const splices = [
    ...bare.flatMap((x) => [x.el, ...round(x)]),
    ...kept.flatMap((x) => x.ranges),
    ...empty.flatMap((x) => [x.el, ...round(x)]),
    ...stays.flatMap((x) => x.ranges),
  ]
    .map((el) => ({ ...elementRange(n.t, el), text: left.get(el) ?? "" }))
    .sort((a, b) => a.from - b.from || b.to - a.to);
  // What stands in one that goes, goes with it.
  let end = -1;
  const apart = splices.filter((s) => (s.from < end ? false : ((end = s.to), true)));
  removeAll(pass, part, n, apart, w);
}
