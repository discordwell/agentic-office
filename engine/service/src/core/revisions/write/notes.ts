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
  placesAmong,
  placesOf,
  readDocument,
  related,
  type Named,
} from "../../wml/index.ts";
import { elementRange, spliceXml, TOKEN, type XmlSplice } from "../../xml/index.ts";
import { hasRun, MARKERS, openMarkers, source } from "./merges.ts";
import { nthOf, Survivors } from "./survivors.ts";
import { tagsRound } from "./tables.ts";
import { holder, outermost, type Range } from "./taken.ts";

type Refs = { readonly fn: Set<string>; readonly en: Set<string> };

const REFERENCES_OF = [
  ["w:footnoteReference", "fn"],
  ["w:endnoteReference", "en"],
] as const;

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
    for (const [name, kind] of REFERENCES_OF) for (const i of placesOf(n, name)) out[kind].add(attr(n, i, "w", "id") ?? "");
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
  notePass(pass, had, plainly);
  return { doc: pass.doc, keys };
}

const RANGE_MARKS = ["w:commentRangeStart", "w:commentRangeEnd"];
const REFERENCES = ["w:commentReference"];
const COMMENT_MARKS = [...RANGE_MARKS, ...REFERENCES];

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
function commentIds(doc: OpenDocument, names: readonly string[]): Set<string> {
  const out = new Set<string>();
  for (const part of commentStories(doc)) {
    const n = named(doc, part);
    if (n === null) continue;
    for (const i of placesAmong(n, names)) out.add(attr(n, i, "w", "id") ?? "");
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

const plainly: PartWriter = (doc, part, text) => {
  const r = replaceParts(doc, [{ part, text }]);
  if (!r.ok) throw new RangeError(`${part}: ${r.refusal.detail}`);
  return r.doc;
};

/** `doc` without the notes and the comments that `before` refers to and it no more, as where rows of a table went. */
export function withoutLostRemarks(before: OpenDocument, doc: OpenDocument): OpenDocument {
  const pass: Pass = { doc: withoutLostNotes(before, doc).doc, survivors: new Map() };
  commentPass(pass, commentsBefore(before), plainly);
  return pass.doc;
}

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
    for (const i of placesAmong(n, RANGE_MARKS))
      if (gone.has(attr(n, i, "w", "id") ?? "")) splices.push({ ...elementRange(n.t, i), text: "" });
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

/** A link or a control: what a decision can leave empty. */
interface Wrapper {
  readonly el: number;
  readonly content: number[];
  readonly isControl: boolean;
  /** A control outside every paragraph, of paragraphs, rows or cells. */
  readonly block: boolean;
  /** The marks that its tags are inserted or deleted, round it and in it. */
  readonly ranges: readonly number[];
}
const TAG_RANGE = /^w:customXml(?:Ins|Del)Range(?:Start|End)$/u;
const REVISED = new Set(["w:ins", "w:del", "w:moveFrom", "w:moveTo"]);

function inParagraph(n: Named, i: number): boolean {
  for (let a = n.t.parent[i] ?? -1; a >= 0; a = n.t.parent[a] ?? -1)
    if (n.name[a] === "w:p") return true;
  return false;
}

function wrappers(n: Named): Wrapper[] {
  const out: Wrapper[] = [];
  for (const i of placesAmong(n, ["w:hyperlink", "w:sdt"])) {
    if (n.t.kind[i] !== TOKEN.start) continue;
    if (n.name[i] === "w:hyperlink") out.push({ el: i, content: children(n, i), isControl: false, block: false, ranges: [] });
    else {
      const body = children(n, i).find((c) => n.name[c] === "w:sdtContent");
      const inner = body === undefined ? [] : children(n, body);
      const marks = inner.filter((c) => TAG_RANGE.test(n.name[c] ?? ""));
      const round = tagsRound(n, i);
      // The marks in it of a control that it holds are that one's.
      const own = marks.filter((c) => round.some((r) => attr(n, r, "w", "id") === attr(n, c, "w", "id")));
      out.push({ el: i, content: inner.filter((c) => !marks.includes(c)), isControl: true, block: !inParagraph(n, i), ranges: [...own, ...round] });
    }
  }
  return out;
}

/** What a decision may do to a wrapper that stands outside all that its first pass removes. */
interface Before {
  /** It may be left empty: a link or a control of words whose all goes, and any control of blocks, which merges empty later. */
  readonly empties: boolean;
  /** It holds a change that is decided. */
  readonly decided: boolean;
  /** Its tags are inserted or deleted; `goes`: the decision takes such a control out. */
  readonly tagged: boolean;
  readonly goes: boolean;
}
export interface Emptied {
  /** By a control's order among the part's controls. */
  readonly controls: ReadonlyMap<number, Before>;
  /** Of the links outside those ranges, in order. */
  readonly links: readonly boolean[];
}

/**
 * Before a part's first pass: the links and controls the decision can empty. A control of blocks is emptied by the
 * merges that take its paragraphs, after the first pass, so each that holds any is judged after every pass. A paragraph
 * that goes whole takes its links along. `els`: the changes decided, all accepted or all rejected.
 */
export function emptied(n: Named, removed: readonly Range[], els: readonly number[], accepted: boolean): Emptied {
  const outer = outermost(removed);
  const inside = (i: number): boolean => {
    const at = n.t.start[i] ?? 0;
    return holder(outer, { from: at, to: at + 1 }) !== null;
  };
  const kept = wrappers(n).filter((w) => !inside(w.el));
  const empties = (w: Wrapper): boolean => w.content.length > 0 && (w.block || w.content.every(inside));
  const taken = accepted ? "Del" : "Ins";
  return {
    links: kept.filter((w) => !w.isControl).map(empties),
    controls: new Map(
      kept.flatMap((w) =>
        w.isControl
          ? [[nthOf(n, "w:sdt", w.el), {
              empties: empties(w),
              decided: els.some((e) => e > w.el && e < (n.t.pair[w.el] ?? w.el)),
              tagged: w.ranges.length > 0,
              goes: w.ranges.some((r) => (n.name[r] ?? "").includes(`Xml${taken}Range`)),
            }] as const]
          : [],
      ),
    ),
  };
}

/**
 * After every pass: removes the wrappers that are empty now and could be left so, a control that holds such ones alone
 * among them, and a control put in or struck with the last of its words, whatever paragraph without any is left in it.
 * One that stays has no mark of its tags left. A control is known by what survived of the part, a link by its order.
 */
export function wrapperPass(pass: Pass, part: PartName, before: Emptied, w: PartWriter): void {
  const known = [...before.controls.values()];
  if (!before.links.includes(true) && !known.some((x) => x.empties || (x.decided && x.tagged))) return;
  const n = named(pass.doc, part);
  if (n === null) return;
  const survivors = pass.survivors.get(part);
  const all = wrappers(n);
  const was = new Map(
    all.flatMap((x) => {
      const now = nthOf(n, "w:sdt", x.el);
      const own = !x.isControl || now < 0 ? undefined : before.controls.get(survivors === undefined ? now : (survivors.old("w:sdt", now) ?? -1));
      return own === undefined ? [] : [[x.el, own] as const];
    }),
  );
  const settled = (x: Wrapper): boolean => {
    for (let i = x.el; i < (n.t.pair[x.el] ?? x.el); i++) if (REVISED.has(n.name[i] ?? "")) return false;
    return true;
  };
  const links = all.filter((x) => !x.isControl);
  const gone = new Set(links.flatMap((x, k) => (links.length === before.links.length && before.links[k] === true && x.content.length === 0 ? [x.el] : [])));
  // The inner ones first, as what stands round them is empty with them.
  for (const x of all.toReversed()) {
    const own = was.get(x.el);
    if (own === undefined) continue;
    const isBare = own.empties && x.content.every((c) => gone.has(c) || (x.block && MARKERS.has(n.name[c] ?? "")));
    if (isBare || (own.decided && own.goes && settled(x) && !hasRun(n, x.el))) gone.add(x.el);
  }
  const outside = (x: Wrapper): number[] => x.ranges.filter((r) => r < x.el || r > (n.t.pair[x.el] ?? x.el));
  // A range's mark in an emptied control whose other end is elsewhere stays, where the control stood.
  const text = (x: Wrapper): string => (x.block ? openMarkers(n, x.content).map((c) => source(n, c)).join("") : "");
  const splices = all.flatMap((x): XmlSplice[] => {
    const own = was.get(x.el);
    const drop = (els: readonly number[]): XmlSplice[] => els.map((el) => ({ ...elementRange(n.t, el), text: "" }));
    if (gone.has(x.el)) return [{ ...elementRange(n.t, x.el), text: text(x) }, ...drop(outside(x))];
    return own?.decided === true && own.tagged && settled(x) ? drop(x.ranges) : [];
  });
  // What stands in one that goes, goes with it.
  let end = -1;
  const apart = splices.sort((a, b) => a.from - b.from || b.to - a.to).filter((s) => (s.from < end ? false : ((end = s.to), true)));
  removeAll(pass, part, n, apart, w);
}
