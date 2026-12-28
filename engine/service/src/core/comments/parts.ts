// The comment parts written: new comments appended to each part that holds a side of them, done flags set, and the
// parts a package lacks created, each with its relationship from the main part and its content type override. Parts
// are found through the main part's relationships, as the reader finds them (wml/stories.ts). A note part that holds
// a comment marker also relates the comments part: LibreOffice 24.2 finds a comment through the relationships of the
// part its reference is in, and does not load the file without one.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import {
  appendToRoot,
  freeName,
  mainDocumentPart,
  registryEdits,
  relationshipsOf,
  XML_DECLARATION as DECL,
  type FreshPart,
  type NewRelationship,
  type PartText,
} from "../opc/index.ts";
import { runContent } from "../revisions/write/xml.ts";
import {
  asidesWithout,
  attr,
  children,
  namedPart,
  related,
  type CommentInfo,
  type Named,
} from "../wml/index.ts";
import {
  elementRange,
  escapeAttribute,
  spliceXml,
  tagName,
  tokenText,
  type XmlSplice,
} from "../xml/index.ts";
import {
  COMMENT_PARTS,
  COMMENTS,
  NEW_PART_NAMESPACES,
  NS,
  type CommentPart,
  type Prefix,
} from "./names.ts";
import type { CommentLook } from "./look.ts";

export interface NewComment {
  readonly id: string;
  readonly author: string;
  /** The author's initials, "" for none. */
  readonly initials: string;
  readonly date: string;
  readonly text: string;
  readonly paraId: string;
  readonly durableId: string;
  /** The paraId of the comment it replies to. */
  readonly parent: string | null;
  readonly done: boolean;
  /** Its w:comment element whole, as another copy of the document holds it with new ids (core/bring); else made. */
  readonly xml?: string;
  /** The relationships of the comments part that `xml` names. */
  readonly links?: readonly NewRelationship[];
}
/** A comment of the base whose done flag is set, or that gains the paraId it lacked. */
export interface MarkedComment {
  readonly paraId: string;
  /** The comments-part token of its last paragraph, when that paragraph needs the paraId written. */
  readonly addParaIdAt: number | null;
  readonly parent: string | null;
  readonly done: boolean | null;
}
/** A comment of the base given other words: its paragraphs' tokens in the comments part, the last of which holds them. */
export interface RewordedComment {
  readonly paras: readonly number[];
  readonly text: string;
}
export interface PartsWork {
  readonly added: readonly NewComment[];
  readonly marked: readonly MarkedComment[];
  /** Comments of the base a deleted thread takes, which every part loses, the entry of a change one set aside too. */
  readonly gone?: readonly CommentInfo[];
  readonly reworded?: readonly RewordedComment[];
  /** The styles a new comment's paragraph and reference take (look.ts); none named when absent. */
  readonly look?: CommentLook;
}
export type { PartText };

const NO_LOOK: CommentLook = { text: null, ref: null };

const q = (value: string): string => `"${escapeAttribute(value, '"')}"`;
/** A letter of a right-to-left script: Hebrew, Arabic, Syriac, Thaana and their presentation forms. */
const RTL = /[֐-ࣿיִ-﷿ﹰ-ﻼ]/u;

/** The prefix a part binds to a namespace at an element, or a declaration for one it does not bind. */
function prefixes(n: Named | null, at: number): (p: Prefix) => { p: string; decl: string } {
  return (canon) => {
    for (const [prefix, c] of n?.scope[at] ?? [])
      if (c === canon && prefix !== "") return { p: prefix, decl: "" };
    return { p: canon, decl: n === null ? "" : ` xmlns:${canon}="${NS[canon]}"` };
  };
}

function commentXml(c: NewComment, ns: ReturnType<typeof prefixes>, look: CommentLook): string {
  if (c.xml !== undefined) return c.xml;
  const w = ns("w");
  const w14 = ns("w14");
  const el = (local: string): string => `${w.p}:${local}`;
  return (
    `<${el("comment")}${w.decl}${w14.decl} ${el("id")}=${q(c.id)} ${el("author")}=${q(c.author)} ${el("date")}=${q(c.date)}` +
    `${c.initials === "" ? "" : ` ${el("initials")}=${q(c.initials)}`}>` +
    `<${el("p")} ${w14.p}:paraId=${q(c.paraId)}>${paragraphInner(c.text, el, look)}</${el("p")}>` +
    `</${el("comment")}>`
  );
}

/** What a comment's paragraph of these words holds. */
function paragraphInner(text: string, el: (local: string) => string, look: CommentLook): string {
  // Words in a right-to-left script read right to left, as Word sets a comment typed in one (a Hebrew form).
  const rtl = RTL.test(text);
  const runPr = rtl ? `<${el("rPr")}><${el("rtl")}/></${el("rPr")}>` : "";
  const runs = `<${el("r")}>${runPr}${runContent({ el, attrs: () => "", revision: () => "" }, text)}</${el("r")}>`;
  const style = look.text === null ? "" : `<${el("pStyle")} ${el("val")}=${q(look.text)}/>`;
  const inner = `${style}${rtl ? `<${el("bidi")}/>` : ""}`;
  const pPr = inner === "" ? "" : `<${el("pPr")}>${inner}</${el("pPr")}>`;
  const rPr =
    look.ref === null
      ? ""
      : `<${el("rPr")}><${el("rStyle")} ${el("val")}=${q(look.ref)}/></${el("rPr")}>`;
  return `${pPr}<${el("r")}>${rPr}<${el("annotationRef")}/></${el("r")}>${runs}`;
}

/** The splices that give a comment other words: its last paragraph keeps its tag, and so the id its thread knows it by. */
function rewordSplices(n: Named, { paras, text }: RewordedComment, look: CommentLook): XmlSplice[] {
  const last = paras.at(-1) ?? n.t.root;
  const range = elementRange(n.t, last);
  const tag = tokenText(n.t, last);
  const open = tag.replace(/\s*\/>$/u, ">");
  const name = tagName(n.t, last);
  const { p } = prefixes(n, last)("w");
  const inner = paragraphInner(text, (local) => `${p}:${local}`, look);
  return [
    ...paras.slice(0, -1).map((at) => ({ ...elementRange(n.t, at), text: "" })),
    { ...range, text: `${open}${inner}</${name}>` },
  ];
}

function exXml(
  paraId: string,
  parent: string | null,
  done: boolean,
  ns: ReturnType<typeof prefixes>,
) {
  const { p, decl } = ns("w15");
  const up = parent === null ? "" : ` ${p}:paraIdParent=${q(parent)}`;
  return `<${p}:commentEx${decl} ${p}:paraId=${q(paraId)}${up} ${p}:done="${done ? 1 : 0}"/>`;
}

function idXml(c: NewComment, ns: ReturnType<typeof prefixes>): string {
  const { p, decl } = ns("w16cid");
  return `<${p}:commentId${decl} ${p}:paraId=${q(c.paraId)} ${p}:durableId=${q(c.durableId)}/>`;
}

function extensibleXml(c: NewComment, ns: ReturnType<typeof prefixes>): string {
  const { p, decl } = ns("w16cex");
  return `<${p}:commentExtensible${decl} ${p}:durableId=${q(c.durableId)} ${p}:dateUtc=${q(c.date)}/>`;
}

const append = (n: Named, xml: string): XmlSplice => appendToRoot(n.t, xml);

/** A start or empty tag with one attribute set: replaced when it is there, added when it is not. */
function setAttribute(
  n: Named,
  el: number,
  canon: Prefix,
  local: string,
  value: string,
): XmlSplice {
  const tag = tokenText(n.t, el);
  const { p, decl } = prefixes(n, el)(canon);
  const has = new RegExp(`(\\s)${p}:${local}\\s*=\\s*(["'])[^"']*\\2`, "u");
  const from = n.t.start[el] ?? 0;
  const text = has.test(tag)
    ? tag.replace(has, `$1${p}:${local}=${q(value)}`)
    : tag.replace(/\s*(\/?)>$/u, `${decl} ${p}:${local}=${q(value)}$1>`);
  return { from, to: from + tag.length, text };
}

function existingEx(n: Named): Map<string, number> {
  const out = new Map<string, number>();
  for (const c of children(n, n.t.root))
    if (n.name[c] === "w15:commentEx") {
      const id = attr(n, c, "w15", "paraId");
      if (id !== undefined) out.set(id.toUpperCase(), c);
    }
  return out;
}

/** Each child of a part's root that a gone comment had: the element, the attribute that keys it, and the keys. */
const GONE_KEYS: Readonly<Record<CommentPart["kind"], readonly [string, Prefix, string]>> = {
  comments: ["w:comment", "w", "id"],
  commentsExtended: ["w15:commentEx", "w15", "paraId"],
  commentsIds: ["w16cid:commentId", "w16cid", "paraId"],
  commentsExtensible: ["w16cex:commentExtensible", "w16cex", "durableId"],
};

/** The splices that take a deleted thread's comments out of a part. */
function goneSplices(kind: CommentPart["kind"], n: Named | null, work: PartsWork): XmlSplice[] {
  const gone = work.gone ?? [];
  if (n === null || gone.length === 0) return [];
  const keyOf = (c: CommentInfo): string | null => {
    if (kind === "comments") return c.id;
    return kind === "commentsExtensible" ? c.durableId : c.paraId;
  };
  const keys = new Set(
    gone.flatMap((c) => {
      const key = keyOf(c);
      return key === null || key === "" ? [] : [key.toUpperCase()];
    }),
  );
  const [name, prefix, local] = GONE_KEYS[kind];
  return children(n, n.t.root).flatMap((el) => {
    const key = n.name[el] === name ? attr(n, el, prefix, local) : undefined;
    return key !== undefined && keys.has(key.toUpperCase())
      ? [{ ...elementRange(n.t, el), text: "" }]
      : [];
  });
}

/** The children each part gains, and the splices on elements it already has. */
function contentOf(
  kind: CommentPart["kind"],
  n: Named | null,
  work: PartsWork,
): { readonly xml: string; readonly splices: XmlSplice[] } {
  const ns = prefixes(n, n?.t.root ?? 0);
  switch (kind) {
    case "comments":
      return {
        xml: work.added.map((c) => commentXml(c, ns, work.look ?? NO_LOOK)).join(""),
        splices: [
          ...work.marked.flatMap((m) =>
            m.addParaIdAt === null || n === null
              ? []
              : [setAttribute(n, m.addParaIdAt, "w14", "paraId", m.paraId)],
          ),
          ...(work.reworded ?? []).flatMap((r) => (n === null ? [] : rewordSplices(n, r, work.look ?? NO_LOOK))),
        ],
      };
    case "commentsExtended": {
      const had = n === null ? new Map<string, number>() : existingEx(n);
      const splices: XmlSplice[] = [];
      const fresh: string[] = [];
      for (const m of work.marked) {
        const el = had.get(m.paraId);
        if (el !== undefined && n !== null && m.done !== null)
          splices.push(setAttribute(n, el, "w15", "done", m.done ? "1" : "0"));
        else if (el === undefined) fresh.push(exXml(m.paraId, m.parent, m.done === true, ns));
      }
      const added = work.added.map((c) => exXml(c.paraId, c.parent, c.done, ns));
      return { xml: [...fresh, ...added].join(""), splices };
    }
    case "commentsIds":
      return { xml: work.added.map((c) => idXml(c, ns)).join(""), splices: [] };
    case "commentsExtensible":
      return { xml: work.added.map((c) => extensibleXml(c, ns)).join(""), splices: [] };
  }
}

/** A person for each new author the package's people part lacks, when the package has one. */
function peopleEdit(doc: OpenDocument, main: PartName, work: PartsWork): PartText | null {
  const name = related(relationshipsOf(doc, main), "people");
  const n = namedPart(doc, name);
  if (name === null || n === null) return null;
  const known = new Set(children(n, n.t.root).map((c) => attr(n, c, "w15", "author") ?? ""));
  const { p, decl } = prefixes(n, n.t.root)("w15");
  const authors = [...new Set(work.added.map((c) => c.author))].filter((a) => !known.has(a));
  if (authors.length === 0) return null;
  const xml = authors
    .map(
      (a) =>
        `<${p}:person${decl} ${p}:author=${q(a)}><${p}:presenceInfo ${p}:providerId="None" ${p}:userId=${q(a)}/></${p}:person>`,
    )
    .join("");
  return { part: name, text: spliceXml(n.t.source, [append(n, xml)]) };
}

/** Every part edit the work needs: the comment parts, people, relationships and content types. `markerParts` names
 * each story part the work puts comment markers in. */
export function commentPartEdits(
  doc: OpenDocument,
  work: PartsWork,
  markerParts: readonly PartName[],
): PartText[] {
  const main = mainDocumentPart(doc);
  const rels = relationshipsOf(doc, main);
  const dir = main.slice(0, main.lastIndexOf("/") + 1);
  const out: PartText[] = [];
  const fresh: { part: CommentPart; name: PartName }[] = [];
  for (const part of COMMENT_PARTS) {
    const name = related(rels, part.kind);
    const n = namedPart(doc, name);
    const own = contentOf(part.kind, n, work);
    const xml = own.xml;
    const splices = [...own.splices, ...goneSplices(part.kind, n, work)];
    if (xml === "" && splices.length === 0) continue;
    if (name !== null && n !== null) {
      out.push({ part: name, text: spliceXml(n.t.source, [...splices, append(n, xml)]) });
      continue;
    }
    const made = freeName(doc, dir, part.file);
    fresh.push({ part, name: made });
    out.push({
      part: made,
      text: `${DECL}<${part.root} ${NEW_PART_NAMESPACES}>${xml}</${part.root}>`,
    });
  }
  const comments = fresh.find((f) => f.part === COMMENTS)?.name ?? related(rels, "comments");
  const notes =
    comments === null
      ? []
      : markerParts
          .filter(
            (part) => part !== main && related(relationshipsOf(doc, part), "comments") === null,
          )
          .map((part) => ({
            source: part,
            fresh: [],
            also: [{ type: COMMENTS.rel, part: comments }],
          }));
  const people = peopleEdit(doc, main, work);
  const made: FreshPart[] = fresh.map((f) => ({
    name: f.name,
    rel: f.part.rel,
    type: f.part.type,
  }));
  const links = work.added.flatMap((c) => c.links ?? []);
  const registry = registryEdits(doc, [
    ...(made.length === 0 ? [] : [{ source: main, fresh: made }]),
    ...notes,
    ...(comments === null || links.length === 0 ? [] : [{ source: comments, fresh: [], also: links }]),
  ]);
  const asides = asidesWithout(doc, work.gone ?? []);
  return [
    ...out,
    ...(people === null ? [] : [people]),
    ...(asides === null ? [] : [asides]),
    ...registry.edits,
  ];
}
