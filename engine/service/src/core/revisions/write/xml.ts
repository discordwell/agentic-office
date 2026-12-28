// New WordprocessingML, written under the prefix the part already binds to the WordprocessingML namespace at the
// element being changed, so the new markup needs no declaration of its own. Under a default namespace, attributes
// need a prefix, and each new revision element declares one.
import type { TurnStamp } from "@agentic-office/types";
import {
  attributesOf,
  escapeAttribute,
  escapeText,
  localName,
  namespaceOf,
  prefixOf,
  resolvePrefix,
  tagName,
  tokenText,
} from "../../xml/index.ts";
import type { XmlTokens } from "../../xml/index.ts";
import type { RevisionIds } from "./ids.ts";

export type RevisionTag = "ins" | "del" | "moveFrom" | "moveTo";

export interface W {
  /** The qualified name of a WordprocessingML element. */
  el(local: string): string;
  /** An element's attributes, and the declaration they need, if any. */
  attrs(values: Readonly<Record<string, string>>): string;
  /** A revision's attributes. */
  revision(id: number, stamp: TurnStamp): string;
}

/** The builder for new markup beside element `at`, in its namespace. */
export function wAt(t: XmlTokens, at: number): W {
  const prefix = prefixOf(tagName(t, at));
  const ns = resolvePrefix(t, at, prefix) ?? "";
  const el = (local: string): string => (prefix === "" ? local : `${prefix}:${local}`);
  const a = prefix === "" ? "wr" : prefix;
  const decl = prefix === "" ? ` xmlns:wr="${escapeAttribute(ns, '"')}"` : "";
  const attrs = (values: Readonly<Record<string, string>>): string =>
    decl +
    Object.entries(values)
      .map(([k, v]) => ` ${a}:${k}="${escapeAttribute(v, '"')}"`)
      .join("");
  return {
    el,
    attrs,
    revision: (id, stamp) => attrs({ id: `${id}`, author: stamp.author, date: stamp.date }),
  };
}

/** `<w:ins …>` or `<w:del …>`, with a new id. */
export function openRevision(w: W, tag: RevisionTag, ids: RevisionIds, stamp: TurnStamp): string {
  return `<${w.el(tag)}${w.revision(ids.next(), stamp)}>`;
}

export function closeRevision(w: W, tag: RevisionTag): string {
  return `</${w.el(tag)}>`;
}

/**
 * A new content control's markup in a tracked insertion: a range of its own says that its tags are inserted too, since
 * the w:ins round it says so of its runs alone (17.13.5.6 and 17.13.5.7).
 */
export const insertedControl =
  (w: W, ids: RevisionIds, stamp: TurnStamp) =>
  (xml: string): string => {
    const id = ids.unrecorded();
    return `<${w.el("customXmlInsRangeStart")}${w.revision(id, stamp)}/>${xml}<${w.el("customXmlInsRangeEnd")}${w.attrs({ id: `${id}` })}/>`;
  };

/**
 * A new content control round whole paragraphs, rows or cells, from its opening tags and closing ones round `inner`: a
 * range over each of the two says that they are inserted, as Word writes it.
 */
export function insertedRound(w: W, ids: RevisionIds, stamp: TurnStamp): (open: string, inner: string, close: string) => string {
  const range = insertedControl(w, ids, stamp);
  return (open, inner, close) => `${range(open)}${inner}${range(close)}`;
}

const REVISION_TAGS = new Set<string>(["ins", "del", "moveFrom", "moveTo"]);

/**
 * The start tags of `chain`, given innermost first, reopened outermost first after markup that splits them. A
 * revision's second half takes an id from `fresh`: two elements may not share one (ECMA-376 Part 1 17.13.5.18).
 */
export function reopenTags(t: XmlTokens, chain: readonly number[], fresh: () => number): string {
  return [...chain]
    .reverse()
    .map((a) => {
      const tag = tokenText(t, a);
      if (!REVISION_TAGS.has(localName(tagName(t, a)))) return tag;
      const ns = namespaceOf(t, a);
      const id = attributesOf(t, a).find(
        (x) =>
          localName(x.name) === "id" &&
          prefixOf(x.name) !== "" &&
          resolvePrefix(t, a, prefixOf(x.name)) === ns,
      );
      if (id === undefined) return tag;
      const from = id.valueStart - (t.start[a] ?? 0);
      const to = id.valueEnd - (t.start[a] ?? 0);
      return `${tag.slice(0, from)}${fresh()}${tag.slice(to)}`;
    })
    .join("");
}

/** A paragraph mark's revision, which marks the mark inserted or deleted: `<w:ins …/>` inside pPr/rPr. */
export function markRevision(w: W, tag: RevisionTag, ids: RevisionIds, stamp: TurnStamp): string {
  return `<${w.el(tag)}${w.revision(ids.next(), stamp)}/>`;
}

/** The mark of a cell deleted with its column. */
export const cellGone = (w: W, ids: RevisionIds, stamp: TurnStamp): string =>
  `<${w.el("cellDel")}${w.revision(ids.next(), stamp)}/>`;

/** One w:t or w:delText that reads back as `text`. */
export function textElement(w: W, text: string, deleted: boolean): string {
  const tag = w.el(deleted ? "delText" : "t");
  return `<${tag} xml:space="preserve">${escapeText(text)}</${tag}>`;
}

/**
 * The characters a run writes as an element of their own: ⇥ a tab, ↵ a line break, and the non-breaking and soft
 * hyphens as Word writes them, which the reader reads back as those characters (wml/inline.ts).
 */
const SIGNS: Readonly<Record<string, string>> = {
  "⇥": "tab",
  "↵": "br",
  "\u2011": "noBreakHyphen",
  "\u00ad": "softHyphen",
};

/** A run's content for text in match notation. */
export function runContent(w: W, text: string): string {
  return text
    .split(/([⇥↵\u2011\u00ad])/u)
    .filter((piece) => piece !== "")
    .map((piece) => {
      const sign = SIGNS[piece];
      return sign === undefined ? textElement(w, piece, false) : `<${w.el(sign)}/>`;
    })
    .join("");
}

/** A new run of text, with the run properties given as markup (or ""). */
export function newRun(w: W, rPr: string, text: string): string {
  return `<${w.el("r")}>${rPr}${runContent(w, text)}</${w.el("r")}>`;
}
