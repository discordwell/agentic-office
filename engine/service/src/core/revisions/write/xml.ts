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
  /** A revision's attributes, and the declaration its attributes need, if any. */
  revision(id: number, stamp: TurnStamp): string;
}

/** The builder for new markup beside element `at`, in its namespace. */
export function wAt(t: XmlTokens, at: number): W {
  const prefix = prefixOf(tagName(t, at));
  const ns = resolvePrefix(t, at, prefix) ?? "";
  const el = (local: string): string => (prefix === "" ? local : `${prefix}:${local}`);
  const a = prefix === "" ? "wr" : prefix;
  const decl = prefix === "" ? ` xmlns:wr="${escapeAttribute(ns, '"')}"` : "";
  return {
    el,
    revision: (id, stamp) =>
      `${decl} ${a}:id="${id}" ${a}:author="${escapeAttribute(stamp.author, '"')}" ${a}:date="${escapeAttribute(stamp.date, '"')}"`,
  };
}

/** `<w:ins …>` or `<w:del …>`, with a new id. */
export function openRevision(w: W, tag: RevisionTag, ids: RevisionIds, stamp: TurnStamp): string {
  return `<${w.el(tag)}${w.revision(ids.next(), stamp)}>`;
}

export function closeRevision(w: W, tag: RevisionTag): string {
  return `</${w.el(tag)}>`;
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

/** One w:t or w:delText that reads back as `text`. */
export function textElement(w: W, text: string, deleted: boolean): string {
  const tag = w.el(deleted ? "delText" : "t");
  return `<${tag} xml:space="preserve">${escapeText(text)}</${tag}>`;
}

/** A run's content for text in match notation: ⇥ is a tab and ↵ a line break. */
export function runContent(w: W, text: string): string {
  return text
    .split(/([⇥↵])/u)
    .filter((piece) => piece !== "")
    .map((piece) =>
      piece === "⇥"
        ? `<${w.el("tab")}/>`
        : piece === "↵"
          ? `<${w.el("br")}/>`
          : textElement(w, piece, false),
    )
    .join("");
}

/** A new run of text, with the run properties given as markup (or ""). */
export function newRun(w: W, rPr: string, text: string): string {
  return `<${w.el("r")}>${rPr}${runContent(w, text)}</${w.el("r")}>`;
}
