// The run_rels holder: r:id and r:embed inside paragraphs (a:hlinkClick, a:hlinkHover, a:buBlip's a:blip) resolve in
// their slide's relationships. A paragraph moved or copied to another slide gets each relationship it names
// re-created in the target slide's relationships with a new id, the same type, the same target and the same
// TargetMode, and its r:id rewritten; a slide jump keeps its target slide. On a piece deleted, links inside it go
// with it: the writer drops every relationship no markup of the part names any more.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { relationshipsOf } from "../opc/index.ts";
import { A, R } from "../pml/xml.ts";
import { attributesOf } from "../xml/access.ts";
import { decodeAttribute } from "../xml/escape.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { PartPlan } from "../deck-write/parts.ts";
import { inSlide, NOTHING, type DeckReferenceHolder } from "./holders.ts";

/** The prefix the part's root binds to a namespace, or null. */
export function prefixFor(t: XmlTokens, uri: string): string | null {
  for (const a of attributesOf(t, t.root))
    if (a.name.startsWith("xmlns:") && decodeAttribute(a.raw) === uri) return a.name.slice(6);
  return null;
}

const escapeRe = (s: string): string => s.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");

export interface PartSide {
  readonly part: PartName;
  readonly t: XmlTokens;
}

/**
 * The paragraph's XML as it must read in `to`: each relationship it names re-created there (once per id), and the
 * DrawingML and relationship prefixes rewritten to the target part's. From and to the same part, it is unchanged.
 * `partFor`: the part the target's relationship goes to in place of the source's; one part keeps every other as it is.
 */
export function carryRelationships(
  doc: OpenDocument,
  plan: PartPlan,
  xml: string,
  from: PartSide,
  to: PartSide,
  partFor?: (type: string, part: PartName) => PartName,
): string {
  const same = from.part === to.part;
  if (same && partFor === undefined) return xml;
  let out = xml;
  const rFrom = prefixFor(from.t, R);
  const rTo = prefixFor(to.t, R) ?? "r";
  if (rFrom !== null) {
    const rels = relationshipsOf(doc, from.part);
    const made = new Map<string, string>();
    const re = new RegExp(`(\\s)${escapeRe(rFrom)}:([A-Za-z]+)="([^"]*)"`, "gu");
    out = out.replace(re, (whole, space: string, local: string, id: string) => {
      const rel = rels.find((r) => r.id === decodeAttribute(id));
      if (rel === undefined) return whole;
      let next = made.get(rel.id);
      if (next === undefined) {
        const part = rel.external || rel.part === null ? null : (partFor?.(rel.type, rel.part) ?? rel.part);
        next = same && part === rel.part ? rel.id : plan.relate(to.part, rel.type, part === null ? { url: rel.target } : { part });
        made.set(rel.id, next);
      }
      return `${space}${rTo}:${local}="${next}"`;
    });
    if (made.size > 0 && prefixFor(to.t, R) === null)
      out = out.replace(/^<([^\s/>]+)/u, `<$1 xmlns:r="${R}"`);
  }
  const aFrom = prefixFor(from.t, A);
  const aTo = prefixFor(to.t, A);
  if (aFrom !== null && aTo !== null && aFrom !== aTo)
    out = out.replace(new RegExp(`<(/?)${escapeRe(aFrom)}:`, "gu"), `<$1${aTo}:`);
  return out;
}

/**
 * Registered so a change that needs run_rels finds it, but answered outside the registry: a holder edits the slide
 * part's tokens of the draft before, and this work is neither. carryRelationships rewrites a paragraph's own XML as
 * move.ts and insert.ts write it into another part, adding to that part's relationships; the writer (parts.ts) drops
 * every relationship no markup names after a delete.
 */
export const RUN_RELS: DeckReferenceHolder = inSlide(
  "run_rels",
  ["piece_deleted", "paragraphs"],
  () => NOTHING,
);
