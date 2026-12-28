// One of the two decks a comparison is of: its package and its model, and what a relationship of it leads to, said so
// that the same picture or address in two files is the same words, whatever its part is called.
import type { OpenDocument, OpenLimits, PackageRefusal } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { digest } from "@agentic-office/crypto/keyless";
import { openPackage, packagePart, partBytes, partStamp, partsLike, partXml, relationshipsOf, transitionalType } from "../opc/index.ts";
import { readDeck, withBuiltInStyles, type DeckModel } from "../pml/index.ts";
import type { XmlTokens } from "../xml/tokenize.ts";

export interface DeckSide {
  readonly doc: OpenDocument;
  /** With the table styles that PowerPoint has of its own and a file may only name. */
  readonly deck: DeckModel;
  /** The model as the file has it. */
  readonly asRead: DeckModel;
}

export type SideRead = { readonly ok: true; readonly side: DeckSide } | { readonly ok: false; readonly refusal: PackageRefusal };

/** `like`: a deck that is open, of which this may be another version. */
export function sideOf(bytes: Uint8Array, limits: OpenLimits, like?: OpenDocument): SideRead {
  const opened = like === undefined ? openPackage(bytes, limits, ["presentation"]) : openPackage(bytes, limits, ["presentation"], undefined, partsLike(like, limits));
  if (!opened.ok) return opened;
  const read = readDeck(opened.doc);
  return read.ok ? { ok: true, side: { doc: opened.doc, deck: withBuiltInStyles(read.model), asRead: read.model } } : read;
}

/** The tokens of a part that the deck was read from. */
export function tokensOf(s: Pick<DeckSide, "doc">, part: PartName): XmlTokens {
  const read = partXml(s.doc, part);
  if (read?.ok !== true) throw new Error(`${part} is not an XML part of the deck`);
  return read.xml.tokens;
}

/** A part's kind by its relationship's type: "image", "chart", "slide". */
export const relKind = (type: string): string => transitionalType(type).replace(/^.*\//u, "");

/** What tells a part's bytes from another's. */
export function bytesKey(doc: OpenDocument, part: PartName): string {
  const stamp = partStamp(doc, part);
  if (stamp !== null) return stamp;
  const b = partBytes(doc, part);
  return b?.ok === true ? digest("sha256", b.bytes) : "missing";
}

/**
 * Where a relationship leads, in words that say the same in both decks: an address, a slide's place in this deck by
 * `slideAt`, a picture's bytes. A part of another kind says its kind alone: what it holds is compared by itself.
 */
export function targetOf(s: DeckSide, part: PartName, id: string, slideAt: (part: PartName) => string): string {
  const rel = relationshipsOf(s.doc, part).find((r) => r.id === id);
  if (rel === undefined) return "nowhere";
  if (rel.part === null) return rel.target;
  const kind = relKind(rel.type);
  if (kind === "slide") return slideAt(rel.part);
  if (packagePart(s.doc, rel.part) === undefined) return "missing";
  return packagePart(s.doc, rel.part)?.xml == null ? bytesKey(s.doc, rel.part) : kind;
}

/** Whether a part of one deck and a part of the other hold the same bytes, whatever each is called. */
export function sameBytes(a: DeckSide, x: PartName, b: DeckSide, y: PartName): boolean {
  const [p, q] = [partStamp(a.doc, x), partStamp(b.doc, y)];
  if (p !== null && q !== null) return p === q;
  const [m, n] = [partBytes(a.doc, x), partBytes(b.doc, y)];
  // A part that both files name and neither holds.
  if (m === undefined && n === undefined) return true;
  return m?.ok === true && n?.ok === true && m.bytes.length === n.bytes.length && m.bytes.every((v, k) => v === n.bytes[k]);
}
