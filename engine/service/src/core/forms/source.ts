// The old deck kept beside a new one in its look, for what no layout holds: how its cards, tables and charts are drawn.
// It is that deck cut to the slides that show them, and those to the cards, tables and charts alone, each slide named by
// its form, their colours and faces said by the names the new deck's theme has for them, so markup taken from it means
// the same in the new one. It never enters the new deck.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { PartPlan } from "../deck-write/parts.ts";
import { openPackage, partXml, relationshipsOf, savePackage } from "../opc/index.ts";
import { DEFAULT_LIMITS } from "../opc/limits.ts";
import { readDeck, type DeckModel, type SlideModel } from "../pml/index.ts";
import { attr, kid, kids, P, relId } from "../pml/xml.ts";
import { elementRange } from "../xml/access.ts";
import { escapeAttribute } from "../xml/escape.ts";
import { spliceXml } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import type { Read } from "./read.ts";
import { seenOn } from "./seen.ts";
import { unitsOf, type Units } from "./units.ts";

/** A slide of the old deck that shows cards, figures, steps or numbered lines. */
export interface CardSlide {
  readonly slide: SlideModel;
  /** The name of its form, which is its layout's in the new deck. */
  readonly form: string;
  readonly units: Units;
}
export interface LikeDeck {
  readonly deck: DeckModel;
  readonly cards: readonly CardSlide[];
  tokens(part: PartName): XmlTokens;
}

/** The deck `likeSource` cut, or null where it does not read. */
export function readLike(bytes: Uint8Array): LikeDeck | null {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) return null;
  const read = readDeck(opened.doc);
  if (!read.ok) return null;
  const tokens = (part: PartName): XmlTokens => {
    const x = partXml(opened.doc, part);
    if (x?.ok !== true) throw new Error(`${part} is not an XML part of the deck`);
    return x.xml.tokens;
  };
  const deck = read.model;
  const cards = deck.slides.flatMap((slide, i) => {
    const units = unitsOf(seenOn(deck, slide, i, "").filter((s) => s.piece.table === null && s.piece.kind !== "chart"));
    const t = tokens(slide.part);
    const cSld = kid(t, t.root, "cSld", P);
    return units === null || cSld === undefined ? [] : [{ slide, form: attr(t, cSld, "name") ?? "", units }];
  });
  return { deck, cards, tokens };
}

/** What a slide shows that no layout holds the look of. */
const shown = (r: Read): Set<number> => new Set([...(r.units?.units.flat() ?? []), ...(r.units?.joins ?? []), ...r.tables, ...r.charts].map((s) => s.at));

/** The slide's markup with `name` as the slide's own, and none of its pieces but those shown. */
function cut(source: string, r: Read, name: string): string {
  const stays = shown(r);
  const gone = r.slide.pieces.flatMap((p, at) => (stays.has(at) ? [] : [{ from: p.src.from, to: p.src.to, text: "" }]));
  return spliceXml(source, gone).replace(/<((?:\w+:)?cSld)\b(?:\s+name="[^"]*")?/u, (_, el: string) => `<${el} name="${escapeAttribute(name)}"`);
}

/** The package cut to those slides, each named by its form and its markup through `inTheme`; null where none shows any. */
export function likeSource(doc: OpenDocument, deck: DeckModel, reads: readonly Read[], formOf: (r: Read) => string, inTheme: (r: Read) => (xml: string) => string): Uint8Array | null {
  const kept = reads.filter((r) => shown(r).size > 0);
  if (kept.length === 0) return null;
  const plan = new PartPlan(doc);
  const rels = relationshipsOf(doc, deck.part);
  const t = plan.tokens(deck.part);
  const list = kid(t, t.root, "sldIdLst", P);
  const stays = new Set(kept.map((r) => r.slide.part));
  for (const el of list === undefined ? [] : kids(t, list, "sldId", P)) {
    const rel = rels.find((r) => r.id === relId(t, el));
    if (rel?.part == null || stays.has(rel.part)) continue;
    plan.splice(deck.part, { ...elementRange(t, el), text: "" });
    plan.unrelate(deck.part, rel.id);
  }
  for (const r of kept) {
    const src = plan.tokens(r.slide.part).source;
    plan.splice(r.slide.part, { from: 0, to: src.length, text: inTheme(r)(cut(src, r, formOf(r))) });
    if (r.slide.notes === null) continue;
    for (const n of relationshipsOf(doc, r.slide.part)) if (n.part === r.slide.notes.part) plan.unrelate(r.slide.part, n.id);
  }
  const built = plan.build(true);
  return built.ok ? savePackage(built.doc) : null;
}
