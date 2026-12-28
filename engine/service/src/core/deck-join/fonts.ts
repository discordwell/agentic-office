// The fonts packed in a deck: those that something of theirs is written in come along with it, and those that nothing is
// written in any more go again where theirs has them no more.
import type { OpenDocument } from "@agentic-office/contracts";
import { PartPlan } from "../deck-write/parts.ts";
import type { DeckSide } from "../deck-compare/side.ts";
import { packagePart, packageParts, relationshipsOf } from "../opc/index.ts";
import { layoutOf, masterOf } from "../pml/match.ts";
import type { SlideModel } from "../pml/index.ts";
import { attr, descendants, kid, nsAttr, P, R } from "../pml/xml.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { sourceOf } from "./body.ts";
import { PartEdit } from "./edit.ts";
import type { Merge } from "./merge.ts";

interface Font {
  readonly typeface: string;
  readonly el: number;
}
const fontsIn = (t: XmlTokens): Font[] =>
  descendants(t, t.root, "embeddedFont", P).flatMap((el) => {
    const font = kid(t, el, "font", P);
    const typeface = font === undefined ? undefined : attr(t, font, "typeface");
    return typeface === undefined ? [] : [{ typeface, el }];
  });

const isWrittenIn = (xml: string | undefined, font: Font): boolean => xml?.includes(`typeface="${font.typeface}"`) === true;

/** The slides of theirs of which something comes over, with what they stand on. */
function comingFrom(m: Merge): string[] {
  const { s } = m.theirs;
  const slides = new Set(m.t.acts.all.filter((a) => m.isWanted(a)).flatMap((a) => (a.b?.slide == null ? [] : [a.b.slide])));
  const parts = (slide: SlideModel): (string | null | undefined)[] => {
    const master = masterOf(s.deck, slide);
    return [slide.part, slide.notes?.part, layoutOf(s.deck, slide)?.part, master?.part, ...(master === null ? [] : relationshipsOf(s.doc, master.part).flatMap((r) => (r.type.endsWith("/theme") ? [r.part] : [])))];
  };
  return [...slides].flatMap((k) => (s.deck.slides[k] === undefined ? [] : parts(s.deck.slides[k]))).flatMap((part) => (part == null ? [] : (packagePart(s.doc, part)?.xml?.text ?? [])));
}

interface Deck {
  readonly part: DeckSide["deck"]["part"];
  readonly t: XmlTokens;
}

export function bringFonts(m: Merge): void {
  if (m.rule.rewritten) return;
  const [theirs, now, base] = [m.theirs, m.now, m.rule.a].map((x) => ({ part: x.s.deck.part, t: x.tokens(x.s.deck.part) })) as [Deck, Deck, Deck];
  const known = new Set([...fontsIn(base.t), ...fontsIn(now.t)].map((f) => f.typeface));
  const fonts = fontsIn(theirs.t).filter((f) => !known.has(f.typeface));
  if (fonts.length === 0) return;
  const texts = comingFrom(m);
  const came = fonts.filter((f) => texts.some((xml) => isWrittenIn(xml, f)));
  if (came.length === 0) return;
  const xml = came.map((f) => m.carrier.markup(sourceOf({ side: m.theirs, part: theirs.part }, f.el), theirs.part, now.part)).join("");
  const e = m.edit(now.part);
  const list = kid(now.t, now.t.root, "embeddedFontLst", P);
  const before = kid(now.t, now.t.root, "notesSz", P);
  if (list !== undefined) e.append(list, xml);
  else if (before !== undefined) e.after(before, `<p:embeddedFontLst>${xml}</p:embeddedFontLst>`);
}
/** The deck made without the fonts of the base that theirs has no more and that nothing in it is written in. */
export function withoutSpareFonts(m: Merge, doc: OpenDocument): { readonly doc: OpenDocument } | { readonly why: string } {
  const { part } = m.now.s.deck;
  const [had, has] = [m.rule.a, m.theirs].map((x) => new Set(fontsIn(x.tokens(x.s.deck.part)).map((f) => f.typeface))) as [Set<string>, Set<string>];
  const plan = new PartPlan(doc);
  const t = plan.tokens(part);
  const others = packageParts(doc).flatMap((p) => (p.name === part || p.xml === null ? [] : [p.xml.text]));
  const gone = m.rule.rewritten || doc === m.now.s.doc ? [] : fontsIn(t).filter((f) => had.has(f.typeface) && !has.has(f.typeface) && !others.some((xml) => isWrittenIn(xml, f)));
  if (gone.length === 0) return { doc };
  const e = new PartEdit(part, t);
  const list = kid(t, t.root, "embeddedFontLst", P);
  for (const f of gone)
    for (const el of ["regular", "bold", "italic", "boldItalic"].flatMap((k) => descendants(t, f.el, k, P))) {
      const id = nsAttr(t, el, R, "id");
      if (id !== undefined) plan.unrelate(part, id);
    }
  if (list !== undefined && gone.length === fontsIn(t).length) e.cut(list);
  else for (const f of gone) e.cut(f.el);
  for (const s of e.splices) plan.splice(part, s);
  const built = plan.build();
  return built.ok ? built : { why: built.refusal.detail };
}
