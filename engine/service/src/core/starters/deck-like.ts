// A new deck in another deck's look (`ao new --like`): the other deck's package with its slides gone. Its masters and
// layouts, its themes, slide size, table styles, embedded fonts and the pictures on its masters stay byte for byte but
// for what is of the old deck: tags other programs left on them, and links to a slide that is gone. A master with no
// layout, which no slide can take, goes. None of the old deck's words stays but those its masters and layouts draw:
// its slides, notes, comments, sections, custom shows and properties go, with the words a printed notes page or
// handout takes from it. The settings of the old deck's showing and printing go too, as does the password that guards
// its changes. A template, a show or a deck with macros gives a plain deck, without the macros. The parts nothing of
// this names go last.
import type { OpenDocument, PackageRefusal } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { prefixFor } from "../deck-refs/run-rels.ts";
import { dropAttribute, insertFirst, prefixed } from "../deck-refs/xml-edits.ts";
import { switched } from "../deck-ops/slides/footer-places.ts";
import { PartPlan, relType } from "../deck-write/parts.ts";
import type { SlotRole } from "../deck-write/own-cards/slots.ts";
import { cardParts } from "../deck-write/own-cards/taken.ts";
import { dropUnnamed } from "../deck-write/unnamed-rels.ts";
import {
  CONTENT_TYPES_PART,
  mainDocumentPart,
  nextPartName,
  openPackage,
  partBytes,
  partKey,
  partXml,
  relationshipsOf,
  replaceParts,
  savePackage,
  transitionalType,
  XML_DECLARATION,
  type Relationship,
} from "../opc/index.ts";
import { DEFAULT_LIMITS } from "../opc/limits.ts";
import { readableFeet } from "../forms/foot-ink.ts";
import { makeForms, readLike, type FormsMade } from "../forms/index.ts";
import { footersOn } from "../pieces/footers-on.ts";
import { readDeck, type DeckModel, type MasterModel } from "../pml/index.ts";
import { A, attr, descendants, kid, kids, P, R, relId } from "../pml/xml.ts";
import { lastSegment } from "../sml/kept-kinds.ts";
import { childElements, elementRange, localName, namespaceOf, tagName } from "../xml/access.ts";
import { spliceXml, type XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { notesMasterXml } from "./pptx-master.ts";

const PLAIN = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml";
const NOTES_MASTER = "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml";
const THEME = "application/vnd.openxmlformats-officedocument.theme+xml";
/** What the presentation part relates to that is of the look, by the last segment of the relationship's type. */
const LOOK = new Set(["slideMaster", "notesMaster", "handoutMaster", "theme", "tableStyles", "presProps", "font"]);
/** The presentation part's own elements that are of the old deck. */
const OF_THE_DECK = new Set(["custShowLst", "photoAlbum", "custDataLst", "modifyVerifier", "smartTags"]);
/** The one extension of the presentation part that stays: its guides, which are of the look. */
const GUIDES = "{EFAFB233-063F-42B5-8137-9DF3F51BA10A}";
/** How the old deck was shown, printed and published. */
const OF_THE_SHOW = new Set(["showPr", "prnPr", "htmlPubPr", "webPr"]);
/** The places of a notes page or a handout that hold the old deck's words. */
const PAGE_WORDS = new Set(["hdr", "ftr", "dt"]);

const kindOf = (r: Relationship): string => lastSegment(transitionalType(r.type));
const gone = (t: XmlTokens, el: number): XmlSplice => ({ ...elementRange(t, el), text: "" });

/** These cuts on one part, one inside another left to that other, and without the relationships they leave unnamed. */
function edit(plan: PartPlan, part: PartName, cuts: readonly XmlSplice[]): void {
  const splices = cuts.filter((s) => !cuts.some((o) => o !== s && o.from <= s.from && s.to <= o.to && o.to - o.from > s.to - s.from));
  for (const s of splices) plan.splice(part, s);
  if (splices.length > 0) dropUnnamed(plan, part, splices);
}

/** The slide list emptied, or put in where the deck has none, right after the lists of its masters. */
function noSlides(t: XmlTokens): XmlSplice[] {
  const list = kid(t, t.root, "sldIdLst", P);
  if (list !== undefined) return childElements(t, list).map((el) => gone(t, el));
  const last = childElements(t, t.root).filter((el) => /MasterIdLst$/u.test(tagName(t, el))).at(-1);
  const xml = `<${prefixed(t, t.root, "sldIdLst")}/>`;
  if (last === undefined) return [insertFirst(t, t.root, xml)];
  const { to } = elementRange(t, last);
  return [{ from: to, to, text: xml }];
}

/** The entries of the list of masters whose master has no layout. */
function emptyMasters(t: XmlTokens, deck: DeckModel, rels: readonly Relationship[]): number[] {
  const bare = new Set(deck.masters.filter((m) => m.layouts.length === 0).map((m) => partKey(m.part)));
  const list = kid(t, t.root, "sldMasterIdLst", P);
  if (list === undefined || bare.size === deck.masters.length) return [];
  return kids(t, list, "sldMasterId", P).filter((el) => {
    const part = rels.find((r) => r.id === relId(t, el))?.part ?? null;
    return part !== null && bare.has(partKey(part));
  });
}

function presentation(plan: PartPlan, deck: DeckModel): void {
  const t = plan.tokens(deck.part);
  const rels = relationshipsOf(plan.doc, deck.part);
  const ext = kid(t, t.root, "extLst", P);
  const exts = ext === undefined ? [] : childElements(t, ext);
  const others = exts.filter((el) => attr(t, el, "uri") !== GUIDES);
  const first = dropAttribute(t, t.root, "firstSlideNum");
  const splices = [
    ...(first === null ? [] : [first]),
    ...noSlides(t),
    ...emptyMasters(t, deck, rels).map((el) => gone(t, el)),
    ...childElements(t, t.root)
      .filter((el) => OF_THE_DECK.has(localName(tagName(t, el))))
      .map((el) => gone(t, el)),
    ...(ext !== undefined && others.length === exts.length ? [gone(t, ext)] : others.map((el) => gone(t, el))),
  ];
  edit(plan, deck.part, splices);
  for (const r of rels) if (!LOOK.has(kindOf(r))) plan.unrelate(deck.part, r.id);
}

/** A notes master where the old deck has none, in its first master's theme: a slide's notes need one. */
function notesMaster(plan: PartPlan, deck: DeckModel): void {
  const theme = deck.masters[0]?.theme.part ?? null;
  const bytes = theme === null ? undefined : partBytes(plan.doc, theme);
  const t = plan.tokens(deck.part);
  const masters = kid(t, t.root, "sldMasterIdLst", P);
  if (deck.notesMaster !== null || bytes?.ok !== true || masters === undefined) return;
  const part = nextPartName(plan.doc, "/ppt/notesMasters/", "notesMaster", "xml", []);
  const its = nextPartName(plan.doc, "/ppt/theme/", "theme", "xml", []);
  plan.add(part, `${XML_DECLARATION}${notesMasterXml()}`, NOTES_MASTER);
  plan.copy(its, bytes.bytes, THEME);
  plan.relate(part, relType("theme"), { part: its });
  const rel = plan.relate(deck.part, relType("notesMaster"), { part });
  const id = `<${prefixed(t, t.root, "notesMasterId")} ${prefixFor(t, R) ?? "r"}:id="${rel}"/>`;
  const list = prefixed(t, t.root, "notesMasterIdLst");
  const { to } = elementRange(t, masters);
  plan.splice(deck.part, { from: to, to, text: `<${list}>${id}</${list}>` });
}

/** The parts the look is read from: each master with its layouts, and the notes page's and the handout's masters. */
function lookParts(doc: OpenDocument, deck: DeckModel): { readonly slides: PartName[]; readonly pages: PartName[] } {
  const pages = relationshipsOf(doc, deck.part).flatMap((r) =>
    r.part !== null && /^(?:notes|handout)Master$/u.test(kindOf(r)) ? [r.part] : [],
  );
  return { slides: deck.masters.flatMap((m) => [m.part, ...m.layouts.map((l) => l.part)]), pages };
}

/** The tags other programs left on a master or layout, and its links to a slide. */
function ofTheDeck(doc: OpenDocument, part: PartName, t: XmlTokens): XmlSplice[] {
  const slides = new Set(relationshipsOf(doc, part).filter((r) => kindOf(r) === "slide").map((r) => r.id));
  const links = [...descendants(t, t.root, "hlinkClick", A), ...descendants(t, t.root, "hlinkHover", A)];
  return [
    ...descendants(t, t.root, "custDataLst", P),
    ...links.filter((el) => slides.has(relId(t, el) ?? "")),
  ].map((el) => gone(t, el));
}

/** The words of a notes page's or handout's header, footer and date: the paragraphs' runs, their look staying. */
function pageWords(t: XmlTokens): XmlSplice[] {
  return descendants(t, t.root, "sp", P).flatMap((sp) => {
    const ph = descendants(t, sp, "ph", P)[0];
    if (ph === undefined || !PAGE_WORDS.has(attr(t, ph, "type") ?? "")) return [];
    return descendants(t, sp, "p", A).flatMap((p) =>
      childElements(t, p).filter((el) => ["r", "fld", "br"].includes(localName(tagName(t, el)))),
    ).map((el) => gone(t, el));
  });
}

const refused = (r: PackageRefusal): string => r.detail;

/** The package as a plain deck: the content type of its main part, whatever it was, that of a .pptx. */
function plain(doc: OpenDocument): OpenDocument {
  const read = partXml(doc, CONTENT_TYPES_PART);
  if (read?.ok !== true) return doc;
  const t = read.xml.tokens;
  const main = partKey(mainDocumentPart(doc));
  const own = childElements(t, t.root).find((el) => partKey((attr(t, el, "PartName") ?? "") as PartName) === main);
  if (own === undefined || attr(t, own, "ContentType") === PLAIN) return doc;
  const { from, to } = elementRange(t, own);
  const text = t.source.slice(from, to).replace(/ContentType=(["'])[^"']*\1/u, `ContentType="${PLAIN}"`);
  const r = replaceParts(doc, [{ part: CONTENT_TYPES_PART, text: spliceXml(t.source, [{ from, to, text }]) }]);
  return r.ok ? r.doc : doc;
}

/** How many cards the slide of a form has, whether one under the other, and what each holds. */
export interface FormCards {
  readonly count: number;
  readonly column: boolean;
  readonly parts: readonly SlotRole[];
}

/** A deck with no slide in the look of another, with both as read. */
export interface MadeLikeDeck {
  readonly bytes: Uint8Array;
  readonly was: DeckModel;
  readonly now: DeckModel;
  /** The other deck's package, for what its slides hold. */
  readonly of: OpenDocument;
  /** The forms its slides have, and those of them that are layouts now. */
  readonly forms: FormsMade;
  /** The cards, figures, steps or lines each form with some has, by its name. */
  readonly cards: ReadonlyMap<string, FormCards>;
}

function cardsIn({ made, source }: FormsMade): Map<string, FormCards> {
  const like = source === null ? null : readLike(source);
  const out = new Map<string, FormCards>();
  for (const x of like?.cards ?? []) {
    const count = x.units.units.length;
    if (like === null || !made.has(x.form) || (out.get(x.form)?.count ?? 0) >= count) continue;
    out.set(x.form, { count, column: x.units.way === "column", parts: cardParts(like, x) });
  }
  return out;
}

/** The switches of a master with none that turn on for a slide made later what most of the old deck's slides show. */
function footersKept(t: XmlTokens, deck: DeckModel, m: MasterModel): XmlSplice[] {
  const on = m.hf === null ? footersOn(deck, m) : null;
  return on === null ? [] : switched(t, on, { ftr: on.ftr, sldNum: on.sldNum });
}

/** A deck in this one's look, or why this one cannot give it. */
export function pptxLike(bytes: Uint8Array): MadeLikeDeck | string {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) return refused(opened.refusal);
  const read = readDeck(opened.doc);
  if (!read.ok) return refused(read.refusal);
  const was = read.model;
  if (!was.masters.some((m) => m.layouts.length > 0)) return "it has no slide master with a layout, which every slide needs";
  const plan = new PartPlan(plain(opened.doc));
  notesMaster(plan, was);
  const forms = makeForms(plan, was);
  presentation(plan, was);
  const { slides, pages } = lookParts(opened.doc, was);
  for (const part of slides) edit(plan, part, ofTheDeck(opened.doc, part, plan.tokens(part)));
  for (const m of was.masters.filter((x) => !forms.footed.has(x.part))) for (const s of footersKept(plan.tokens(m.part), was, m)) plan.splice(m.part, s);
  for (const part of pages) {
    const t = plan.tokens(part);
    edit(plan, part, [...ofTheDeck(opened.doc, part, t), ...pageWords(t)]);
  }
  for (const r of relationshipsOf(opened.doc, was.part)) {
    if (kindOf(r) !== "presProps" || r.part === null) continue;
    const t = plan.tokens(r.part);
    edit(plan, r.part, childElements(t, t.root).filter((el) => namespaceOf(t, el) === P && OF_THE_SHOW.has(localName(tagName(t, el)))).map((el) => gone(t, el)));
  }
  for (const r of relationshipsOf(opened.doc, null)) if (kindOf(r) !== "officeDocument") plan.unrelate(null, r.id);
  const built = plan.build(true);
  if (!built.ok) return refused(built.refusal);
  const first = readDeck(built.doc);
  if (!first.ok) return refused(first.refusal);
  const feet = new PartPlan(built.doc);
  readableFeet(feet, first.model);
  const made = feet.build(true);
  if (!made.ok) return refused(made.refusal);
  const now = readDeck(made.doc);
  return now.ok ? { bytes: savePackage(made.doc), was, now: now.model, of: opened.doc, forms, cards: cardsIn(forms) } : refused(now.refusal);
}
