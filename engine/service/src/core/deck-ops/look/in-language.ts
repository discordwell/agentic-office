// The language of a deck as a whole: a new deck marked in the one that is asked for, and the first words of a deck in the
// one they plainly are, where nothing said which. PowerPoint underlines every word of a slide marked in another.
import type { OpenDocument } from "@agentic-office/contracts";
import { countried } from "@agentic-office/contracts/marks";
import type { PartName } from "@agentic-office/types";
import { PartPlan } from "../../deck-write/parts.ts";
import { packagePart, partXml } from "../../opc/index.ts";
import { propertiesPart } from "../../opc/properties.ts";
import { coreProps, languageOf, mainLanguage, slideParts, wordsByLanguage, type DeckModel } from "../../pml/index.ts";
import { languageOfWords } from "../../starters/language.ts";
import { textContent } from "../../xml/access.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { A, descendants } from "../../pml/xml.ts";
import { coreSplice } from "./file.ts";
import { languageSplices } from "./file-language.ts";

export interface SpokenDeck {
  readonly doc: OpenDocument;
  readonly deck: DeckModel;
}

function built(plan: PartPlan): OpenDocument {
  const made = plan.build();
  if (!made.ok) throw new Error(`the deck in its language does not read: ${made.refusal.detail}`);
  return made.doc;
}

/** The deck with all its words marked in `lang`, those its masters and layouts show too, and its properties naming it. */
export function deckInLanguage({ doc, deck }: SpokenDeck, lang: string): OpenDocument {
  const plan = new PartPlan(doc);
  const core = propertiesPart(doc, "core");
  const props = partXml(doc, core);
  if (props?.ok === true) plan.splice(core, coreSplice(props.xml.tokens, "language", lang));
  for (const [part, splices] of languageSplices(deck, (p) => plan.tokens(p), [lang, null], true)) for (const s of splices) plan.splice(part, s);
  return built(plan);
}

function tokensOf(doc: OpenDocument, part: PartName): XmlTokens | undefined {
  const x = partXml(doc, part);
  return x?.ok === true ? x.xml.tokens : undefined;
}

/** All that is written in these parts, a line for each paragraph. */
function wordsIn(doc: OpenDocument, parts: readonly PartName[]): string {
  return parts.flatMap((part) => {
    const t = tokensOf(doc, part);
    if (t === undefined) return [];
    return descendants(t, t.root, "p", A).map((p) => descendants(t, p, "t", A).map((el) => textContent(t, el)).join(""));
  }).join("\n");
}

const partsOf = (d: SpokenDeck): PartName[] => slideParts(d.deck).map(([part]) => part);
/** What a file most programs make says it is in, whatever its words are. */
const UNSAID = "en-US";
/** Whether a deck says which language it is in: its properties name one, its words are marked in one that nobody marks unasked, or they plainly are of one, whatever they are marked in. */
export function tellsLanguage({ doc, deck }: SpokenDeck): boolean {
  if (coreProps(doc)?.language != null) return true;
  const marked = wordsByLanguage(slideParts(deck), (part) => tokensOf(doc, part));
  return [...marked.keys()].some((tag) => tag !== UNSAID) || languageOfWords(wordsIn(doc, partsOf({ doc, deck }))) !== null;
}

/**
 * The deck `now`, made of `was`, which tells no language, with its new slides marked in the language their words are plainly in, and all of them in a
 * deck that had no words; null where they stay as they are, as they tell none, or the one that they are marked in.
 */
export function inOwnLanguage(was: SpokenDeck, now: SpokenDeck): OpenDocument | null {
  const parts = partsOf(now);
  const news = /\p{L}/u.test(wordsIn(was.doc, partsOf(was))) ? parts.filter((part) => packagePart(was.doc, part) === undefined) : parts;
  const told = news.length === 0 ? null : languageOfWords(wordsIn(now.doc, news));
  const marked = wordsByLanguage(news.map((part) => [part, 0] as const), (part) => tokensOf(now.doc, part));
  if (told === null || mainLanguage(marked, []) === told) return null;
  const lang = [...marked.keys()].find((tag) => languageOf(tag) === told) ?? countried(told);
  const plan = new PartPlan(now.doc);
  const own = new Set(news);
  for (const [part, splices] of languageSplices(now.deck, (p) => plan.tokens(p), [lang, null], false)) if (own.has(part)) for (const s of splices) plan.splice(part, s);
  return built(plan);
}
