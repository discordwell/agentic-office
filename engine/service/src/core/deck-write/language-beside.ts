// The language that new words in a deck are marked in: that of the words round them, so that PowerPoint reads and spells a
// new slide or box as it does the others.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { coreProps, masterOf, wordsByLanguage, type DeckModel, type SlideModel } from "../pml/index.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { attrOf, newEl, RPR_ATTRS, withAttr } from "./el.ts";
import type { Para } from "./para.ts";

export interface Beside {
  readonly doc: OpenDocument;
  readonly deck: DeckModel;
  /** A part as it is planned. */
  readonly tokens: (part: PartName) => XmlTokens;
}

type Counted = ReturnType<typeof wordsByLanguage>;
const COUNTED = new WeakMap<XmlTokens, Counted>();
/** The words of a part by the language each is marked in, counted once for its text. */
function countedIn(part: PartName, tokens: Beside["tokens"]): Counted {
  const t = tokens(part);
  const had = COUNTED.get(t) ?? wordsByLanguage([[part, 0]], () => t);
  COUNTED.set(t, had);
  return had;
}
/** The language most of the words in these parts are marked in; undefined where none is. */
function mostIn(parts: readonly PartName[], tokens: Beside["tokens"]): string | undefined {
  const all = new Map<string, number>();
  for (const part of parts) for (const [tag, { words }] of countedIn(part, tokens)) all.set(tag, (all.get(tag) ?? 0) + words);
  return [...all].sort((a, b) => b[1] - a[1])[0]?.[0];
}
/** The first language a part names, on an empty line or a prompt. */
const firstIn = (part: PartName, tokens: Beside["tokens"]): string | undefined => /\slang="([^"]+)"/u.exec(tokens(part).source)?.[1];

/** The language of a slide's words, else the first that it names; undefined where it names none. */
export const languageOn = (part: PartName, tokens: Beside["tokens"]): string | undefined => mostIn([part], tokens) ?? firstIn(part, tokens);

/** The language of the words round new ones on `slide`: of its own, else of the deck's, else the file's; undefined where none is marked. */
export const spokenBeside = ({ doc, deck, tokens }: Beside, slide: SlideModel | null): string | undefined =>
  (slide === null ? undefined : mostIn([slide.part], tokens)) ?? mostIn(deck.slides.map((s) => s.part), tokens) ?? coreProps(doc)?.language ?? undefined;

/** The same for a slide or a shape that names one in any case: else the first that the slide or its master names. */
export function languageBeside(b: Beside, slide: SlideModel | null): string {
  const master = (slide === null ? null : masterOf(b.deck, slide)) ?? b.deck.masters[0];
  return spokenBeside(b, slide) ?? (slide === null ? undefined : firstIn(slide.part, b.tokens)) ?? (master === undefined ? undefined : firstIn(master.part, b.tokens)) ?? "en-US";
}

/** A new paragraph with its words marked in the language of those round them, where it states none. */
export function spokenAs(p: Para, lang: string | undefined): Para {
  if (lang === undefined) return p;
  const items = p.items.map((r) => (r.kind !== "run" || attrOf(r.rPr ?? newEl(""), "lang") !== undefined ? r : { ...r, rPr: withAttr(r.rPr ?? newEl(`${p.pfx}rPr`), "lang", lang, RPR_ATTRS) }));
  return { ...p, items };
}
