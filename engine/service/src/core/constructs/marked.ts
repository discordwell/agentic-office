// The languages a Word file's styles and runs are marked with besides the document's own (styles/language.ts). Word
// checks a word in the language its run names, else its style's, else the default's, slot by slot, so a style or a
// run marked in another language keeps the speller in it whatever the default says. A slot counts where the
// document's text holds its script, as for the default the folder shows: Latin always, East Asian and complex script
// where some text is in them. The runs are those a change of language rewrites (write-properties.ts): of text blocks
// and block controls, in every story but the comments and those the document locks.
import type { OpenDocument } from "@agentic-office/contracts";
import type { DocView, StoryView } from "../projection/model.ts";
import { viewOf } from "../projection/view.ts";
import {
  documentLanguages,
  LANGUAGE_SLOTS,
  otherSlots,
  SLOT_TEXT,
  styleLangs,
  stylesPart,
  type Languages,
  type LanguageSlot,
} from "../styles/language.ts";
import { child, type Named } from "../wml/names.ts";
import { namedPart } from "../wml/stories.ts";
import { TOKEN } from "../xml/index.ts";

/** Where a language is marked: on styles, or on runs. */
export type MarkPlace = "styles" | "runs";
/** A language styles or runs are marked with besides the document's, and how many of each. */
export interface MarkedLanguage {
  readonly tag: string;
  readonly styles: number;
  readonly runs: number;
}

/** The slots the document's text uses: Latin always, the East Asian and the complex-script one where it holds such. */
export function slotsInUse(view: DocView): LanguageSlot[] {
  const texts = view.stories.flatMap((s) =>
    s.blocks.flatMap((b) =>
      b.body.k === "text"
        ? [b.body.text]
        : b.body.k === "opaque"
          ? (b.body.held ?? []).map((h) => h.text)
          : [],
    ),
  );
  return LANGUAGE_SLOTS.filter((s) => s === "val" || texts.some((t) => SLOT_TEXT[s].test(t)));
}

/** A run whose own w:lang a change of language rewrites: its story and block by index in the view, and its tokens. */
export interface LangRun {
  readonly story: number;
  readonly block: number;
  readonly n: Named;
  readonly run: number;
  readonly lang: number;
}

/** The w:p that holds element `el`, or -1. */
function paragraphOf(n: Named, el: number): number {
  let p = n.t.parent[el] ?? -1;
  while (p >= 0 && n.name[p] !== "w:p") p = n.t.parent[p] ?? -1;
  return p;
}

/** Each paragraph of the story whose runs a change of language rewrites, by its token, with its block's index. */
function blocksOf(story: StoryView): Map<number, number> {
  const out = new Map<number, number>();
  story.blocks.forEach((b, i) => {
    if (b.source.k === "p" && b.body.k === "text") out.set(b.source.para.at, i);
    else if (b.body.k === "opaque") for (const h of b.body.held ?? []) out.set(h.para.at, i);
  });
  return out;
}

/** Each run of the view's stories that a change of language rewrites and that has a w:lang of its own. */
export function langRuns(view: DocView): LangRun[] {
  const out: LangRun[] = [];
  view.stories.forEach((story, k) => {
    if (story.scope === "cmt" || story.lock !== null) return;
    const n = view.wdoc.stories.find((x) => x.part === story.part)?.named;
    if (n === undefined) return;
    const blocks = blocksOf(story);
    for (let el = 0; el < n.t.count; el++) {
      if (n.name[el] !== "w:r" || n.t.kind[el] !== TOKEN.start) continue;
      const rPr = child(n, el, "w:rPr");
      const lang = rPr < 0 ? -1 : child(n, rPr, "w:lang");
      const block = lang < 0 ? undefined : blocks.get(paragraphOf(n, el));
      if (block !== undefined) out.push({ story: k, block, n, run: el, lang });
    }
  });
  return out;
}

/** Where the document's languages are read: its default's, the slots its text uses, its styles' w:lang. */
export interface LanguageUse {
  readonly defaults: Languages;
  readonly slots: readonly LanguageSlot[];
  readonly styles: Named | null;
}

/** The document's language use; undefined when its styles part does not read. */
export function languageUse(doc: OpenDocument): LanguageUse | undefined {
  const defaults = documentLanguages(doc);
  if (defaults === undefined) return undefined;
  return { defaults, slots: slotsInUse(viewOf(doc)), styles: namedPart(doc, stylesPart(doc)) };
}

/**
 * The languages the styles and runs are marked with besides the document's, in the order the styles part and then
 * the stories first name each; a style or a run counted once per language. Empty when every mark is the default's.
 */
export function markedLanguages(doc: OpenDocument): MarkedLanguage[] {
  const use = languageUse(doc);
  if (use === undefined) return [];
  const counts = new Map<string, { styles: number; runs: number }>();
  const count = (n: Named, lang: number, place: MarkPlace): void => {
    for (const tag of new Set(otherSlots(n, lang, use.slots, use.defaults).values())) {
      const had = counts.get(tag) ?? { styles: 0, runs: 0 };
      had[place] += 1;
      counts.set(tag, had);
    }
  };
  const styles = use.styles;
  if (styles !== null) for (const s of styleLangs(styles)) count(styles, s.lang, "styles");
  for (const r of langRuns(viewOf(doc))) count(r.n, r.lang, "runs");
  return [...counts].map(([tag, c]) => ({ tag, ...c }));
}
