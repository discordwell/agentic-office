// The languages a Word file's styles and runs are marked with besides the document's own (styles/language.ts). Word
// checks a word in the language its run names, else its style's, else the default's, slot by slot, so a style or a
// run marked in another language keeps the speller in it whatever the default says. A slot counts where the
// document's text holds its script, as for the default the folder shows: Latin always, East Asian and complex script
// where some text is in them. The runs are those a change of language rewrites (write-properties.ts): of text blocks
// and block controls and the text boxes in them, in every story but the comments and those the document locks.
import type { OpenDocument, Remarked } from "@agentic-office/contracts";
import { ownStamp, type TurnStamp } from "@agentic-office/types";
import { joined, keptByRun, keptInPlace, keptWith } from "../kept.ts";
import type { DocView, StoryView, ViewBlock, ViewBody } from "../projection/model.ts";
import { viewOf } from "../projection/view.ts";
import {
  carried,
  defaultTakes,
  documentLanguages,
  droppedSlots,
  LANGUAGE_SLOTS,
  languageSlot,
  SLOT_TEXT,
  styleLangs,
  stylesPart,
  type LanguageChange,
  type Languages,
  type LanguageSlot,
  type Unmark,
} from "../styles/language.ts";
import { attr, child, children, otherForm, placesOf, type Named } from "../wml/names.ts";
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

const textsOf = (body: ViewBody): readonly string[] =>
  body.k === "text" ? [body.text] : body.k === "opaque" ? [...(body.held ?? []).map((h) => h.text), ...(body.words ?? [])] : [];
const slotsIn = keptWith<readonly LanguageSlot[]>();
const slotsByRun = keptByRun<readonly LanguageSlot[]>();
const slotsAmong = (blocks: readonly ViewBlock[]): readonly LanguageSlot[] => {
  const texts = blocks.flatMap((b) => textsOf(b.body));
  return LANGUAGE_SLOTS.filter((x) => x !== "val" && texts.some((t) => SLOT_TEXT[x].test(t)));
};

/** The slots the document's text uses: Latin always, the East Asian and the complex-script one where it holds such. */
export const slotsInUse = (view: DocView): readonly LanguageSlot[] =>
  slotsIn(view, [], () => {
    const used = view.stories.flatMap((s) => [...slotsByRun(s.blocks, [], [], (from, to) => slotsAmong(s.blocks.slice(from, to)))].flat());
    return LANGUAGE_SLOTS.filter((s) => s === "val" || used.includes(s));
  });

/**
 * A run, or a paragraph's mark, whose own w:lang a change of language rewrites: its story and block by index in the
 * view, its tokens, and its w:r or the mark's w:p.
 */
export interface LangRun {
  readonly story: number;
  readonly block: number;
  readonly n: Named;
  readonly run: number;
  readonly lang: number;
  /** In the second form a file holds a text box in, which says the words of its first again. */
  readonly twin: boolean;
}

/** The block of `blocks` whose paragraph is `el` or holds it, in a text box of its own too. */
function blockAt(n: Named, el: number, blocks: ReturnType<typeof blocksOf>): number | undefined {
  for (let p = el; p >= 0; p = n.t.parent[p] ?? -1) {
    const at = n.name[p] === "w:p" ? blocks(p) : undefined;
    if (at !== undefined) return at;
  }
  return undefined;
}

/**
 * Each paragraph of the story whose runs a change of language rewrites, by its token, with its block's index: its text
 * block's, else, where it holds no text, that of the box, the picture or the section break that stands alone in it.
 */
function blocksOf({ blocks }: StoryView): (para: number) => number | undefined {
  const texts = blocksBy(blocks, [], [], (from, to) => {
    const own = blocks.slice(from, to).entries();
    return new Map(own.flatMap(([k, b]) => (b.source.k === "p" && b.body.k === "text" ? [[b.source.para.at, from + k] as const] : [])));
  });
  const others = othersBy(blocks, [], [], (from, to) => {
    const out = new Map<number, number>();
    blocks.slice(from, to).forEach((b, k) => {
      if (b.source.k === "object" || b.source.k === "sect") {
        if (!out.has(b.source.para.at)) out.set(b.source.para.at, from + k);
      } else if (b.body.k === "opaque") for (const h of b.body.held ?? []) out.set(h.para.at, from + k);
    });
    return out;
  });
  const [text, other] = [joined([...texts]), [...others].filter((o) => o.size > 0)];
  return (para) => text.get(para) ?? other.find((o) => o.has(para))?.get(para);
}
const blocksBy = keptInPlace<ReadonlyMap<number, number>>();
const othersBy = keptInPlace<ReadonlyMap<number, number>>();

/** A run, or a paragraph for its mark, that a change of the whole document rewrites (rewrittenIn). */
export interface Rewritten {
  readonly story: number;
  readonly block: number;
  readonly n: Named;
  /** Its w:r, or the mark's w:p. */
  readonly el: number;
  /** The token of its own that `held` found: what the change reads. */
  readonly held: number;
  readonly twin: boolean;
}

/** A run's own w:rPr, and the one of a paragraph's mark (w:pPr/w:rPr, ECMA-376 Part 1, 17.3.1.29); -1 for none. */
export const runProps = (n: Named, el: number): number => child(n, el, "w:rPr");
export const markProps = (n: Named, el: number): number => {
  const pPr = child(n, el, "w:pPr");
  return pPr < 0 ? -1 : child(n, pPr, "w:rPr");
};

/**
 * Each element named `name` of the stories a change of the whole document rewrites, all but the comments and those the
 * document locks, in which `held` finds what the change reads; -1 for none. `among`: those it can find it in, in their
 * order.
 */
export function rewrittenIn(
  view: DocView,
  name: "w:r" | "w:p",
  held: (n: Named, el: number) => number,
  among: (n: Named) => readonly number[] = (n) => placesOf(n, name),
): Rewritten[] {
  const out: Rewritten[] = [];
  view.stories.forEach((story, k) => {
    if (story.scope === "cmt" || story.lock !== null) return;
    const n = view.wdoc.stories.find((x) => x.part === story.part)?.named;
    if (n === undefined) return;
    const els = among(n);
    if (els.length === 0) return;
    const blocks = blocksOf(story);
    const others = placesOf(n, "mc:AlternateContent").flatMap((a) => children(n, a).filter((c) => otherForm(n, c)));
    for (const el of els) {
      if (n.t.kind[el] !== TOKEN.start) continue;
      const twins = others.reduce((most, c) => (c <= el ? Math.max(most, n.t.pair[c] ?? c) : most), -1);
      const found = held(n, el);
      const block = found < 0 ? undefined : blockAt(n, el, blocks);
      if (block !== undefined) out.push({ story: k, block, n, el, held: found, twin: el < twins });
    }
  });
  return out;
}

/** The elements `up` over a w:lang that have this name, each once. */
const roundLangs = (n: Named, name: string, up: number): number[] => {
  const round = placesOf(n, "w:lang").map((el) => {
    let at = el;
    for (let k = 0; k < up; k++) at = n.t.parent[at] ?? -1;
    return at;
  });
  return [...new Set(round)].filter((el) => n.name[el] === name).sort((a, b) => a - b);
};

/** Each run, or paragraph for its mark, whose properties `rPrOf` hold w:lang. */
const langsOf = (view: DocView, name: "w:r" | "w:p", rPrOf: typeof runProps): LangRun[] =>
  rewrittenIn(
    view,
    name,
    (n, el) => {
      const rPr = rPrOf(n, el);
      return rPr < 0 ? -1 : child(n, rPr, "w:lang");
    },
    (n) => roundLangs(n, name, name === "w:r" ? 2 : 3),
  ).map(({ el, held, ...at }) => ({ ...at, run: el, lang: held }));

/** Each run of the view's stories that a change of language rewrites and that has a w:lang of its own. */
export const langRuns = (view: DocView): LangRun[] =>
  langsOf(view, "w:r", runProps);

/** Each paragraph mark of those stories with a w:lang of its own. */
export const langMarks = (view: DocView): LangRun[] => langsOf(view, "w:p", markProps);

/** Where the document's languages are read: its default's, the slots its text uses, its styles' w:lang. */
export interface LanguageUse {
  readonly defaults: Languages;
  readonly slots: readonly LanguageSlot[];
  readonly styles: Named | null;
}

/**
 * The document's languages as the folder shows them: the Latin text's, then the East Asian and the complex-script
 * one, each where it names a language of its kind and the text holds such script, which it alone proofs; a file from
 * a template that names a language for a script it never uses shows only its Latin one.
 */
export function shownOf(defaults: Languages, slots: readonly LanguageSlot[]): string {
  const others = (["eastAsia", "bidi"] as const).filter(
    (s) => defaults[s] !== "" && languageSlot(defaults[s]) === s && slots.includes(s),
  );
  return [defaults.val, ...others.map((s) => defaults[s])].filter((t) => t !== "").join(", ");
}

/** The document's language use; undefined when its styles part does not read. */
export function languageUse(doc: OpenDocument): LanguageUse | undefined {
  const defaults = documentLanguages(doc);
  if (defaults === undefined) return undefined;
  return { defaults, slots: slotsInUse(viewOf(doc)), styles: namedPart(doc, stylesPart(doc)) };
}

/** A change of the document's languages: its default's slots, and the languages it takes off styles and runs. */
export interface LanguageEdit {
  readonly changes: readonly LanguageChange[];
  readonly unmark?: Unmark;
}

/**
 * What a change of language does to the marks: the languages it takes off, the other languages left, and how many
 * styles, runs and paragraph marks that carried an old language take the new one.
 */
export interface MarkOutcome {
  readonly off: readonly MarkedLanguage[];
  readonly left: readonly MarkedLanguage[];
  readonly remarked: Remarked;
}

/** The default's slots once these changes are made. */
export const withChanges = (defaults: Languages, changes: readonly LanguageChange[]): Languages => ({
  ...defaults,
  ...Object.fromEntries(defaultTakes(defaults, changes)),
});

/** Whether run properties `rPr` hold a pending change that is not the turn's author's own. */
export function underAnother(n: Named, rPr: number, stamp: TurnStamp | undefined): boolean {
  const change = rPr < 0 ? -1 : child(n, rPr, "w:rPrChange");
  if (change < 0 || stamp === undefined) return false;
  return !ownStamp(stamp, attr(n, change, "w", "author"), attr(n, change, "w", "date"));
}

/** Counts of each language by where it is marked, in the order first counted. */
class Tally {
  readonly counts = new Map<string, { styles: number; runs: number }>();
  add(tags: Iterable<string>, place: MarkPlace): void {
    for (const tag of new Set(tags)) {
      const had = this.counts.get(tag) ?? { styles: 0, runs: 0 };
      had[place] += 1;
      this.counts.set(tag, had);
    }
  }
  get list(): MarkedLanguage[] {
    return [...this.counts].map(([tag, c]) => ({ tag, ...c }));
  }
}

/**
 * The marks `edit` takes off and those it leaves in another language than the default it gives, slot by slot as the
 * writes do (styles/language.ts languageSplices, write-properties.ts): a copy of an old default takes the new one; a
 * run under another author's pending change of its properties keeps what it has, as no change is piled on another's.
 * `stamp`: the turn's, which tells another author's change.
 */
export function markOutcome(
  doc: OpenDocument,
  use: LanguageUse,
  edit: LanguageEdit,
  stamp?: TurnStamp,
): MarkOutcome {
  const after = withChanges(use.defaults, edit.changes);
  const off = new Tally();
  const left = new Tally();
  const count = (n: Named, lang: number, place: MarkPlace, kept: boolean): void => {
    const set: ReadonlyMap<LanguageSlot, string> = kept ? new Map() : carried(n, lang, edit.changes);
    const drop: ReadonlySet<LanguageSlot> = kept
      ? new Set()
      : droppedSlots(n, lang, edit.unmark, edit.unmark?.[place]);
    const now = (s: LanguageSlot): string =>
      drop.has(s) ? "" : (set.get(s) ?? attr(n, lang, "w", s) ?? "");
    off.add([...drop].map((s) => attr(n, lang, "w", s) ?? ""), place);
    left.add(
      use.slots.flatMap((s) => (now(s) !== "" && now(s) !== after[s] ? [now(s)] : [])),
      place,
    );
  };
  const remarked = { styles: 0, runs: 0, marks: 0 };
  const carries = (n: Named, lang: number): boolean => carried(n, lang, edit.changes).size > 0;
  const styles = use.styles;
  if (styles !== null)
    for (const s of styleLangs(styles)) {
      count(styles, s.lang, "styles", false);
      if (carries(styles, s.lang)) remarked.styles++;
    }
  const view = viewOf(doc);
  for (const r of langRuns(view).filter((x) => !x.twin)) {
    const kept = underAnother(r.n, r.n.t.parent[r.lang] ?? -1, stamp);
    count(r.n, r.lang, "runs", kept);
    if (!kept && carries(r.n, r.lang)) remarked.runs++;
  }
  for (const m of langMarks(view))
    if (!m.twin && !underAnother(m.n, m.n.t.parent[m.lang] ?? -1, stamp) && carries(m.n, m.lang)) remarked.marks++;
  return { off: off.list, left: left.list, remarked };
}

/**
 * The languages the styles and runs are marked with besides the document's, in the order the styles part and then
 * the stories first name each; a style or a run counted once per language. Empty when every mark is the default's.
 */
export const markedLanguages = (doc: OpenDocument): readonly MarkedLanguage[] =>
  languagesBy(doc, [], () => {
    const use = languageUse(doc);
    return use === undefined ? [] : [...markOutcome(doc, use, { changes: [] }).left];
  });
const languagesBy = keptWith<readonly MarkedLanguage[]>();
