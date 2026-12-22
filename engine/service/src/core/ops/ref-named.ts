// The one place of the body that the words typed in a cross-reference name: a clause or a heading by its number, one
// Word counts or one typed before its words, or a heading by its words. A number that several places have names the one
// in the list of the clause the reference led to, then the one under the same clause: "(c)" typed over the (b) of 5.1
// is 5.1(c). For new words it is the one in a list that the document's references lead to.
import type { DocState } from "@agentic-office/contracts";
import { captionLead } from "@agentic-office/contracts/marks";
import type { AnchorId, SetRef } from "@agentic-office/types";
import { bindAnchors } from "../anchors/bind.ts";
import { viewOf } from "../projection/view.ts";
import { numbersByPara, targets, type Counted } from "./refs.ts";
import { writtenAs, type NumberForm } from "./ref-shown.ts";

export interface NamedPlace {
  readonly para: number;
  readonly anchor: AnchorId;
  /** How the words write its number; null where they are words its own text holds. */
  readonly form: NumberForm | null;
  /** The words of its text a reference to it shows, from its start; null: the number Word counts. */
  readonly words: string | null;
  /** Those words as its text has them, where a field shows some of them. */
  readonly held?: string;
  /** The place as a person reads it: its number and its words. */
  readonly text: string;
}

interface Block extends Omit<NamedPlace, "form" | "words"> {
  readonly heading: boolean;
  readonly cell: boolean;
  readonly own: string;
  readonly counted: Counted | undefined;
}

/** The body's paragraphs, but the entries of a table of contents. */
function blocksOf(state: DocState): Block[] {
  const numbers = numbersByPara(state);
  const bound = bindAnchors(viewOf(state.doc), state.anchors);
  return bound.stories.flatMap((s) =>
    s.story.scope !== "body"
      ? []
      : s.story.blocks.flatMap((b, i): Block[] => {
          const anchor = s.anchors[i];
          if (anchor === undefined || b.source.k !== "p" || b.body.k !== "text") return [];
          if (/^toc \d$/iu.test(b.body.style)) return [];
          const para = b.source.para.at;
          const own = b.body.text;
          const label = b.body.list?.label ?? "";
          const text = label === "" ? own : `${label} ${own}`;
          return [{ para, anchor, heading: b.kind === "heading", cell: b.body.cell !== null, own, counted: numbers.get(para), text }];
        }),
  );
}

/** `all`, less those that fail each test in turn that some of them pass, until one is left. */
function narrowed<T>(all: readonly T[], tests: readonly ((x: T) => boolean)[]): readonly T[] {
  let left = all;
  for (const passes of tests) {
    const some = left.length > 1 ? left.filter(passes) : [];
    if (some.length > 0) left = some;
  }
  return left;
}

const above = (c: Counted | undefined): string => (c?.numbers ?? []).slice(0, -1).join("\n");

/** What a reference is read beside: the paragraph it leads to now, or the one that new words stand in. */
export type Beside = { readonly led: number | undefined } | { readonly from: number };

/** The lists that the document's references lead to. */
function listsLed(state: DocState, blocks: readonly Block[]): ReadonlySet<string | undefined> {
  const led = new Set([...targets(state).values()].map((t) => t.at));
  return new Set(blocks.flatMap((b) => (led.has(b.para) && b.counted ? [b.counted.list] : [])));
}

/** The paragraphs whose number, one Word counts, is written `typed`. */
function counted(
  state: DocState,
  blocks: readonly Block[],
  typed: string,
  beside: Beside,
): readonly NamedPlace[] {
  const all = blocks.flatMap((b) => {
    const form = writtenAs(b.counted?.numbers ?? [], typed);
    return form === null ? [] : [{ ...b, form, words: null }];
  });
  if (all.length < 2) return all;
  const at = "led" in beside ? beside.led : beside.from;
  const near = blocks.find((b) => b.para === at)?.counted;
  const lists = "led" in beside ? new Set([near?.list]) : listsLed(state, blocks);
  return narrowed(all, [
    (x) => "led" in beside && x.para === at,
    (x) => x.counted !== undefined && lists.has(x.counted.list),
    (x) => !x.form.bare,
    (x) => near !== undefined && above(x.counted) === above(near),
    (x) => x.form.full,
    (x) => "from" in beside && x.heading,
  ]);
}

/** The paragraphs whose own words start with the number `typed`: a heading, or one whose number ends as a number does. */
function typedNumber(blocks: readonly Block[], typed: string): readonly NamedPlace[] {
  if (!/^\(?\p{L}?\d/u.test(typed)) return [];
  const all = blocks.flatMap((b) => {
    if (!b.own.startsWith(typed) || b.counted !== undefined) return [];
    const after = b.own.slice(typed.length);
    const ends = b.heading ? /^(?:[.):]?[\s⇥]|$)/u : typed.includes(".") ? /^[.):]?[\s⇥]/u : /^(?:[.):][\s⇥]|⇥)/u;
    return ends.test(after) ? [{ ...b, form: null, words: typed }] : [];
  });
  return narrowed(all, [(x) => x.heading]);
}

/**
 * The places that `typed` names. One is the place a reference is led to; none, or several, and it stays, or new words
 * stay words.
 */
export function placesNamed(state: DocState, typed: string, beside: Beside): readonly NamedPlace[] {
  const blocks = blocksOf(state);
  const byCount = counted(state, blocks, typed, beside);
  if (byCount.length > 0) return byCount;
  const byWords = typedNumber(blocks, typed);
  if (byWords.length > 0) return byWords;
  return blocks.flatMap((b) =>
    b.heading && b.own.trim() === typed ? [{ ...b, form: null, words: b.own }] : [],
  );
}

/** The caption with the label of `typed`, "Figure 2", that stands at `place` among those; null where there are others. */
export function captionAt(state: DocState, typed: string, place: NonNullable<SetRef["caption"]>): NamedPlace | null {
  const name = (s: string): string => s.replaceAll("\u00a0", " ").trim();
  const all = blocksOf(state).flatMap((b) => {
    const lead = captionLead(b.own);
    return lead !== null && !b.cell && name(typed).startsWith(`${name(lead.label)} `)
      ? [{ ...b, form: null, words: lead.shown, held: lead.held }]
      : [];
  });
  return all.length === place.of ? (all[place.nth - 1] ?? null) : null;
}

/** The anchor that the line of this paragraph starts with: a cell's paragraph stands on its row's. */
export function onLineOf(state: DocState, para: number): AnchorId | undefined {
  for (const s of bindAnchors(viewOf(state.doc), state.anchors).stories) {
    const { blocks } = s.story;
    const k = blocks.findIndex((b) => b.source.k === "p" && b.source.para.at === para);
    const b = blocks[k];
    if (b === undefined) continue;
    const row = b.body.k === "text" && b.body.cell !== null;
    return s.anchors[row ? blocks.slice(0, k).findLastIndex((x) => x.body.k === "row") : k];
  }
  return undefined;
}

/** How a reference names this paragraph in full, "3.1(b)", where that names it alone. */
function fullName(state: DocState, b: Block, beside: Beside): string | null {
  const numbers = (b.counted?.numbers ?? []).map((n) => n.replace(/[\s.]+$/u, ""));
  const at = numbers.findLastIndex((n) => /\d/u.test(n));
  const name = at < 0 ? "" : numbers.slice(at).join("");
  const places = name === "" ? [] : placesNamed(state, name, beside);
  return places.length === 1 && places[0]?.anchor === b.anchor ? name : null;
}

/** Of a number that `was` had before and `place` has now, what a reader is told of the two (ref_doubt). */
export function doubted(
  state: DocState,
  was: readonly AnchorId[],
  place: NamedPlace | undefined,
  beside: Beside,
): { readonly was: AnchorId; readonly named: string | null; readonly number: string | null; readonly now: string | null } {
  const blocks = blocksOf(state);
  const own = (anchor: AnchorId | undefined): Block | undefined => blocks.find((b) => b.anchor === anchor);
  const now = own(place?.anchor);
  const had = was.flatMap((a) => own(a) ?? []);
  const one = had.find((b) => b.counted !== undefined && b.counted.list === now?.counted?.list) ?? had[0];
  // A clause whose words are all pending deletions reads empty.
  if (one === undefined || one.own.trim() === "")
    return { was: one?.anchor ?? (was[0] as AnchorId), named: null, number: null, now: now?.own ?? null };
  return {
    was: one.anchor,
    named: one.own,
    number: fullName(state, one, beside),
    now: now?.own ?? null,
  };
}
