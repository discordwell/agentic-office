// The one place of the body that the words typed in a cross-reference name: a clause or a heading by its number, one
// Word counts or one typed before its words, or a heading by its words. A number that several places have names the one
// in the list of the clause the reference led to, then the one under the same clause: "(c)" typed over the (b) of 5.1
// is 5.1(c). For new words it is the one in a list that the document's references lead to.
import type { DocState } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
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
  /** The place as a person reads it: its number and its words. */
  readonly text: string;
}

interface Block extends Omit<NamedPlace, "form" | "words"> {
  readonly heading: boolean;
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
          return [{ para, anchor, heading: b.kind === "heading", own, counted: numbers.get(para), text }];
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
