// References typed to captions, "Figure 2-2" as a field's token or, where the document's own are live, as words. The
// save counts the captions on, so by then a number names another caption than the one it stood at when it was typed.
// Each is therefore led by its caption's place among those of its label in the text as typed, a new caption before an
// old one that shows the same number: that is the one the new words are about.
import { captionLead, refShown, wordPlaces } from "@agentic-office/contracts/marks";
import type { FolderLine } from "@agentic-office/contracts/folder";
import type { SetRef } from "@agentic-office/types";
import { isBody, type BaseView } from "./base.ts";
import { anotherBefore, ELSEWHERE, OF_ANOTHER } from "./pointer-words.ts";
import { textOf, unitsOf } from "./units.ts";

export interface CaptionTyped {
  readonly label: string;
  /** Its place among the captions of its label, from 1, and how many there are. */
  readonly place: NonNullable<SetRef["caption"]>;
  /** It stands on a new line. */
  readonly fresh: boolean;
}

export interface CaptionFacts {
  /** By label and number as typed, "Figure 2-2", the one caption that shows them. */
  readonly named: ReadonlyMap<string, CaptionTyped>;
  /** The labels most of the document's own references to which are live. */
  readonly live: ReadonlySet<string>;
}

export const NO_CAPTIONS: CaptionFacts = { named: new Map(), live: new Set() };

const spaced = (s: string): string => s.replaceAll("\u00a0", " ").trim();

/** The labels whose captions the text refers to by fields, more often than by words. */
function liveLabels(texts: readonly string[], labels: Iterable<string>): Set<string> {
  const live = texts.flatMap((t) => (t.match(/⟦[^⟦⟧]*⟧/gu) ?? []).flatMap((x) => refShown(x) ?? []));
  const plain = texts.map((t) => spaced(t.replace(/⟦[^⟦⟧]*⟧/gu, "\uFFFC")));
  const said = (label: string, all: readonly string[]): number =>
    all.reduce((n, t) => n + t.split(new RegExp(`(?<!\\p{L})${label} (?=\\d)`, "u")).length - 1, 0);
  return new Set([...labels].filter((l) => said(l, live.map(spaced)) > said(l, plain)));
}

export function captionFacts(view: BaseView, now: ReadonlyMap<string, readonly FolderLine[]>): CaptionFacts {
  const byLabel = new Map<string, { readonly shown: string; readonly fresh: boolean }[]>();
  const body = view.base.files.filter((f) => isBody(f.path));
  for (const line of body.flatMap((f) => now.get(f.path) ?? [])) {
    const lead = line.kind === "block" ? captionLead(textOf(unitsOf(line.text))) : null;
    if (lead === null || line.kind !== "block") continue;
    const label = spaced(lead.label);
    byLabel.set(label, [...(byLabel.get(label) ?? []), { shown: spaced(lead.shown), fresh: line.anchor === "new" }]);
  }
  const named = new Map<string, CaptionTyped>();
  for (const [label, all] of byLabel)
    for (const fresh of [false, true]) {
      const own = all.flatMap((c, k) => (c.fresh === fresh ? [{ ...c, label, place: { nth: k + 1, of: all.length } }] : []));
      for (const [shown, [one, ...more]] of Map.groupBy(own, (c) => c.shown))
        if (one !== undefined && more.length === 0) named.set(shown, one);
        else named.delete(shown);
    }
  if (named.size === 0) return NO_CAPTIONS;
  const texts = [...view.base.blocks.values()].flatMap(({ block }) => ("text" in block ? [block.text] : []));
  return { named, live: liveLabels(texts, byLabel.keys()) };
}

/** The caption that a reference's token on a new line, or among new words, is about; `copied`: it is one the text has. */
export function captionOf(facts: CaptionFacts, shown: string, copied: boolean): CaptionTyped["place"] | null {
  const c = facts.named.get(spaced(shown));
  return c === undefined || (copied && !c.fresh) ? null : c.place;
}

/** The words of `text` that name a caption as the document's fields do, those `had` holds already left out. */
export function captionWords(
  facts: CaptionFacts,
  text: string,
  had: string,
): { readonly at: number; readonly shown: string; readonly caption: CaptionTyped["place"] }[] {
  return [...facts.named].flatMap(([name, c]) =>
    !facts.live.has(c.label)
      ? []
      : [name, name.replace(" ", "\u00a0")].flatMap((shown) =>
          wordPlaces(had, shown).length > 0
            ? []
            : wordPlaces(text, shown).flatMap((at) => {
                const [before, after] = [text.slice(0, at), text.slice(at + shown.length)];
                const part = /\p{L}$/u.test(before) || /^(?:[\p{L}\d]|[-–—.:]\d)/u.test(after);
                const label = before.trim() === "" && !/^,? \p{Ll}/u.test(after);
                const another = ELSEWHERE.test(after) || OF_ANOTHER.test(after) || anotherBefore(before, shown) !== null;
                return part || label || another ? [] : [{ at, shown, caption: c.place }];
              }),
        ),
  );
}
