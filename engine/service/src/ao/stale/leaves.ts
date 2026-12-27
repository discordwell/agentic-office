// A figure that a sentence itself says another one leaves, "a girder 1,200 mm deep, which leaves a 450 mm opening", and
// that stands as it was since a save changed the other alone. What it is now no file tells; that it hangs on the other
// the words do.
import { figuresIn } from "./figures.ts";
import { sentenceAt, type Place } from "./places.ts";
import { measuresIn } from "./said-twice.ts";

export interface Leaves {
  readonly place: Place;
  readonly at: number;
  /** "leaves a 450 mm", and the figure in it. */
  readonly words: string;
  readonly shows: string;
  readonly was: string;
  readonly now: string;
}

interface Value {
  readonly text: string;
  readonly at: number;
  /** What it is a figure of, "long" or "£"; two of one kind can hang on each other. */
  readonly of: string;
}
/** The measures and the amounts of money of a text, and its other figures. */
function valuesIn(text: string): Value[] {
  const measures = measuresIn(text).map((m) => ({ text: m.text, at: m.at, of: m.unit[0] as string }));
  const rest = figuresIn(text).filter((f) => !measures.some((m) => f.at < m.at + m.text.length && m.at < f.at + f.text.length));
  return [...measures, ...rest.map((f) => ({ text: f.text, at: f.at, of: f.unit ?? "" }))].toSorted((a, b) => a.at - b.at);
}
const LEAVES = /(?<!\p{L})(?:leav(?:es|ing)|lässt|laisse(?:nt)?|laissant|deja|dejando|laat|lascia(?:ndo)?)(?!\p{L})(?=[^.;:]{0,30}$)/iu;

/** The figure of a sentence that another of it leaves, with that one before it. */
function hanging(text: string): { readonly from: Value; readonly to: Value; readonly words: string; readonly all: readonly Value[] } | null {
  const all = valuesIn(text);
  for (const [k, to] of all.entries()) {
    const from = all[k - 1];
    if (from === undefined || from.of === "" || from.of !== to.of) continue;
    const between = text.slice(from.at + from.text.length, to.at);
    const m = LEAVES.exec(between);
    if (m !== null) return { from, to, words: `${between.slice(m.index)}${to.text}`, all };
  }
  return null;
}

export function leavesIn(before: readonly Place[], after: readonly Place[]): Leaves[] {
  const olds = new Map(before.map((p) => [p.id, p]));
  return after.flatMap((place): Leaves[] => {
    const was = olds.get(place.id);
    if (was === undefined || was.text === place.text || place.kind === "unseen" || !/leav|läss|laiss|dej|laat|lasc/iu.test(place.text)) return [];
    const seen = new Set<string>();
    return valuesIn(place.text).flatMap((v): Leaves[] => {
      const sentence = sentenceAt(place.text, v.at);
      if (seen.has(sentence)) return [];
      seen.add(sentence);
      const now = hanging(sentence);
      const same = now === null ? null : valuesIn(was.text).map((o) => sentenceAt(was.text, o.at)).map(hanging).find((h) => h !== null && h.words === now.words && h.all.length === now.all.length);
      if (now === null || same == null || same.from.text === now.from.text) return [];
      // With another figure of the sentence changed too, the rest may be right.
      if (now.all.filter((a, k) => a.text !== same.all[k]?.text).length !== 1) return [];
      const at = place.text.indexOf(sentence) + now.to.at;
      return [{ place, at, words: now.words, shows: now.to.text, was: same.from.text, now: now.from.text }];
    });
  });
}
