// A look given to a Word file's whole text, which is a wish and no slip: most of the styles in use
// show in the same new typeface now, or are all larger or all smaller; and the paragraphs such a change passed over,
// which keep the typeface the others gave up. A text typed plain that has styles now was to look otherwise too.
import { paragraphStyleName } from "../../core/index.ts";
import { cut, type Finding } from "./things.ts";
import type { ParaPairs, TextPara, WordRead } from "./word-read.ts";
import type { Word } from "./word-words.ts";

/** A paragraph nobody wrote anew, before and now. */
export interface Stood {
  readonly from: TextPara;
  readonly to: TextPara;
  readonly was: readonly Word[];
  readonly now: readonly Word[];
}

const NAMED = 3;
/** Two styles at least change alike where the text as a whole does. */
const ALIKE = 2;

/** How a paragraph's look changed: into which typeface, or which way its size went; null for neither. */
function turn({ was, now }: Stood): string | null {
  const [a, b] = [was[0]?.look, now[0]?.look];
  if (a === undefined || b === undefined) return null;
  if (a.font !== b.font) return `to ${b.font}`;
  return a.size === b.size ? null : a.size < b.size ? "larger" : "smaller";
}
function most<T>(all: readonly T[]): T | undefined {
  const counts = [...Map.groupBy(all, (x) => x)];
  return counts.reduce<[T, T[]] | undefined>((a, b) => (a === undefined || b[1].length > a[1].length ? b : a), undefined)?.[0];
}

/** The paragraphs whose styles changed alike, where those are most of the styles in use; none where the text was given no new look. A style that holds several looks, as one style does for all of some files, is as many. */
export function restyled(all: readonly Stood[]): readonly Stood[] {
  const lookBefore = ({ was: [w] }: Stood): string => (w === undefined ? "" : `${w.look.font} ${w.look.size}`);
  const styles = [...Map.groupBy(all, (s) => `${s.to.para.styleId} ${lookBefore(s)}`).values()].map((of) => ({ of, turn: most(of.map(turn)) ?? null }));
  const [alike = []] = [...Map.groupBy(styles.filter((s) => s.turn !== null), (s) => s.turn).values()].toSorted((a, b) => b.length - a.length);
  if (alike.length < ALIKE || alike.length * 2 <= styles.length) return [];
  return alike.flatMap((s) => s.of.filter((x) => turn(x) === s.turn));
}

/** Whether most paragraphs that stand in both files have another style now, of several: plain text that was given styles. */
export function styledAnew(was: WordRead, now: WordRead, pairs: ParaPairs): boolean {
  const name = (r: WordRead, p: TextPara): string => paragraphStyleName(r.view.wdoc.sheet, p.para.styleId);
  const given = [...pairs.to].flatMap(([a, b]) => (name(was, a) === name(now, b) ? [] : [name(now, b)]));
  return given.length * 2 > pairs.to.size && new Set(given).size >= ALIKE;
}

const faceOf = (words: readonly Word[]): string => words[0]?.look.font ?? "";

/** The paragraphs that keep a typeface the text as a whole gave up for another, and headings where others changed. */
export function passedOver(all: readonly Stood[]): Finding[] {
  const changed = restyled(all).filter((s) => faceOf(s.was) !== faceOf(s.now));
  const face = most(changed.map((s) => faceOf(s.now)));
  if (face === undefined) return [];
  const old = new Set(changed.map((s) => faceOf(s.was)));
  const heads = changed.some((s) => s.to.heading !== null);
  const kept = all.filter(
    (s) => faceOf(s.was) === faceOf(s.now) && faceOf(s.now) !== face && (old.has(faceOf(s.now)) || (heads && s.to.heading !== null)),
  );
  const [first] = kept;
  if (first === undefined || kept.length >= changed.length) return [];
  const n = kept.length;
  const what = kept.every((s) => s.to.heading !== null) ? "heading" : "paragraph";
  const more = n > NAMED ? ` and ${n - NAMED} more` : "";
  return [
    {
      key: `passed over ${kept.map((s) => s.to.words.slice(0, 40)).join("|")}`,
      at: "the text",
      seen: `${n === 1 ? `a ${what} keeps` : `${n} ${what}s keep`} ${faceOf(first.now)}, where the rest of the text is in ${face} now: ${kept.slice(0, NAMED).map((s) => `"${cut(s.to.said, 40)}"`).join(", ")}${more}`,
      fix: `Give ${n === 1 ? "it" : "them"} ${face} too, or say in your reply that ${n === 1 ? "it stays" : "they stay"}`,
      rank: 2,
    },
  ];
}
