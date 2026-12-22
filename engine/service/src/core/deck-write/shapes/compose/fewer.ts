// How many words fewer let pieces that do not fit their place at the least size fit it: the words are taken one by one
// from the end of the piece that holds the most, as a person shortening the slide would, and the pieces measured again.
import type { Piece } from "./pieces.ts";

const wordsIn = (text: string): string[] => text.split(/\s+/u).filter((x) => x !== "");
const wordsOf = (p: Piece): number => p.s.paragraphs.reduce((n, q) => n + wordsIn(q.text).length, 0);

/** The piece with its text's last `n` words gone. */
function without(p: Piece, n: number): Piece {
  if (n === 0) return p;
  let left = n;
  const paragraphs = [...p.s.paragraphs];
  while (left > 0 && paragraphs.length > 0) {
    const last = paragraphs.at(-1);
    const words = wordsIn(last?.text ?? "");
    paragraphs.pop();
    if (last !== undefined && words.length > left) {
      const { marks: _, ...plain } = last;
      paragraphs.push({ ...plain, text: words.slice(0, words.length - left).join(" ") });
    }
    left -= Math.min(left, words.length);
  }
  return { ...p, s: { ...p.s, paragraphs } };
}

/** The pieces with `n` words of their texts gone, each from the piece that then holds the most. */
export function shortened(pieces: readonly Piece[], n: number): Piece[] {
  const held = pieces.map(wordsOf);
  const kept = [...held];
  for (let i = 0; i < n; i++) {
    const most = kept.indexOf(Math.max(...kept));
    kept[most] = Math.max(0, (kept[most] ?? 0) - 1);
  }
  return pieces.map((p, i) => without(p, (held[i] ?? 0) - (kept[i] ?? 0)));
}

/** The fewest words to take from the pieces' texts so that they fit; null where they do not with all of them gone. */
export function wordsToCut(pieces: readonly Piece[], fits: (ps: readonly Piece[]) => boolean): number | null {
  let most = pieces.reduce((n, p) => n + wordsOf(p), 0);
  if (most === 0 || !fits(shortened(pieces, most))) return null;
  let none = 0;
  while (most - none > 1) {
    const half = Math.floor((none + most) / 2);
    if (fits(shortened(pieces, half))) most = half;
    else none = half;
  }
  return most;
}
