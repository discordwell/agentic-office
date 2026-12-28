// Other words on a line, given plain: the words that stay keep the marks and the links the line shows them with, and new
// ones take those of the words they stand for, or that both their neighbours have.
import type { InlineToken } from "@agentic-office/contracts";
import { markedText, parseInline } from "@agentic-office/contracts/marks";
import { oneLine } from "@agentic-office/service/ao/deck";
import { common } from "./align.ts";

type Text = Extract<InlineToken, { t: "text" }>;
type Link = Extract<InlineToken, { t: "link" }>;
/** A word, a space or a sign, in the look it is shown with; `whole`: a line break, a tab or a field, as the line has it. */
interface Piece {
  readonly text: string;
  readonly whole?: InlineToken;
  readonly marks: Text["marks"];
  readonly link: Link | null;
}

const PIECES = /⟦[^⟧]*⟧|[\p{L}\p{N}]+|\s|[^\p{L}\p{N}\s]/gu;
const split = (text: string): string[] => text.match(PIECES) ?? [];

function piecesOf(tokens: readonly InlineToken[], link: Link | null = null): Piece[] {
  const out: Piece[] = [];
  for (const t of tokens) {
    if (t.t === "link") out.push(...piecesOf(t.children, t));
    else if (t.t === "text") out.push(...split(t.text).map((text) => ({ text, marks: t.marks, link })));
    else out.push({ text: t.t === "atom" ? t.token : t.t === "tab" ? "\t" : "\v", marks: [], link, whole: t });
  }
  return out;
}

const sameLook = (a: Piece | undefined, b: Piece | undefined): boolean =>
  a !== undefined && b !== undefined && a.link === b.link && [...a.marks].sort().join() === [...b.marks].sort().join();

/** In the folder's notation, where the letters `<br>` are a line break unless a backslash says otherwise. */
export const asTyped = (text: string): string => oneLine(text).replace(/(?<!\\)<(?=br ?\/?>)/giu, "\\<");

/** Plain words in the notation of a line: each character a mark is made of stands for itself. */
export const plain = (words: string): string => asTyped(markedText([{ t: "text", text: words, marks: [] }], []));

/** How much of a line stands in a look: what most of its letters have is the look of the line's words. */
const most = (pieces: readonly Piece[]): Piece | undefined => {
  const by = pieces.map((p) => [p, pieces.filter((x) => sameLook(x, p)).reduce((n, x) => n + x.text.length, 0)] as const);
  return by.toSorted((a, b) => b[1] - a[1])[0]?.[0];
};

/** The new words parted where the line has a word in two looks, `m` and a raised `2` for `m2`. */
function partedAs(old: readonly Piece[], now: readonly string[]): string[] {
  const isWord = (p: Piece | undefined): boolean => p !== undefined && p.whole === undefined && /^[\p{L}\p{N}]+$/u.test(p.text);
  const parted = new Map<string, readonly string[]>();
  for (let k = 0; k < old.length;) {
    let to = k + 1;
    while (isWord(old[k]) && isWord(old[to])) to++;
    if (to > k + 1) parted.set(old.slice(k, to).map((p) => p.text).join(""), old.slice(k, to).map((p) => p.text));
    k = to;
  }
  return now.flatMap((w) => parted.get(w) ?? [w]);
}

/** `words` in the notation of the line that shows `was`. */
export function reworded(was: string, words: string): string {
  const old = piecesOf(parseInline(was).tokens);
  if (old.every((p) => p.marks.length === 0 && p.link === null && p.whole === undefined)) return plain(words);
  const now = partedAs(old, split(words));
  const inked = old.filter((p) => p.text.trim() !== "");
  const whole = inked.every((p) => sameLook(p, inked[0])) ? inked[0] : undefined;
  const pairs = [[-1, -1] as const, ...common(old, now, (a, b) => a.text === b), [old.length, now.length] as const];
  const out: Piece[] = [];
  pairs.slice(1).forEach(([i, j], k) => {
    const [i0, j0] = pairs[k] ?? [-1, -1];
    const gone = old.slice(i0 + 1, i).filter((p) => p.text.trim() !== "");
    const beside = [old[i0], old[i]];
    const like = gone.length > 0 ? most(gone) : sameLook(beside[0], beside[1]) ? beside[0] : whole === undefined ? undefined : { ...whole, link: null };
    for (const text of now.slice(j0 + 1, j)) out.push({ text, marks: like?.marks ?? [], link: like?.link ?? null });
    const kept = old[i];
    if (kept !== undefined) out.push(kept);
  });
  const signs: Readonly<Record<string, InlineToken>> = { "\v": { t: "line_break" }, "\t": { t: "tab" } };
  const tokens: InlineToken[] = [];
  for (let k = 0; k < out.length;) {
    const { link } = out[k] as Piece;
    const run: InlineToken[] = [];
    for (; k < out.length && out[k]?.link === link; k++) {
      const { text, marks, whole } = out[k] as Piece;
      const last = run.at(-1);
      const sign = whole ?? signs[text];
      if (sign !== undefined) run.push(sign);
      else if (last?.t === "text" && [...last.marks].sort().join() === [...marks].sort().join()) run[run.length - 1] = { ...last, text: last.text + text };
      else run.push({ t: "text", text, marks });
    }
    tokens.push(...(link === null ? run : [{ ...link, children: run }]));
  }
  return asTyped(markedText(tokens, []));
}
