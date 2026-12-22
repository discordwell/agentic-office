// Pieces packed so tight their words are small: a slide deck.shapes composed whose text came out under the deck's floor
// (house.ts): SMALLEST_BODY_PT, the smallest body text a starter sets (its cover kicker, its body levels run 24, 20),
// or the least the deck's own cards take. The fix is fewer words, which are counted by laying each card's text out again at
// that size in the card it stands in, its last words left off until it fits; or fewer pieces a slide.
import type { FontMetricsSource } from "@agentic-office/contracts";
import { layoutBody, type BodyFit } from "../fit/index.ts";
import type { DeckModel, PieceModel, SlideModel } from "../pml/index.ts";
import type { LookFlag } from "./look.ts";
import { plainText } from "./text.ts";

/** In points: composed text under this reads small on a slide 7.5 in high (house.ts gives the deck its own). */
export const SMALLEST_BODY_PT = 14;
/** In points: the least a new card's words are written at on such a slide, where they do not fit at a larger size. */
export const LEAST_PT = 12;
/** The groups deck.shapes names: our own composed pieces. */
export const COMPOSED: ReadonlySet<string> = new Set(["Pieces", "Timeline"]);

/** The size most of a group's words are set at, in hundredths of a point; null when none sets one. */
function wordsSize(group: PieceModel): number | null {
  const chars = new Map<number, number>();
  const visit = (ps: readonly PieceModel[]): void => {
    for (const p of ps) {
      for (const r of p.text?.paragraphs.flatMap((x) => x.runs) ?? [])
        if (r.kind === "text" && r.props.size !== undefined)
          chars.set(r.props.size, (chars.get(r.props.size) ?? 0) + r.text.trim().length);
      visit(p.children);
    }
  };
  visit(group.children);
  const [most] = [...chars].sort((a, b) => b[1] - a[1] || a[0] - b[0]);
  return most === undefined ? null : most[0];
}

type Body = NonNullable<PieceModel["text"]>;

const wordsIn = (text: string): number => text.split(/\s+/u).filter((x) => x !== "").length;
const wordsOf = (body: Body): number => body.paragraphs.reduce((n, p) => n + wordsIn(plainText(p)), 0);

/** The body with its last `n` words left off. */
function without(body: Body, n: number): Body {
  let left = n;
  const paragraphs = [...body.paragraphs];
  while (left > 0) {
    const para = paragraphs.pop();
    if (para === undefined) break;
    const words = wordsIn(plainText(para));
    if (words > left) {
      let keep = words - left;
      const runs = para.runs.flatMap((r): readonly (typeof r)[] => {
        if (keep <= 0) return [];
        if (r.kind !== "text") return [r];
        const own = r.text.match(/\s*\S+/gu) ?? [];
        const kept = own.slice(0, keep);
        keep -= kept.length;
        return [{ ...r, text: kept.length === own.length ? r.text : kept.join("") }];
      });
      paragraphs.push({ ...para, runs });
    }
    left -= Math.min(left, words);
  }
  return { ...body, paragraphs };
}

/** A chip, a badge or a number holds no more words than this, and none to spare. */
const FEW = 3;

/** In points: counted for this much over the size asked, so that cards laid out anew with so many words fewer reach it. */
const SPARE = 0.5;

/** How many words fewer let the group's texts stand in their boxes at `more` times their size; undefined where not measured. */
function cutFor(
  deck: DeckModel,
  slide: SlideModel,
  group: readonly [number, PieceModel],
  more: number,
  bodies: ReadonlyMap<string, BodyFit>,
  fonts: FontMetricsSource,
): number | undefined {
  const size = (pt: number): number => Math.round(pt * more * 2) / 2;
  let cut = 0;
  const visit = (p: PieceModel, path: readonly number[]): boolean => {
    const { text } = p;
    const box = bodies.get(path.join("."))?.box;
    if (text !== null && wordsOf(text) > FEW) {
      if (box === undefined) return false;
      const fits = (n: number): boolean | null => {
        const l = layoutBody(without(text, n), box, deck, slide, { piece: path }, fonts, { size });
        return l.status === "not_computed" ? null : l.status === "fits";
      };
      if (fits(0) === null) return false;
      let [none, most] = [-1, wordsOf(text)];
      while (most - none > 1) {
        const half = Math.floor((none + most) / 2);
        if (fits(half) === true) most = half;
        else none = half;
      }
      cut += most;
    }
    return p.children.every((c, i) => visit(c, [...path, i]));
  };
  return visit(group[1], [group[0]]) ? cut : undefined;
}

/** The first composed group on the slide whose words are set under `floor` points, by its index. */
export function densePieces(
  deck: DeckModel,
  slide: SlideModel,
  floor: number,
  bodies: ReadonlyMap<string, BodyFit>,
  fonts: FontMetricsSource,
): { readonly index: number; readonly flag: LookFlag } | null {
  for (const [index, p] of slide.pieces.entries()) {
    if (p.kind !== "group" || !COMPOSED.has(p.name) || p.hidden) continue;
    const size = wordsSize(p);
    if (size === null || size >= floor * 100) continue;
    const cut = cutFor(deck, slide, [index, p], ((floor + SPARE) * 100) / size, bodies, fonts);
    return { index, flag: { flag: "dense_pieces", pt: size / 100, floor, ...(cut === undefined ? {} : { cut }) } };
  }
  return null;
}
