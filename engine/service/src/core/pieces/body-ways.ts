// What keeps an overflowing text body's words inside its box, as a table's past_place flag names it: the largest
// whole text size, down to LEAST_PT, at which the body laid out again fits, words of several sizes kept together, and
// the fewest of its last paragraphs that leave the others inside at the size it has; or its empty last lines, where
// they alone push its words out.
import { LEAST_PT, type FontMetricsSource } from "@agentic-office/contracts";
import type { Box } from "@agentic-office/types";
import { layoutBody } from "../fit/layout.ts";
import { effectiveRun, type DeckModel, type PieceModel, type SlideModel } from "../pml/index.ts";
import { hasText } from "./members.ts";
import { sizedRuns, sizesTogether } from "./text-sizes.ts";

type Body = NonNullable<PieceModel["text"]>;

/** A layout the piece's line would call "fits". */
const fits = (l: ReturnType<typeof layoutBody>): boolean => l.status === "fits";

/**
 * The largest size the body's words are drawn at, its end marks' where it has no words; null where none reads. An end
 * mark after words draws nothing, so the size of one that states none, its class's, is not the words'.
 */
function largest(deck: DeckModel, slide: SlideModel, path: readonly number[], body: Body): number | null {
  const at = { piece: path };
  const worded = body.paragraphs.some(hasText);
  const sizes = body.paragraphs.flatMap((para, i) =>
    worded
      ? para.runs.map((_, j) => effectiveRun(deck, slide, at, i, j).sizePt)
      : [effectiveRun(deck, slide, at, i, para.runs.length).sizePt],
  );
  return sizes.length === 0 ? null : Math.max(...sizes);
}

/**
 * The fewest of a body's last paragraphs with words that, on another slide, leave the others inside its box with its
 * text at `scale` percent of its own (as drawn where absent); one paragraph with words stays; null where none do.
 */
export function lastParas(
  deck: DeckModel,
  slide: SlideModel,
  path: readonly number[],
  body: Body,
  box: Box,
  fonts: FontMetricsSource,
  scale?: number,
): number | null {
  const shown = body.paragraphs.flatMap((para, i) => (hasText(para) ? [i] : []));
  for (let k = 1; k <= shown.length - 1; k++) {
    const kept = { ...body, paragraphs: body.paragraphs.slice(0, shown[shown.length - k]) };
    const options = scale === undefined ? {} : { scale };
    if (fits(layoutBody(kept, box, deck, slide, { piece: path }, fonts, options))) return k;
  }
  return null;
}

/** How many empty paragraphs end a body whose words fit without them; undefined for none. */
function blankEnd(
  deck: DeckModel,
  slide: SlideModel,
  path: readonly number[],
  body: Body,
  box: Box,
  fonts: FontMetricsSource,
): number | undefined {
  const last = body.paragraphs.findLastIndex(hasText);
  const blank = body.paragraphs.length - 1 - last;
  if (last < 0 || blank === 0) return undefined;
  const words = { ...body, paragraphs: body.paragraphs.slice(0, last + 1) };
  return fits(layoutBody(words, box, deck, slide, { piece: path }, fonts)) ? blank : undefined;
}

/** A title's, a cover title's and a subtitle's words stay on their slide: no paragraph of theirs is offered another. */
const STAYS: ReadonlySet<string> = new Set(["title", "ctrTitle", "subTitle"]);

interface Size {
  readonly pt: number;
  /** The largest of several, whose smallest is `pt`. */
  readonly upTo?: number;
  /** What a word drawn at a size takes. */
  readonly of: (pt: number) => number;
}

/** The sizes the body can take under its own, the largest first, as `text N pt` or `text N–M pt` writes them. */
function smaller(deck: DeckModel, slide: SlideModel, path: readonly number[], body: Body): Size[] {
  const own = largest(deck, slide, path, body);
  if (own === null) return [];
  const down = (from: number): number[] =>
    Array.from({ length: Math.max(0, Math.ceil(from) - LEAST_PT) }, (_, k) => Math.ceil(from) - 1 - k);
  const runs = sizedRuns(deck, slide, { piece: path }, body);
  const least = Math.min(...runs.map((r) => r.pt));
  return down(own).flatMap((n): Size[] => {
    const to = sizesTogether(runs, { pt: n, upTo: "in proportion" });
    if (to === null) return [{ pt: n, of: () => n }];
    const [pt, upTo] = [to(least), to(own)];
    // The range a line takes draws the sizes between as it writes them.
    const of = pt < upTo && upTo < own ? sizesTogether(runs, { pt, upTo }) : null;
    return of === null ? [] : [{ pt, upTo, of }];
  });
}

/**
 * `pt`: the largest size under the body's own at which it fits, its stored shrink left off, with all its text at that
 * size, or, where its words have several, with the smallest at `pt` and the largest at `upTo`; `paras`: its fewest
 * last paragraphs to move, none for a title's or a subtitle's (`role`: its placeholder's type, null for none); `blank`:
 * its empty last lines, where its words fit without them.
 */
export function bodyWays(
  deck: DeckModel,
  slide: SlideModel,
  path: readonly number[],
  body: Body,
  box: Box,
  fonts: FontMetricsSource,
  role: string | null,
): { readonly pt: number | null; readonly upTo?: number; readonly paras: number | null; readonly blank?: number } {
  const blank = blankEnd(deck, slide, path, body, box, fonts);
  if (blank !== undefined) return { pt: null, paras: null, blank };
  const size = smaller(deck, slide, path, body).find(({ of }) =>
    fits(layoutBody(body, box, deck, slide, { piece: path }, fonts, { scale: 100, size: of })),
  );
  const stays = STAYS.has(role ?? "");
  return {
    pt: size?.pt ?? null,
    ...(size?.upTo === undefined ? {} : { upTo: size.upTo }),
    paras: stays ? null : lastParas(deck, slide, path, body, box, fonts),
  };
}
