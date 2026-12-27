// A line at the foot or the head of a deck's slides that read alike on them, in its footer's place or in a box of its
// own, and was reworded on some slides only. A box counts where nearly every slide has it: a source under three charts
// tells of each chart. The last slides of a deck may say "annex" where the others give the date.
import { bodyWords, every, listed, slidesNow, type Finding } from "@agentic-office/service/ao/check";
import type { PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";
import { apart, type Place } from "./reworded-apart.ts";

/** The share of the slides that show a box's words, and the fewest, for it to be one that runs. */
const RUNS = { share: 0.75, slides: 4 };
/** The share of the slide's height at its head and foot where such a line runs. */
const MARGIN = 0.14;
/** Boxes within this share of the slide of one another are at one place. */
const PLACE = 0.02;
const SLIDES = 6;

const isFoot = (p: PieceModel): boolean => p.placeholder?.type === "ftr" || p.placeholder?.type === "dt";

function slidesSaid(ns: readonly number[]): string {
  const more = ns.length - SLIDES;
  return ns.length === 1 ? `slide ${ns[0]}` : `slides ${listed([...ns.slice(0, SLIDES).map(String), ...(more > 0 ? [`${more} more`] : [])])}`;
}

export function footsApart({ was, now }: DeckLook): Finding[] {
  if (was === null) return [];
  const { cx, cy } = was.deck.size;
  const { to } = slidesNow(was, now);
  const level = (a: PieceModel, b: PieceModel): boolean =>
    (isFoot(a) && a.placeholder?.type === b.placeholder?.type) || (Math.abs(a.box.x - b.box.x) <= PLACE * cx && Math.abs(a.box.y - b.box.y) <= PLACE * cy);
  const runs = (p: PieceModel): boolean => p.table === null && (isFoot(p) || p.box.y >= (1 - MARGIN) * cy || p.box.y + p.box.h <= MARGIN * cy) && p.placeholder?.type !== "title";
  const all = was.deck.slides.flatMap((slide) => every(slide.pieces).filter((p) => !p.hidden && runs(p)).map((p) => ({ slide, p, words: bodyWords(p.text) })));
  const groups: { readonly slide: SlideModel; readonly p: PieceModel; readonly words: string }[][] = [];
  for (const x of all.filter((a) => /\p{L}{3}/u.test(a.words))) {
    const group = groups.find(([g]) => g !== undefined && g.words === x.words && level(g.p, x.p));
    if (group === undefined) groups.push([x]);
    else group.push(x);
  }
  return groups.flatMap((g): Finding[] => {
    const [first] = g;
    const enough = g.every((x) => isFoot(x.p)) ? g.length >= 2 : g.length >= Math.max(RUNS.slides, RUNS.share * was.deck.slides.length);
    if (first === undefined || !enough) return [];
    const places = g.flatMap((x): Place<number>[] => {
      const slide = to.get(x.slide);
      const own = slide === undefined ? [] : every(slide.pieces).filter((p) => !p.hidden && level(p, x.p)).map((p) => bodyWords(p.text)).filter((w) => w !== "");
      return slide === undefined || own.length === 0 ? [] : [{ at: now.deck.slides.indexOf(slide) + 1, now: own.includes(first.words) ? first.words : (own[0] ?? "") }];
    });
    const found = apart(first.words, places);
    const isLast = found?.put.every((n) => n > now.deck.slides.length - found.put.length) === true;
    if (found === null || (isLast && !places.some((x) => x.now !== first.words && /\d/u.test(x.now)))) return [];
    return [
      {
        key: `running apart ${first.words}`,
        at: slidesSaid(found.left),
        seen: `the line at the ${first.p.box.y > cy / 2 ? "foot" : "head"} still reads ${found.old}, where on ${slidesSaid(found.put)} it reads ${found.new} now, and it was the same on all of them`,
        fix: "Write it alike on every slide",
        rank: 1,
      },
    ];
  });
}
