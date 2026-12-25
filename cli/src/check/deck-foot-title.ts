// The line that runs along the foot or the head of a deck's slides and repeats the deck's title, where the title slide
// was given another title and the line was left: every slide then names a talk that is not this one.
import { bodyWords, every, slidesNow, type Finding } from "@agentic-office/service/ao/check";
import type { PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import type { DeckLook } from "./parts.ts";
import { quoted } from "./said-once.ts";

/** The share of the slides that show such a line, and the fewest. */
const RUNS = { share: 0.75, slides: 4 };
/** The share of the slide's height at its foot and head where it runs. */
const MARGIN = 0.14;
/** Boxes within this share of the slide of one another are at one place. */
const PLACE = 0.02;
/** Fewer letters than these are a mark, as "Q3". */
const LETTERS = 8;

const plain = (t: string): string => t.toLowerCase().replace(/\band\b/gu, "").replace(/[^\p{L}\p{N}]+/gu, "");
const isTitle = (p: PieceModel): boolean => p.placeholder?.type === "title" || p.placeholder?.type === "ctrTitle";

export function footKeepsTitle({ was, now }: DeckLook): Finding[] {
  const [front, cover] = [was?.deck.slides[0], now.deck.slides[0]];
  if (was === null || front === undefined || cover === undefined || slidesNow(was, now).to.get(front) !== cover) return [];
  const { cx, cy } = was.deck.size;
  const runs = (p: PieceModel): boolean => p.placeholder?.type === "ftr" || (!isTitle(p) && (p.box.y >= (1 - MARGIN) * cy || p.box.y + p.box.h <= MARGIN * cy));
  const worded = (s: SlideModel): PieceModel[] => every(s.pieces).filter((p) => !p.hidden && p.table === null && bodyWords(p.text) !== "");
  /** How many slides show these words in a line that runs, and the words as they stand there. */
  const footOf = (slides: readonly SlideModel[], title: string): string[] => slides.flatMap((s) => worded(s).filter((p) => runs(p) && plain(bodyWords(p.text)) === title).slice(0, 1).map((p) => bodyWords(p.text)));
  const enough = (n: number, of: number): boolean => n >= Math.max(RUNS.slides, RUNS.share * of);
  return worded(front).filter((p) => !runs(p)).flatMap((p): Finding[] => {
    const title = plain(bodyWords(p.text));
    if (title.length < LETTERS || !enough(footOf(was.deck.slides, title).length, was.deck.slides.length)) return [];
    const left = footOf(now.deck.slides, title);
    const level = (o: PieceModel): boolean => (isTitle(p) && isTitle(o)) || (Math.abs(o.box.x - p.box.x) <= PLACE * cx && Math.abs(o.box.y - p.box.y) <= PLACE * cy);
    const own = worded(cover).filter((o) => !runs(o));
    const [given] = own.filter(level).map((o) => bodyWords(o.text));
    if (given === undefined || !enough(left.length, now.deck.slides.length) || own.some((o) => plain(bodyWords(o.text)).includes(title))) return [];
    return [
      {
        key: `foot keeps title ${title}`,
        at: "the slides",
        seen: `the line along ${left.length} of them still says ${quoted(left[0] ?? "", 60)}, the title that the deck had: its first slide says ${quoted(given, 60)} now`,
        fix: "Write the new title there, or say in your reply that the line keeps the old one",
        rank: 1,
      },
    ];
  });
}
