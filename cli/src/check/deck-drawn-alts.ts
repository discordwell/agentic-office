// The alt text of a plan drawn on a slide out of shapes, "Plan from May to October 2026", that stands as it was while the
// months drawn along it begin or end with others: somebody who hears the slide is told the old ones. Certain, since the
// two it names were the first and the last drawn when those words were written.
import { cut, every, pieceWords, type DeckRead, type Finding } from "@agentic-office/service/ao/check";
import type { DeckLook } from "./parts.ts";

const MONTH = "((?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\\.?)(?:\\s(\\d{4}))?";
const LABEL = new RegExp(`^${MONTH}$`, "u");
const RANGE = new RegExp(`\\b${MONTH}\\s?(?:to|until|through|[-–—])\\s?${MONTH}(?!\\p{L}|\\p{N})`, "gu");
const NAMES = "January February March April May June July August September October November December".split(" ");

interface Month {
  readonly name: string;
  readonly year: string | null;
  readonly text: string;
}
function month(name: string | undefined, year: string | undefined): Month | null {
  const short = (name ?? "").replace(/\.$/u, "").replace(/^Sept$/u, "Sep");
  const full = short.length < 3 ? undefined : NAMES.find((n) => n === short || n.slice(0, 3) === short);
  return full === undefined ? null : { name: full, year: year ?? null, text: year === undefined ? full : `${full} ${year}` };
}
/** Whether both can be one month: a year left out on either side is any. */
const same = (a: Month, b: Month): boolean => a.name === b.name && (a.year === null || b.year === null || a.year === b.year);

interface Plan {
  readonly slide: number;
  readonly name: string;
  readonly alt: string;
  /** The first and the last month drawn, from the left. */
  readonly ends: readonly [Month, Month];
}

/** The groups with alt text that draw three months or more. */
const plansIn = ({ deck }: DeckRead): Plan[] =>
  deck.slides.flatMap((s, i) =>
    every(s.pieces).flatMap((p) => {
      const alt = (p.alt ?? "").trim();
      if (p.kind !== "group" || alt === "") return [];
      const drawn = every(p.children).flatMap((c) => {
        const [, name, year] = LABEL.exec(pieceWords(c)) ?? [];
        const is = month(name, year);
        return is === null ? [] : [{ is, x: c.box.x }];
      });
      const [first, ...rest] = drawn.sort((a, b) => a.x - b.x).map((d) => d.is);
      const last = rest.at(-1);
      return first === undefined || last === undefined || rest.length < 2 ? [] : [{ slide: i + 1, name: p.name, alt, ends: [first, last] }];
    }),
  );

export function drawnAlts({ was, now }: Pick<DeckLook, "was" | "now">): Finding[] {
  const before = was === null ? [] : plansIn(was);
  return plansIn(now).flatMap((plan) => {
    const [old, ...others] = before.filter((o) => o.alt === plan.alt);
    const [said, ...more] = [...plan.alt.matchAll(RANGE)];
    if (old === undefined || others.length > 0 || said === undefined || more.length > 0) return [];
    const [from, to] = [month(said[1], said[2]), month(said[3], said[4])];
    if (from === null || to === null || !same(from, old.ends[0]) || !same(to, old.ends[1])) return [];
    const [first, last] = plan.ends;
    if (same(from, first) && same(to, last)) return [];
    return [
      {
        key: `drawn alt ${plan.alt}`,
        at: `slide ${plan.slide}, "${cut(plan.name)}"`,
        seen: `its alt text still says "${said[0]}", the first and the last month it drew before; it draws ${first.text} to ${last.text} now`,
        fix: "Say in the alt text what is drawn now: it is all that somebody who hears the slide is told of it",
        rank: 2,
      },
    ];
  });
}
