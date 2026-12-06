// Headers and footers: a block at the top or bottom of the page's text whose words, digits aside, repeat at the same
// height on three pages or more. Footnotes repeat in words ("1 SR 817.190") but not in place, and a masthead shares a
// running head's words but not its place. A first page may carry the running head's words at its foot ("AS 2024 1"), in
// another size: those are its footer. A repeated page number stays a page_number.
import type { RawBlock, RawPage } from "./blocks.ts";
import { bandOf, isPageNumber } from "./kinds.ts";

const MIN_PAGES = 3;
// Running heads sit at one height on every page, within this many points (inferred).
const SAME_PLACE = 3;

type Band = "top" | "bottom";
interface Candidate {
  readonly page: number;
  readonly top: number;
  readonly x0: number;
  readonly band: Band;
  /** The words, digits aside. */
  readonly words: string;
  readonly key: string;
}

/** The band, the size and the words: a masthead shares a running head's words but not its size. */
function candidateOf(
  b: RawBlock,
  band: Band,
  at: Pick<Candidate, "page" | "top" | "x0">,
): Candidate {
  const size = Math.round(2 * Math.max(...b.lines.map((l) => l.size)));
  const words = b.text.toLowerCase().replace(/\d+/gu, "#").replace(/\s+/gu, " ").trim();
  return { ...at, band, words, key: `${band}|${size}|${words}` };
}

/**
 * For each candidate, whether three pages or more hold its words within SAME_PLACE of its height, and another page
 * starts them where it does: running heads alternate between two places on facing pages, and a cover's title, at a
 * head's height, sits at neither.
 */
function repeated(all: readonly Candidate[]): Set<Candidate> {
  const out = new Set<Candidate>();
  const byKey = new Map<string, Candidate[]>();
  for (const c of all) byKey.set(c.key, [...(byKey.get(c.key) ?? []), c]);
  for (const group of byKey.values()) {
    for (const c of group) {
      const level = group.filter((o) => Math.abs(o.top - c.top) <= SAME_PLACE);
      const paired = level.some((o) => o.page !== c.page && Math.abs(o.x0 - c.x0) <= SAME_PLACE);
      if (paired && new Set(level.map((o) => o.page)).size >= MIN_PAGES) out.add(c);
    }
  }
  return out;
}

/** The pages' blocks with each repeated band block named header or footer. */
export function nameRepeats(pages: readonly RawPage[]): RawBlock[][] {
  const keyed = pages.map((p, page) =>
    p.blocks.map((b) => {
      const band = b.kind === "table" ? null : bandOf({ lines: b.lines, layout: p.layout });
      // A footer's place is its distance from the page's foot, the same on a landscape page as on a portrait one.
      const top = Math.min(...b.lines.map((l) => l.rect.top));
      const bottom = Math.max(...b.lines.map((l) => l.rect.bottom));
      const place = band === "bottom" ? p.height - bottom : top;
      const x0 = Math.min(...b.lines.map((l) => l.rect.x0));
      return {
        b,
        band,
        candidate: band === null ? null : candidateOf(b, band, { page, top: place, x0 }),
      };
    }),
  );
  const hits = repeated(keyed.flat().flatMap((k) => (k.candidate === null ? [] : [k.candidate])));
  const running = new Set([...hits].map((c) => `${c.band}|${c.words}`));
  const across = (c: Candidate): string => `${c.band === "top" ? "bottom" : "top"}|${c.words}`;
  const hit = (c: Candidate | null): c is Candidate =>
    c !== null && (hits.has(c) || running.has(across(c)));
  return keyed.map((blocks, page) => {
    // A running head runs over body text: on a page with no other line at the body's size, a cover, it is the title.
    const body = pages[page]?.layout.body ?? 0;
    const framed = blocks.some(
      (k) => !hit(k.candidate) && k.b.lines.some((l) => Math.abs(l.size - body) < 0.5),
    );
    return blocks.map(({ b, band, candidate }) => {
      if (!framed || band === null || !hit(candidate)) return b;
      return isPageNumber(b.text) ? b : { ...b, kind: band === "top" ? "header" : "footer" };
    });
  });
}
