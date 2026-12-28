// Pages of a PDF that a reader has to turn, and pages of another paper than those beside them: what a script leaves
// that turns the wrong page, turns it twice, or draws a new page on the paper it uses itself.
import { cut, pageName, pagesNow, some, type Finding } from "@agentic-office/service/ao/check";
import { displaySize, type PageModel, type TextLine } from "@agentic-office/service/core/pdf/read";
import type { PdfLook } from "./parts.ts";

/** Which page of the old file each of the new one's is. */
function beforeOf({ was, now }: PdfLook): (p: PageModel) => PageModel | undefined {
  const pairs = was === null ? [] : [...pagesNow(was.model, now.model).to];
  const old = new Map(pairs.map(([a, b]) => [b, a] as const));
  return (p) => old.get(p);
}

/** The letters from which a page's direction is told, and the share of them that must run one way. */
const TOLD = { letters: 40, share: 0.9 };

/** Which way a page's words run as it is shown; null where they run several ways, or are few. */
function runs(p: PageModel): TextLine["dir"] | null {
  const lines = p.lines.filter((l) => !l.invisible && l.aslant !== true);
  const count = (ls: readonly TextLine[]): number => ls.reduce((n, l) => n + l.text.replace(/\s/gu, "").length, 0);
  const all = count(lines);
  if (all < TOLD.letters) return null;
  return ([0, 90, 180, 270] as const).find((d) => count(lines.filter((l) => l.dir === d)) >= TOLD.share * all) ?? null;
}

const isWide = (p: PageModel): boolean => displaySize(p).w > displaySize(p).h;

/** Pages whose words stand on their side or upside down, where they did not, or where only the page's own turn makes them. */
function turned(at: PdfLook, before: (p: PageModel) => PageModel | undefined): Finding[] {
  const { model } = at.now;
  const olds = at.was?.model.pages ?? [];
  const wasUpright = 2 * olds.filter(isWide).length < olds.length;
  return model.pages.flatMap((p): Finding[] => {
    const [dir, old] = [runs(p), before(p)];
    if (dir === null || dir === 0) return [];
    // A wide page among upright ones is stood up with them to be bound, its words on their side.
    if (wasUpright && old !== undefined && isWide(old) && !isWide(p) && dir !== 180) return [];
    const was = old === undefined ? null : runs(old);
    if (was === dir || (was !== 0 && dir !== p.rotate)) return [];
    const on = pageName(model, p);
    return [
      {
        key: `turned ${on}`,
        at: on,
        seen: dir === 180 ? "its words stand upside down" : "its words stand on their side",
        fix: `Set the page's turn (/Rotate) to ${(p.rotate - dir + 360) % 360}, not ${p.rotate}`,
        rank: 1,
      },
    ];
  });
}

/** New words that lie on their side on a page that reads upright: drawn without the turn the page has of its own. */
function unturned(at: PdfLook, before: (p: PageModel) => PageModel | undefined): Finding[] {
  return at.now.model.pages.flatMap((p): Finding[] => {
    const old = before(p);
    if (p.rotate === 0 || old === undefined || old.rotate !== p.rotate || runs(old) !== 0) return [];
    const had = new Set(old.lines.map((l) => l.text));
    const lying = p.lines.filter((l) => !l.invisible && l.dir === p.rotate && !had.has(l.text) && /\p{L}{2}|\p{N}/u.test(l.text));
    if (lying.length === 0) return [];
    const on = pageName(at.now.model, p);
    const how = p.rotate === 180 ? "upside down" : lying.length === 1 ? "on its side" : "on their side";
    return [
      {
        key: `unturned ${on}`,
        at: on,
        seen: `${some(lying.map((l) => `"${cut(l.text, 32)}"`))} ${lying.length === 1 ? "stands" : "stand"} ${how}, where the page's own words read upright`,
        fix: `The page has a turn of its own (/Rotate ${p.rotate}): draw new words turned with it`,
        rank: 1,
      },
    ];
  });
}

/** A page's sides, the short one first: a page of the same paper laid the other way is no other paper. */
function sidesOf(p: PageModel): readonly [number, number] {
  const { w, h } = displaySize(p);
  return [Math.min(w, h) * p.userUnit, Math.max(w, h) * p.userUnit];
}
/** Sides within this share of one another are one paper: what a scanner cuts off differs by as much. */
const SAME = 0.03;
/** Paper this much larger or smaller is a plan folded in, a card or a label, set so on purpose. */
const NEAR = 1.35;
/** Paper this much larger is no paper anyone prints on: a picture's points taken for a page's. */
const VAST = 2.2;

/** "A4 portrait", of the papers that go by a letter and a number. */
const METRIC = /^[AB]\d/u;
/** Those of an American office. */
const OFFICE = /^(?:Letter|Legal)\b/u;

const close = (a: PageModel, b: PageModel): boolean => {
  const [x, y] = [sidesOf(a), sidesOf(b)];
  return Math.abs(x[0] - y[0]) <= SAME * y[0] && Math.abs(x[1] - y[1]) <= SAME * y[1];
};
const mistaken = (a: PageModel, b: PageModel): boolean => {
  const ratios = sidesOf(a).map((v, i) => v / (sidesOf(b)[i] ?? v));
  return ratios.every((r) => r <= NEAR && r >= 1 / NEAR) || ratios.every((r) => r >= VAST);
};

/** The paper most of the file's pages are on, as one of them; null where no paper has two in three. */
function usual(pages: readonly PageModel[]): PageModel | null {
  const [first] = pages.map((p) => ({ p, n: pages.filter((q) => close(q, p)).length })).toSorted((a, b) => b.n - a.n);
  return first !== undefined && first.n * 3 >= pages.length * 2 ? first.p : null;
}

/** "page 3", "pages 3 and 7", "pages 3 to 9". */
function placesOf(ns: readonly number[]): string {
  const [first = 0, last = 0] = [ns[0], ns.at(-1)];
  if (ns.length === 1) return `page ${first}`;
  if (last - first === ns.length - 1 && ns.length > 2) return `pages ${first} to ${last}`;
  return `pages ${ns.slice(0, 6).join(", ").replace(/, (\d+)$/u, ns.length > 6 ? ", $1" : " and $1")}${ns.length > 6 ? ` and ${ns.length - 6} more` : ""}`;
}

/** Numbers in order, those that follow one another together. */
export function rowsOf(ns: readonly number[]): number[][] {
  const rows: number[][] = [];
  for (const n of ns) {
    const row = rows.at(-1);
    if (row?.at(-1) === n - 1) row.push(n);
    else rows.push([n]);
  }
  return rows;
}
/** New pages in a row from which on they are another document put in whole, which keeps its own paper. */
const WHOLE = 3;

/** Whether a page is the paper it was, less of it shown: a white foot cut off, or all but a table. */
const isCropped = (p: PageModel, old: PageModel): boolean => p.boxes.media.join(" ") === old.boxes.media.join(" ");

/** Pages on other paper than the rest of the file, but those that were so before. */
function otherPaper(at: PdfLook, before: (p: PageModel) => PageModel | undefined): Finding[] {
  const { pages } = at.now.model;
  const main = usual(at.was === null ? pages : at.was.model.pages) ?? usual(pages);
  if (main === null || !pages.some((p) => close(p, main))) return [];
  const odd = pages.filter((p) => {
    const old = before(p);
    if (close(p, main) || !mistaken(p, main) || (old !== undefined && (close(p, old) || isCropped(p, old)))) return false;
    // With no old file to go by, only a paper of the other country's is taken for a slip: Legal among Letter is a bundle's.
    return at.was !== null || (!/pt$/u.test(p.size + main.size) && METRIC.test(p.size) !== METRIC.test(main.size));
  });
  const own = new Set(rowsOf(odd.filter((p) => before(p) === undefined).map((p) => pages.indexOf(p))).filter((row) => row.length < WHOLE).flat());
  // A lease on Legal paper, put behind Letter pages as it was signed, is a bundle's too.
  const slips = odd.filter((p) => before(p) !== undefined || (own.has(pages.indexOf(p)) && !(OFFICE.test(p.size) && OFFICE.test(main.size))));
  return [...Map.groupBy(slips, (p) => p.size).values()].map((ps): Finding => {
    const on = placesOf(ps.map((p) => pages.indexOf(p) + 1));
    const [are, it, kept] = ps.length === 1 ? ["it is", "it", "it was to keep its"] : ["they are", "them", "they were to keep their"];
    return {
      key: `paper ${on}`,
      at: on,
      seen: `${are} ${paper(ps[0] ?? main)}, where the other pages are ${paper(main)}`,
      fix: `Unless ${kept} own, set ${it} on the paper of the others, with the words still inside the margins`,
      rank: 3,
    };
  });
}
/** A page's paper as a person says it: "A4 portrait", "56 × 42 in". */
const paper = (p: PageModel): string => (/pt$/u.test(p.size) ? `${sidesOf(p).map((v) => Math.round(v / 7.2) / 10).join(" × ")} in` : p.size);

export function pagesAskew(at: PdfLook): Finding[] {
  const before = beforeOf(at);
  return [...turned(at, before), ...unturned(at, before), ...otherPaper(at, before)];
}
