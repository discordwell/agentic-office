// Words set as a mark on a page, large or across it, as "DRAFT": those that nobody sees, since the page's own ground or
// its scanned picture is drawn over them, and those that spoil the page's words, drawn over them with nothing to see
// them through. The letters of a word set across a page stand on no line, so the page's lines do not tell of it.
import type { EngineDoc } from "@agentic-office/contracts";
import type { PageMark } from "./model.ts";
import { invisible, type PageHiddenInput } from "./hidden.ts";
import { isAcross, type EngineChar } from "./lines.ts";
import { isSpace } from "./spaces.ts";

/** Letters so many times the size of others are a mark on them, and the least size of one, in points. */
const LARGE = { times: 3, least: 24 } as const;
/** The share of a letter still seen under a mark below which the letter is spoiled. */
const SPOILED = 0.5;
const OPAQUE = 255;
/** Pages read for the words a mark spoils: it is alike on all of them, and each page is drawn anew to tell. */
const PAGES = 8;

const drawn = (c: EngineChar): boolean => c.obj >= 0 && !invisible(c) && !isSpace(c.ch);

/** The letters of a page set across it or large, each run of them in one look and in the order they are drawn. */
function runsOf(chars: readonly EngineChar[], size: number): (readonly EngineChar[])[] {
  const runs: EngineChar[][] = [];
  const alike = (a: EngineChar, b: EngineChar): boolean => Math.abs(a.size - b.size) < 0.5 && Math.abs(a.angle - b.angle) < 1 && a.color === b.color;
  for (const c of chars) {
    if (!drawn(c) || !(isAcross(c) || c.size >= Math.max(LARGE.least, LARGE.times * size))) continue;
    const run = runs.at(-1);
    const last = run?.at(-1);
    if (run !== undefined && last !== undefined && alike(last, c)) run.push(c);
    else runs.push([c]);
  }
  return runs;
}

/** The words of a run: a gap wider than a letter parts two. */
const wordsOf = (run: readonly EngineChar[]): string =>
  run.reduce((text, c, i) => {
    const last = run[i - 1];
    const apart = last !== undefined && Math.hypot(c.origin.x - last.origin.x, c.origin.y - last.origin.y) > 1.2 * c.size;
    return `${text}${apart ? " " : ""}${c.ch}`;
  }, "");

/** The size of most of a page's letters. */
function bodyOf(chars: readonly EngineChar[]): number {
  const sizes = chars.filter(drawn).map((c) => c.size).sort((a, b) => a - b);
  return sizes[Math.floor(sizes.length / 2)] ?? 0;
}

/** The whole word round a character of the page. */
function wordAt(chars: readonly EngineChar[], i: number): string {
  const ends = (k: number): boolean => chars[k] === undefined || isSpace(chars[k].ch);
  let [from, to] = [i, i];
  while (!ends(from - 1)) from--;
  while (!ends(to + 1)) to++;
  return chars.slice(from, to + 1).map((c) => c.ch).join("");
}

/** The words that the marks drawn over them spoil. */
async function spoiled({ page, chars }: PageHiddenInput, mark: readonly EngineChar[], engine: Pick<EngineDoc, "stillShown">): Promise<string[]> {
  const [over, size] = [new Set(mark.filter((c) => c.alpha === OPAQUE).map((c) => c.obj)), mark[0]?.size ?? 0];
  const box = { x0: Math.min(...mark.map((c) => c.rect.x0)), x1: Math.max(...mark.map((c) => c.rect.x1)), top: Math.min(...mark.map((c) => c.rect.top)), bottom: Math.max(...mark.map((c) => c.rect.bottom)) };
  const first = Math.min(...over);
  const under = chars.flatMap((c, i) =>
    drawn(c) && c.obj < first && c.size * LARGE.times <= size && c.rect.x1 > box.x0 && c.rect.x0 < box.x1 && c.rect.bottom > box.top && c.rect.top < box.bottom ? [{ i, c }] : [],
  );
  if (over.size === 0 || under.length === 0 || page > PAGES) return [];
  const shares = (await engine.stillShown?.(page - 1, under.map(({ c }) => ({ rect: c.rect, obj: c.obj, over: [...over] }))).catch(() => null)) ?? [];
  return [...new Set(under.flatMap(({ i }, k) => ((shares[k] ?? 1) < SPOILED ? [wordAt(chars, i)] : [])))];
}

/** The marks of a page. `covered`: its characters that something is drawn over. */
export async function marksOf(p: PageHiddenInput, covered: ReadonlySet<number>, engine: Pick<EngineDoc, "stillShown">): Promise<PageMark[]> {
  const hidden = new Set([...covered].flatMap((i) => p.chars[i] ?? []));
  const out: PageMark[] = [];
  for (const run of runsOf(p.chars, bodyOf(p.chars))) {
    const under = run.every((c) => hidden.has(c));
    out.push({ text: wordsOf(run), across: run.some(isAcross), under, spoils: under ? [] : await spoiled(p, run, engine) });
  }
  return out;
}
