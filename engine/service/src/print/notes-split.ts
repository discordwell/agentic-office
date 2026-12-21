// Speaker notes parted into the pages they are drawn on: the paragraphs up to a cut and from it on, a paragraph cut in
// its midst going on with no indent, bullet or number of its own, and a list numbered on from where it was.
import {
  BULLETS,
  PPR_ATTRS,
  PPR_KIDS,
  withAttr,
  withKid,
  type El,
} from "../core/deck-write/el.ts";
import { levelOf, type Item, type Para } from "../core/deck-write/para.ts";
import { A } from "../core/pml/xml.ts";
import type { Cut } from "./notes-room.ts";

const NUMBER = /\bstartAt="(\d+)"/u;

const autoNumber = (p: Para): string | null =>
  p.pPr?.kids.find((k) => k.ns === A && k.local === "buAutoNum")?.xml ?? null;

/** The number each numbered paragraph shows: one more than the one before it at its level in the same list. */
function numbersOf(paras: readonly Para[]): (number | null)[] {
  let open = new Map<number, { readonly auto: string; readonly n: number }>();
  return paras.map((p) => {
    const level = levelOf(p);
    const auto = autoNumber(p);
    // A paragraph with no number ends the lists of its level and deeper; an outer one goes on past it.
    open = new Map([...open].filter(([l]) => l < level || (l === level && auto !== null)));
    if (auto === null) return null;
    const had = open.get(level);
    const n = had?.auto === auto ? had.n + 1 : Number(NUMBER.exec(auto)?.[1] ?? 1);
    open.set(level, { auto, n });
    return n;
  });
}

/** The paragraph's own number stated as where its list starts. */
function numberedFrom(p: Para, n: number): Para {
  const auto = autoNumber(p);
  if (auto === null || p.pPr === null) return p;
  const xml = NUMBER.test(auto)
    ? auto.replace(NUMBER, `startAt="${n}"`)
    : auto.replace(/\s*\/?>/u, (end) => ` startAt="${n}"${end.trim()}`);
  return { ...p, pPr: withKid(p.pPr, BULLETS, A, { local: "buAutoNum", xml }, PPR_KIDS) };
}

/** The list numbers on a page that starts at `from`: each list goes on from the number its first paragraph there has. */
function numberedOn(paras: readonly Para[], from: number, numbers: readonly (number | null)[]): Para[] {
  const starts = new Map<string, number>();
  return paras.map((p, k) => {
    const n = numbers[from + k] ?? null;
    if (n === null) return p;
    const list = `${levelOf(p)} ${autoNumber(p) ?? ""}`;
    const start = starts.get(list) ?? n;
    // A list that starts afresh further down keeps its own start.
    if (n < start) return p;
    starts.set(list, start);
    return numberedFrom(p, start);
  });
}

function cutItem(x: Item | undefined, offset: number): [Item[], Item[]] {
  if (x === undefined) return [[], []];
  if (x.kind !== "run" || offset <= 0) return [[], [x]];
  const part = (text: string): Item[] => (text === "" ? [] : [{ ...x, text, raw: null }]);
  return [part(x.text.slice(0, offset).trimEnd()), part(x.text.slice(offset))];
}

/** The rest of a paragraph cut in its midst: it goes on at the paragraph's left edge, with no space over it. */
function going(pPr: El | null): El | null {
  if (pPr === null) return null;
  const pfx = pPr.qname.replace(/pPr$/u, "");
  const flush = withAttr(pPr, "indent", "0", PPR_ATTRS);
  const none = withKid(flush, BULLETS, A, { local: "buNone", xml: `<${pfx}buNone/>` }, PPR_KIDS);
  return withKid(none, ["spcBef"], A, null, PPR_KIDS);
}

/** The paragraphs before `cut` and from it on. */
function partedAt(paras: readonly Para[], cut: Cut): [Para[], Para[]] {
  const p = paras[cut.para];
  if (p === undefined) return [[...paras], []];
  const [head, tail] = cutItem(p.items[cut.item], cut.offset);
  const before = [...p.items.slice(0, cut.item), ...head];
  const after = [...tail, ...p.items.slice(cut.item + 1)];
  const whole = before.every((x) => x.kind === "run" && x.text.trim() === "");
  return [
    [...paras.slice(0, cut.para), ...(whole ? [] : [{ ...p, items: before }])],
    [whole ? p : { ...p, pPr: going(p.pPr), items: after }, ...paras.slice(cut.para + 1)],
  ];
}

/** The notes on each page they are drawn on: under the slide first, then on pages of their own. */
export function notesPages(paras: readonly Para[], cuts: readonly Cut[]): Para[][] {
  const numbers = numbersOf(paras);
  const pages: Para[][] = [];
  let rest: Para[] = [...paras];
  // Cuts are placed in the whole notes: taken from the last one back, each leaves the ones before it as they are.
  for (const cut of [...cuts].reverse()) {
    const [before, after] = partedAt(rest, cut);
    pages.unshift(numberedOn(after, cut.para, numbers));
    rest = before;
  }
  return [rest, ...pages];
}
