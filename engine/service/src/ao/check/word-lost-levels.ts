// Points of a Word file's lists that lost their level (lost-levels.ts), bulleted or numbered. A heading's level is its own.
import { listLevel, paragraphStyleName, styleParaProps } from "../../core/index.ts";
import { levelsSaid, lostLevelsIn, type Line } from "./lost-levels.ts";
import { some, type Finding } from "./things.ts";
import type { TextPara, WordRead } from "./word-read.ts";

/** A twentieth of a point in EMU. */
const TWIP = 635;

interface Item extends Line {
  readonly p: TextPara;
}

/** Where the words of a list's item begin: by its own indent, else by its list's level where it names the list itself, else by its style. */
function leftOf({ view }: WordRead, p: TextPara, list: { readonly listId: number; readonly level: number }): number {
  const { sheet, numbering } = view.wdoc;
  const [ofLevel, ofStyle] = [listLevel(numbering, sheet, list.listId, list.level)?.indent.left, styleParaProps(sheet, p.para.styleId).left];
  return p.para.para.left ?? (p.para.numPr === null ? (ofStyle ?? ofLevel) : (ofLevel ?? ofStyle)) ?? 0;
}

/** The lists of its text, each by its items, with no other line between them. */
function listsOf(r: WordRead): Item[][] {
  const lists: Item[][] = [];
  let goesOn = false;
  for (const p of r.paras) {
    if (p.words === "") continue;
    const list = p.body?.list ?? null;
    if (list === null || p.heading !== null || p.cell) {
      goesOn = false;
      continue;
    }
    if (!goesOn) lists.push([]);
    goesOn = true;
    lists.at(-1)?.push({ words: p.words, left: leftOf(r, p, list) * TWIP, p });
  }
  return lists;
}

/** How an item is put under its point again: by the style it had, by its list's level, else by its own indent. */
function putBack(now: WordRead, old: Item, is: Item): string {
  const { sheet } = now.view.wdoc;
  const [had, has] = [old.p.para.styleId, is.p.para.styleId];
  if (had !== null && had !== has && sheet.byId.has(had)) return `its style "${paragraphStyleName(sheet, had)}"`;
  const [was, level] = [old, is].map((i) => i.p.body?.list?.level ?? 0) as [number, number];
  return was > level ? `w:ilvl ${was}` : `w:ind w:left="${old.left / TWIP}"`;
}

export function lostWordLevels(was: WordRead, now: WordRead): Finding[] {
  const listOf = new Map(listsOf(now).flatMap((list) => list.map((i) => [i.words, list] as const)));
  return listsOf(was).flatMap((list): Finding[] => {
    const those = new Set(list.map((i) => listOf.get(i.words)).filter((is) => is !== undefined));
    return [...those].flatMap((is) => {
      const lost = lostLevelsIn(list, is);
      const by = lost.flatMap((l) => {
        const [a, b] = [list[l.was], is[l.now]];
        return a === undefined || b === undefined ? [] : [putBack(now, a, b)];
      });
      return levelsSaid(lost, "text", "the text", some([...new Set(by)]));
    });
  });
}
