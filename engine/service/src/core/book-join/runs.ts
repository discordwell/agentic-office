// The words of a cell that have looks of their own, as somebody made one of them bold: the runs of its text, taken from
// where the file has them to where another cell is written.
import { childNamed, childrenNamed, localOf, tokensOf } from "../refs/sheet-xml.ts";
import type { HolderBook } from "../refs/index.ts";
import { elementAlone, type CellModel } from "../sml/index.ts";
import { childElements, tagName, textContent, type XmlTokens } from "../xml/index.ts";
import { grafted } from "./graft.ts";

export class Runs {
  readonly #book: HolderBook;
  #items: readonly number[] | null = null;

  constructor(book: HolderBook) {
    this.#book = book;
  }

  /** The runs of a cell's text under the prefix of the part they go into; undefined for a text of one look. */
  of(c: CellModel): ((prefix: string) => string) | undefined {
    const { doc, model } = this.#book;
    const s = c.rich ? model.sheets.find((x) => x.key === c.at.sheet) : undefined;
    const alone = s?.part == null ? undefined : elementAlone(doc, s, c.at);
    if (alone === undefined) return undefined;
    const { t, el: cell } = alone;
    const own = childNamed(t, cell, "is");
    if (own !== undefined) return runsIn(t, own);
    const v = childNamed(t, cell, "v");
    if (v === undefined || model.strings.part === null || !/\st\s*=\s*["']s["']/u.test(t.source.slice(t.nameEnd[cell], t.start[cell + 1]))) return undefined;
    const sst = tokensOf(doc, model.strings.part);
    this.#items ??= childrenNamed(sst, sst.root, "si");
    const item = this.#items[Number(textContent(t, v))];
    return item === undefined ? undefined : runsIn(sst, item);
  }
}

function runsIn(t: XmlTokens, holder: number): ((prefix: string) => string) | undefined {
  const runs = childElements(t, holder).filter((el) => localOf(t, el) === "r" || localOf(t, el) === "t");
  return runs.length === 0 || tagName(t, holder) === "" ? undefined : (prefix) => runs.map((el) => grafted(t, el, { prefix })).join("");
}
