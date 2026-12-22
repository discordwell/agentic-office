// The paragraphs, runs and tables of one part of a file joined to others, each in the style that has its look there:
// a paragraph that names no style names one where the joined file's Normal looks otherwise, and one its style numbers
// names its own file's list, where the style is another file's too.
import { markupAt } from "../constructs/xml.ts";
import { PPR_ORDER } from "../revisions/write/para.ts";
import { child, children, wVal, type Named } from "../wml/index.ts";
import { edgeKept } from "./edge.ts";
import type { FileLists } from "./lists.ts";
import { first, placed, type Item } from "./source.ts";
import type { FileStyles, Under } from "./styles.ts";
import { goneAt } from "./theme.ts";
import { elementRange, type XmlSplice } from "../xml/index.ts";

const styleOf = (n: Named, pr: number, name: string): string | null => {
  const el = pr < 0 ? -1 : child(n, pr, name);
  return el < 0 ? null : (wVal(n, el) ?? null);
};

/** The table whose cell a paragraph or a table stands in, or -1: a text box in a cell is a place of its own. */
function tableAround(n: Named, i: number): number {
  for (let at = n.t.parent[i] ?? -1; at >= 0; at = n.t.parent[at] ?? -1) {
    if (n.name[at] === "w:tbl") return at;
    if (n.name[at] === "w:txbxContent") return -1;
  }
  return -1;
}

/** The splice that gives a style element another style; null takes it out. */
function restyled(n: Named, el: number, was: string | null, to: string | null): XmlSplice[] {
  if (el < 0 || was === to) return [];
  if (to === null) return [goneAt(n, el)];
  const local = (n.name[el] ?? "").slice(2);
  return [{ ...elementRange(n.t, el), text: markupAt(n, el).tag(local, [["w:val", to]], true) }];
}

/** The splice that ends a section with paragraph `p`, whose own properties hold no section's yet. */
export function sectionOn(n: Named, p: number, sect: string): XmlSplice {
  const pPr = child(n, p, "w:pPr");
  const el = markupAt(n, p).w.el("pPr");
  const [at] = pPr < 0 ? [] : placed(n, pPr, children(n, pPr), [{ name: "w:sectPr", xml: sect }], PPR_ORDER);
  return at ?? first(n, p, `<${el}>${sect}</${el}>`);
}

export class Paragraphs {
  private readonly n: Named;
  private readonly styles: FileStyles;
  private readonly lists: FileLists;
  /** Each table that takes the file's document defaults under its own style; the style of each. */
  private readonly under = new Set<number>();
  private readonly styleOfTable = new Map<number, string | null>();

  private readonly moved: 1 | -1 | null;

  /** `moved`: where the file's tables start is counted otherwise in the joined file (edge.ts). */
  constructor(n: Named, styles: FileStyles, lists: FileLists, moved: 1 | -1 | null) {
    this.moved = moved;
    this.n = n;
    this.styles = styles;
    this.lists = lists;
  }

  /** `sect`: section properties each paragraph is to end with, by its token. */
  splices(sect: ReadonlyMap<number, string>): XmlSplice[] {
    const { n } = this;
    const held = new Map<number, (string | null)[]>();
    const paras: [p: number, table: number][] = [];
    const tables: number[] = [];
    for (let i = 0; i < n.t.count; i++) {
      if (n.name[i] === "w:tbl") tables.push(i);
      if (n.name[i] !== "w:p") continue;
      const table = tableAround(n, i);
      paras.push([i, table]);
      held.set(table, [...(held.get(table) ?? []), styleOf(n, child(n, i, "w:pPr"), "w:pStyle")]);
    }
    for (const t of tables) {
      const own = styleOf(n, child(n, t, "w:tblPr"), "w:tblStyle");
      this.styleOfTable.set(t, own);
      if (!this.styles.fits(new Set(held.get(t) ?? []), own)) this.under.add(t);
    }
    return [
      ...paras.flatMap(([p, table]) => this.paragraph(p, table, sect.get(p) ?? null)),
      ...tables.flatMap((t) => this.table(t)),
      ...this.runs(),
    ];
  }

  private runs(): XmlSplice[] {
    const { n } = this;
    const out: XmlSplice[] = [];
    for (let i = 0; i < n.t.count; i++) {
      if (n.name[i] !== "w:rStyle") continue;
      const was = wVal(n, i) ?? null;
      out.push(...restyled(n, i, was, was === null ? null : this.styles.char(was)));
    }
    return out;
  }

  private table(t: number): XmlSplice[] {
    const { n } = this;
    const pr = child(n, t, "w:tblPr");
    if (pr < 0) return [];
    const under = this.under.has(t) ? "table" : "style";
    const change = child(n, child(n, pr, "w:tblPrChange"), "w:tblPr");
    const styled = [pr, change].filter((x) => x >= 0).flatMap((x) => {
      const el = child(n, x, "w:tblStyle");
      const was = styleOf(n, x, "w:tblStyle");
      const to = this.styles.table(was, under);
      if (el >= 0) return restyled(n, el, was, to?.id ?? null);
      return to === null || to.byDefault ? [] : [first(n, x, markupAt(n, x).tag("tblStyle", [["w:val", to.id]], true))];
    });
    const inside = tableAround(n, t) >= 0;
    return this.moved === null || inside ? styled : [...styled, ...edgeKept(n, t, this.moved, this.styles.tableLook(styleOf(n, pr, "w:tblStyle")))];
  }

  private paragraph(p: number, table: number, sect: string | null): XmlSplice[] {
    const { n } = this;
    const pPr = child(n, p, "w:pPr");
    const under = this.under.has(table) ? "table" : "style";
    const around = this.styleOfTable.get(table);
    const own = this.properties(p, pPr, under, around);
    const items = [...own.items, ...(sect === null ? [] : [{ name: "w:sectPr", xml: sect }])];
    const old = pPr < 0 ? -1 : child(n, child(n, pPr, "w:pPrChange"), "w:pPr");
    const before = old < 0 ? { splices: [], items: [] } : this.properties(p, old, under, around, false);
    const { w } = markupAt(n, p);
    const all = [...items].sort((a, b) => PPR_ORDER.indexOf(a.name) - PPR_ORDER.indexOf(b.name));
    const added =
      pPr >= 0
        ? placed(n, pPr, children(n, pPr), items, PPR_ORDER)
        : all.length === 0 ? [] : [first(n, p, `<${w.el("pPr")}>${all.map((x) => x.xml).join("")}</${w.el("pPr")}>`)];
    return [...own.splices, ...added, ...before.splices, ...(old < 0 ? [] : placed(n, old, children(n, old), before.items, PPR_ORDER))];
  }

  /** What one w:pPr (-1: none) of paragraph `p` needs to look as it did. `numbered`: its list too. */
  private properties(p: number, pPr: number, under: Under, around: string | null | undefined, numbered = true): { splices: XmlSplice[]; items: Item[] } {
    const { n } = this;
    const el = pPr < 0 ? -1 : child(n, pPr, "w:pStyle");
    const was = styleOf(n, pPr, "w:pStyle");
    const to = this.styles.para(was, under, around);
    const m = markupAt(n, pPr < 0 ? p : pPr);
    const splices = restyled(n, el, was, to.id);
    const items: Item[] = el < 0 && to.id !== null && !to.byDefault ? [{ name: "w:pStyle", xml: m.tag("pStyle", [["w:val", to.id]], true) }] : [];
    const numPr = pPr < 0 ? -1 : child(n, pPr, "w:numPr");
    const own = numPr < 0 ? -1 : child(n, numPr, "w:numId");
    if (own >= 0) {
      const id = Number(wVal(n, own) ?? 0);
      splices.push(...restyled(n, own, String(id), String(this.lists.use(id))));
    } else if (to.list !== null && numbered) {
      const ilvl = numPr < 0 ? -1 : child(n, numPr, "w:ilvl");
      const list = { ...to.list, ilvl: ilvl < 0 ? to.list.ilvl : Number(wVal(n, ilvl) ?? 0) };
      const xml = `<${m.w.el("numPr")}>${m.tag("ilvl", [["w:val", String(list.ilvl)]], true)}${m.tag("numId", [["w:val", String(this.lists.use(list.numId))]], true)}</${m.w.el("numPr")}>`;
      if (numPr >= 0) splices.push({ ...elementRange(n.t, numPr), text: xml });
      else items.push({ name: "w:numPr", xml });
      const ind = this.styles.indentOver(was, list);
      if (ind.size > 0 && (pPr < 0 || child(n, pPr, "w:ind") < 0))
        items.push({ name: "w:ind", xml: m.tag("ind", [...ind].map(([k, v]) => [`w:${k}`, v] as const), true) });
    }
    return { splices, items };
  }
}
