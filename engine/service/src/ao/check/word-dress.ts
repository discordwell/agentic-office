// How a Word file is dressed as a whole: its paper and margins, what tells its tables from bare rows, the language its
// words are marked as; and how the paragraphs of an old file that stand in a new one are set in each: by what most of
// their letters show, so that one paragraph set otherwise does not speak for the file.
import {
  attr,
  child,
  mainDocumentPart,
  mergePara,
  namedPart,
  outermost,
  readBorders,
  related,
  relationshipsOf,
  sectionProps,
  setupOf,
  styleBorders,
  styleChain,
  styleParaProps,
  type Borders,
  type Named,
  type SectionSetup,
  type StyleSheet,
  type WBlock,
  type WCell,
  type WPara,
  type WTable,
} from "../../core/index.ts";
import { drawsInside } from "../../core/ops/table-cell-looks.ts";
import { tablesOf } from "./word-cells-apart.ts";
import { langIn, wordsOf, type Look } from "./word-words.ts";
import { Most, type Face, type Turn } from "./whole-look.ts";
import type { ParaPairs, TextPara, WordRead } from "./word-read.ts";

export interface Dress {
  /** The setup of the section that holds most of the text; null for a file with no words. */
  readonly page: Pick<SectionSetup, "width" | "height" | "margins"> | null;
  /** The language its words are marked as, without its country; "" for none. */
  readonly language: string;
  readonly tables: Tables;
}
export interface Lie {
  readonly align: string;
  readonly first: number;
  /** Lines' distance as a multiple; 0 for one in points. */
  readonly line: number;
}
export interface Turns {
  readonly text: Turn<Face> | null;
  /** Of the text in no list and no table. */
  readonly lie: Turn<Lie> | null;
  readonly headings: Turn<Pick<Look, "font" | "colour">> | null;
}
export interface Tables {
  readonly all: number;
  /** The widths of each one's columns, as its grid gives them. */
  readonly grids: readonly string[];
  readonly lined: number;
  readonly shaded: number;
  /** Those whose first row is bold. */
  readonly bold: number;
  /** Long ones whose first row stands again on each page. */
  readonly repeating: number;
  readonly long: number;
  /** Cells that hold a figure, and those of them that stand at the right. */
  readonly figures: number;
  readonly right: number;
}

/** A table of more rows than this stands on two pages or more, wherever it begins. */
const LONG = 45;
const FIGURE = /^[-+(]?\p{Sc}?\s?\d[\d\s.,]*\s?(?:%|\p{Sc})?\)?$/u;
const NIL = new Set(["nil", "none"]);
const draws = (b: Borders): boolean => Object.values(b).some((e) => !NIL.has(e.val));

function pageOf(read: WordRead, n: Named): Dress["page"] {
  const sects = sectionProps(n);
  const most = new Most<number>();
  for (const p of read.paras) most.add(sects.findIndex((s) => s > p.para.at), p.words.length);
  const at = sects.at(most.get() ?? -1);
  return at === undefined ? null : setupOf(n, at);
}

const faceOf = ({ font, size }: Look): Face => ({ font, size });
const headingOf = ({ font, colour }: Look): Pick<Look, "font" | "colour"> => ({ font, colour });
function lieOf(sheet: StyleSheet, { para }: TextPara): Lie {
  const p = mergePara(styleParaProps(sheet, para.styleId), para.para);
  const line = p.lineRule === undefined || p.lineRule === "auto" ? (p.line ?? 240) / 240 : 0;
  return { align: p.align ?? "left", first: p.first ?? 0, line };
}

export function turnsOf(was: WordRead, now: WordRead, pairs: ParaPairs): Turns {
  const [text, lie, headings] = [new Most<Turn<Face>>(), new Most<Turn<Lie>>(), new Most<Turn<Pick<Look, "font" | "colour">>>()];
  const plain = (p: TextPara): boolean => !p.cell && p.label === null;
  for (const [a, b] of pairs.to) {
    const [x, y] = [wordsOf(a)[0]?.look, wordsOf(b)[0]?.look];
    if (x === undefined || y === undefined || (a.heading === null) !== (b.heading === null)) continue;
    const n = b.words.length;
    if (a.heading !== null) headings.add([headingOf(x), headingOf(y)], n);
    else text.add([faceOf(x), faceOf(y)], n);
    if (a.heading === null && plain(a) && plain(b)) lie.add([lieOf(was.view.wdoc.sheet, a), lieOf(now.view.wdoc.sheet, b)], n);
  }
  return { text: text.get(), lie: lie.get(), headings: headings.get() };
}

/** A fill that shows: not white and not none. */
export const fills = (n: Named, shd: number): boolean =>
  !["auto", "ffffff"].includes((attr(n, shd, "w", "fill") ?? "auto").toLowerCase()) || attr(n, shd, "w", "themeFill") !== undefined;

/** The table styles that shade cells or line them by a rule of their own, as a first row's, their chains' included. */
function styleRules(read: WordRead): { readonly lines: (id: string | null) => boolean; readonly fills: (id: string | null) => boolean } {
  const sheet = read.view.wdoc.sheet;
  const n = namedPart(read.doc, related(relationshipsOf(read.doc, mainDocumentPart(read.doc)), "styles"));
  const having = (name: string, shows: (n: Named, at: number) => boolean): ReadonlySet<string> =>
    new Set(n === null ? [] : outermost(n, n.t.root, "w:style").flatMap((s) => (outermost(n, s, name).some((x) => shows(n, x)) ? [attr(n, s, "w", "styleId") ?? ""] : [])));
  const lined = having("w:tcBorders", (n, x) => draws(readBorders(n, x)));
  const filled = having("w:shd", fills);
  const chain = (id: string | null): string[] => styleChain(sheet, id ?? sheet.defaultTable).map((s) => s.id);
  return { lines: (id) => draws(styleBorders(sheet, id)) || chain(id).some((s) => lined.has(s)), fills: (id) => chain(id).some((s) => filled.has(s)) };
}

export const parasIn = (c: WCell): WPara[] => c.blocks.flatMap((b) => (b.k === "p" ? [b] : []));

/** What tells a table from bare rows: lines, by itself, by its cells or by its style, and shading. */
export function linesOf(read: WordRead, n: Named): { readonly lined: (t: WTable) => boolean; readonly shaded: (t: WTable) => boolean } {
  const style = styleRules(read);
  return {
    lined: (t) => {
      const own = child(n, child(n, t.at, "w:tblPr"), "w:tblBorders");
      return drawsInside(n, t) || (own < 0 ? style.lines(t.styleId) : draws({ ...styleBorders(read.view.wdoc.sheet, t.styleId), ...readBorders(n, own) }));
    },
    shaded: (t) => style.fills(t.styleId) || outermost(n, t.at, "w:shd").some((x) => fills(n, x)),
  };
}

/** Every table, with those that stand in another's cells, as where two languages stand side by side. */
export const everyTable = (blocks: readonly WBlock[]): WTable[] => tablesOf(blocks).flatMap((t) => [t, ...t.rows.flatMap((r) => r.cells.flatMap((c) => everyTable(c.blocks)))]);

function tablesIn(read: WordRead, n: Named, blocks: readonly WBlock[]): Tables {
  const sheet = read.view.wdoc.sheet;
  const { lined, shaded } = linesOf(read, n);
  const all = everyTable(blocks).filter((t) => t.rows.length > 1 && t.rows.some((r) => r.cells.length > 1));
  const bold = (t: WTable): boolean => {
    const paras = (t.rows[0]?.cells ?? []).flatMap(parasIn).flatMap((p) => read.at.get(p.at) ?? []);
    const head = paras.flatMap(wordsOf);
    return head.length > 0 && head.every((w) => w.look.bold);
  };
  const figures = all.flatMap((t) => t.rows.flatMap((r) => r.cells.flatMap(parasIn))).filter((p) => FIGURE.test(read.at.get(p.at)?.words ?? ""));
  const align = (p: WPara): string => mergePara(styleParaProps(sheet, p.styleId), p.para).align ?? "left";
  const long = all.filter((t) => t.rows.length > LONG);
  return {
    all: all.length,
    grids: all.map((t) => outermost(n, child(n, t.at, "w:tblGrid"), "w:gridCol").map((c) => attr(n, c, "w", "w") ?? "").join(" ")),
    lined: all.filter(lined).length,
    shaded: all.filter(shaded).length,
    bold: all.filter(bold).length,
    ...{ long: long.length, repeating: long.filter((t) => t.rows[0]?.header === true).length },
    ...{ figures: figures.length, right: figures.filter((p) => ["right", "end"].includes(align(p))).length },
  };
}

export function dressOf(read: WordRead): Dress | null {
  const body = read.view.wdoc.stories.find((s) => s.scope === "body");
  const spoken = read.paras.filter((p) => p.words !== "");
  if (body === undefined || spoken.length === 0) return null;
  const language = new Most<string>();
  for (const p of spoken) language.add(langIn(p), p.words.length);
  return {
    page: pageOf(read, body.named),
    language: language.get() ?? "",
    tables: tablesIn(read, body.named, body.blocks),
  };
}
