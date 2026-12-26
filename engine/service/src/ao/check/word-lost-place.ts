// Figures of a table that stood at the right, and lines that stood in the middle, that stand at the left since a script
// wrote them anew: python-docx's `cell.text = …` puts a new paragraph into the cell, without what set the old one.
import { attr, mainDocumentPart, mergePara, namedPart, outermost, related, relationshipsOf, styleChain, styleParaProps } from "../../core/index.ts";
import { cut, listed, type Finding } from "./things.ts";
import type { Side } from "./word-looks.ts";
import type { TextPara, WordRead } from "./word-read.ts";

export type Place = "at the right" | "in the middle" | "at the left";
/** Where a script does not put its words by itself. */
export const SIDES = ["at the right", "in the middle"] as const;
const PLACES: Readonly<Record<string, Place>> = { right: "at the right", end: "at the right", center: "in the middle" };
export const placeOf = (read: WordRead, { para }: TextPara): Place =>
  PLACES[mergePara(styleParaProps(read.view.wdoc.sheet, para.styleId), para.para).align ?? ""] ?? "at the left";
const FIGURE = /^[-+(]?\p{Sc}?\s?\d[\d\s.,]*\s?(?:%|\p{Sc})?\)?$/u;
/** Places named one by one; past this many they are counted. */
const NAMED = 3;
/** The fewest figures that show how a table sets them. */
const FIGURES = 3;
/** The share of its old words that a line holds still at least, to be the same one with a word or two changed. */
const SAME = 0.5;

/** The table styles that set where the words of their cells stand. */
export function placingStyles(read: WordRead): ReadonlySet<string> {
  const n = namedPart(read.doc, related(relationshipsOf(read.doc, mainDocumentPart(read.doc)), "styles"));
  return new Set(n === null ? [] : outermost(n, n.t.root, "w:style").flatMap((s) => (attr(n, s, "w", "type") === "table" && outermost(n, s, "w:jc").length > 0 ? [attr(n, s, "w", "styleId") ?? ""] : [])));
}

interface Lost {
  readonly s: Side;
  readonly had: Place;
}
const quoted = (ls: readonly Lost[]): string =>
  listed([...ls.slice(0, NAMED).map((l) => `"${cut(l.s.to.said, 40)}"`), ...(ls.length > NAMED ? [`${ls.length - NAMED} more`] : [])]);
const ENUM = { "at the right": "RIGHT", "in the middle": "CENTER", "at the left": "LEFT" } as const;
/** `who`: what a script sets there. */
const finding = (at: string, ls: readonly Lost[], had: Place, seen: string, who: string): Finding => ({
  key: `place lost ${at} ${ls.map((l) => l.s.to.words.slice(0, 20)).join("|")}`,
  at,
  seen,
  fix: `Set ${ls.length === 1 ? "it" : "them"} ${had} again (python-docx: ${who}.alignment = WD_ALIGN_PARAGRAPH.${ENUM[had]})`,
  rank: 2,
});
const CELL = "cell.paragraphs[0]";

export function lostPlace(was: WordRead, now: WordRead, all: readonly Side[]): Finding[] {
  const lost = all.flatMap((s): Lost[] => {
    const had = placeOf(was, s.from);
    return had === "at the left" || s.to.para.para.align !== undefined || placeOf(now, s.to) !== "at the left" || s.from.cell !== s.to.cell ? [] : [{ s, had }];
  });
  if (lost.length === 0) return [];
  const lines = lost.filter((l) => !l.s.to.cell && l.s.kept.length >= SAME * l.s.was.length);
  const own = lines.some((l) => l.s.from.words !== l.s.to.words) ? [...Map.groupBy(lines, (l) => l.had)] : [];
  const placing = placingStyles(now);
  const blocks = now.view.wdoc.stories.find((s) => s.scope === "body")?.blocks ?? [];
  const cells = Map.groupBy(now.paras.filter((p) => p.body?.cell != null && p.words !== ""), (p) => p.body?.cell?.table ?? -1);
  const sameColumn = lost.filter(({ s: { from, to } }) => to.body?.cell != null && from.body?.cell?.column === to.body.cell.column);
  const tables = [...Map.groupBy(sameColumn, (l) => l.s.to.body?.cell?.table ?? -1)].flatMap(([table, ls]): Finding[] => {
    const [t, ps] = [blocks[table], cells.get(table) ?? []];
    if (t?.k !== "tbl" || styleChain(now.view.wdoc.sheet, t.styleId ?? now.view.wdoc.sheet.defaultTable).some((s) => placing.has(s.id))) return [];
    const at = `the table "${cut(ps.filter((p) => p.body?.cell?.row === 1).map((p) => p.said).join(" | "), 60)}"`;
    const gone = new Set(ls.map((l) => l.s.to));
    const figures = ls.filter((l) => l.had === "at the right" && FIGURE.test(l.s.to.words));
    const isWhole = ps.every((p) => placeOf(now, p) === "at the left");
    if (isWhole) return figures.length < FIGURES ? [] : [finding(at, figures, "at the right", `its ${figures.length} figures stood at the right and stand at the left now: ${quoted(figures)}`, CELL)];
    /** Those written anew where the rest of their column, but for its heading, stands as they did. */
    const odd = ls.filter((l) => {
      const { row, column } = l.s.to.body?.cell ?? { row: 0, column: 0 };
      const others = ps.filter((p) => !gone.has(p) && p.body?.cell?.column === column && p.body.cell.row !== 1 && p.body.cell.row !== row);
      return l.s.from.words !== l.s.to.words && others.length > 0 && others.every((p) => placeOf(now, p) === l.had);
    });
    return [...Map.groupBy(odd, (l) => l.had)].map(([had, os]) =>
      finding(at, os, had, `${quoted(os)} ${os.length === 1 ? "stands" : "stand"} at the left now, where the rest of ${os.length === 1 ? "its" : "their"} column stands ${had}`, CELL),
    );
  });
  return [
    ...tables,
    ...own.map(([had, ls]) => finding("the text", ls, had, `${ls.length === 1 ? "a line" : `${ls.length} lines`} that stood ${had} ${ls.length === 1 ? "stands" : "stand"} at the left now: ${quoted(ls)}`, "p")),
  ];
}
