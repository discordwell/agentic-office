// Looks a change to a Word file lost or brought in without a word: a paragraph written anew whose bold words are bold
// no more, or are all bold; new words in another typeface or size than those beside them; a style changed under
// paragraphs nobody touched; a heading or a list item that is plain text now.
import { boldRows, type RowCell } from "./bold-rows.ts";
import { attr, child, headingLevel, paragraphStyleName, type StyleSheet } from "../../core/index.ts";
import { isAside } from "./asides.ts";
import { cut, listed, type Finding } from "./things.ts";
import { CODE_FACE } from "./markup-in.ts";
import { lostPlace } from "./word-lost-place.ts";
import { lostWhole } from "./word-lost-whole.ts";
import { paired } from "./pairs.ts";
import { breaks, headsShown, spokenIn, type TextPara, type ParaPairs, type WordRead } from "./word-read.ts";
import { passedOver, restyled, styledAnew } from "./word-whole.ts";
import { keptWords, styleLook, typeOf, wordsOf, type Look, type Word } from "./word-words.ts";

/** Paragraphs longer than this are not laid side by side word by word. */
const MOST_WORDS = 1500;
/** Places named one by one; past this many they are counted. */
const NAMED = 3;

const MARKS = {
  bold: "bold",
  italic: "italic",
  underlined: "underlined",
  struck: "struck out",
  colour: "in colour",
  highlight: "highlighted",
  raised: "raised or lowered in part",
} as const;
type Mark = keyof typeof MARKS;

const has = (look: Look, m: Mark): boolean => look[m] !== false && look[m] !== "";
const more = (n: number): string => (n > NAMED ? ` and ${n - NAMED} more` : "");
const quotes = (ps: readonly { readonly said: string }[], most = 40): string =>
  `${ps.slice(0, NAMED).map((p) => `"${cut(p.said, most)}"`).join(", ")}${more(ps.length)}`;

export interface Side {
  readonly from: TextPara;
  readonly to: TextPara;
  readonly was: readonly Word[];
  readonly now: readonly Word[];
  readonly kept: readonly [number, number][];
}

function sides(pairs: ParaPairs): Side[] {
  return [...pairs.to].flatMap(([from, to]): Side[] => {
    const [was, now] = [wordsOf(from), wordsOf(to)];
    if (was.length === 0 || now.length === 0 || was.length > MOST_WORDS || now.length > MOST_WORDS) return [];
    return [{ from, to, was, now, kept: keptWords(was, now) }];
  });
}

interface Flat {
  /** "bold", or "bold and in colour" for words that were both. */
  readonly how: string;
  /** Every word shows it now, where some did. */
  readonly spread: boolean;
  readonly words: string;
  readonly to: TextPara;
}

/** The marks that told some of a paragraph's words from the others, and that none of them, or all, show now. */
function flattened(s: Side): Flat[] {
  if (s.kept.length < 2) return [];
  const flat = (Object.keys(MARKS) as Mark[]).flatMap((mark) => {
    const marked = s.kept.filter(([i]) => has((s.was[i] as Word).look, mark));
    if (marked.length === 0 || marked.length === s.kept.length) return [];
    const after = s.kept.filter(([, j]) => has((s.now[j] as Word).look, mark)).length;
    if (after !== 0 && after !== s.kept.length) return [];
    const words = s.was.filter((w) => has(w.look, mark)).map((w) => w.text);
    return [{ mark, spread: after !== 0, words: words.join(" "), to: s.to }];
  });
  return [...Map.groupBy(flat, (f) => `${f.spread} ${f.words}`).values()].flatMap((fs) =>
    fs[0] === undefined ? [] : [{ spread: fs[0].spread, words: fs[0].words, to: s.to, how: listed(fs.map((f) => MARKS[f.mark])) }],
  );
}

function lostMarks(all: readonly Side[], at = "the text"): Finding[] {
  const groups = Map.groupBy(all.flatMap(flattened), (f) => `${f.how} ${f.spread}`);
  return [...groups.values()].flatMap((fs): Finding[] => {
    const [f] = fs;
    if (f === undefined) return [];
    const n = fs.length;
    const where = fs.slice(0, NAMED).map((x) => `"${cut(x.words, 40)}" in "${cut(x.to.said, 40)}"`).join(", ");
    return [
      {
        key: `look flattened ${at} ${f.how} ${f.spread} ${fs.map((x) => x.to.words.slice(0, 40)).join("|")}`,
        at,
        seen: f.spread
          ? `${n === 1 ? "a paragraph is" : `${n} paragraphs are`} ${f.how} from end to end now, where only some words were: ${where}${more(n)}`
          : `words that were ${f.how} in ${n === 1 ? "a paragraph" : `${n} paragraphs`} are plain now: ${where}${more(n)}`,
        fix: `Write ${n === 1 ? "the paragraph's" : "the paragraphs'"} words into the runs that held them, so each keeps its look`,
        rank: 2,
      },
    ];
  });
}

/** The typeface and size most of the words show in. */
function typeface(words: readonly Word[]): string {
  const counts = Map.groupBy(words, (w) => typeOf(w.look));
  return [...counts].reduce((a, b) => (b[1].length > a[1].length ? b : a), ["", [] as Word[]] as [string, Word[]])[0];
}

/** Words put into a paragraph that stood, in a typeface or size none of its others shows. */
function strangeWords(all: readonly Side[]): Finding[] {
  const odd = all.flatMap((s): { words: string; is: string; beside: string; to: TextPara }[] => {
    const kept = new Set(s.kept.map(([, j]) => j));
    const had = new Set([...kept].map((j) => typeOf((s.now[j] as Word).look)));
    const before = new Set(s.was.map((w) => typeOf(w.look)));
    const words = s.now.filter((w, j) => !kept.has(j) && !had.has(typeOf(w.look)) && !before.has(typeOf(w.look)));
    if (kept.size === 0 || isSign(words.map((w) => w.text).join("")) || words.every((w) => CODE_FACE.test(typeOf(w.look)))) return [];
    return [{ words: words.map((w) => w.text).join(" "), is: typeface(words), beside: [...had][0] ?? "", to: s.to }];
  });
  const [first] = odd;
  if (first === undefined) return [];
  return [
    {
      key: `strange words ${odd.map((o) => o.to.words.slice(0, 40)).join("|")}`,
      at: "the text",
      seen: `new words show in ${first.is} beside words in ${first.beside}: ${odd.slice(0, NAMED).map((o) => `"${cut(o.words, 40)}" in "${cut(o.to.said, 40)}"`).join(", ")}${more(odd.length)}`,
      fix: "Give the new words the typeface and size of those beside them",
      rank: 2,
    },
  ];
}

/** A sign alone, as a box to tick, stands in the face that has it: Word itself sets one in another than the text's. */
const isSign = (words: string): boolean => !/[\p{L}\p{N}]/u.test(words);

const role = (p: TextPara): string => `${p.heading === null ? "text" : `heading ${p.heading}`}${p.cell ? " in a table" : ""}`;

/** Up to this size, in points, words are small print, as a sender's line over an address: nobody sets it by the way. */
const SMALL = 8;

/** Where the text begins that stood before: past a new cover, new words with a page's end after them, which has a look of its own. */
function coverEnds(now: WordRead, pairs: ParaPairs): number {
  const first = Math.min(...[...pairs.to.values()].map((p) => p.index));
  if (!Number.isFinite(first)) return 0;
  const before = now.paras.slice(0, first);
  return before.some((p) => breaks(p.para)) || now.paras[first]?.para.para.pageBreak === true ? first : 0;
}

/** So many times the size of the text no line is by the way: a library's 11 beside 12 is. */
const LOUD = 1.3;
/** The share of a text's words that makes a typeface one of its own, in a text that has several. */
const OWN_FACE = 0.1;

/** What most words of a text show in, and the typefaces that enough of them have. */
interface Usual {
  readonly colour: string | undefined;
  readonly font: string | undefined;
  readonly size: number;
  readonly italic: boolean | undefined;
  readonly own: ReadonlySet<string>;
}
function usualOf(text: readonly Word[]): Usual {
  const by = <K>(of: (w: Word) => K): [K, Word[]][] => [...Map.groupBy(text, of)].toSorted((a, b) => b[1].length - a[1].length);
  const fonts = by((w) => w.look.font);
  const own = new Set(fonts.flatMap(([face, ws]) => (ws.length >= text.length * OWN_FACE ? [face] : [])));
  return { colour: by((w) => w.look.colour)[0]?.[0], font: fonts[0]?.[0], size: by((w) => w.look.size)[0]?.[0] ?? 0, italic: by((w) => w.look.italic)[0]?.[0], own };
}

/**
 * Whether a new paragraph is set apart on purpose, as a letterhead's line, a note or a caption is: in the typeface of
 * the text and all in a colour that most of the text has not, or bold and much larger, a line to be seen; or in one of the text's typefaces, smaller than most of it,
 * and in italics, or a note or a caption by how it begins.
 */
function setApart(p: TextPara, { colour, font, size, italic, own }: Usual): boolean {
  const all = (is: (l: Look) => boolean): boolean => wordsOf(p).every((w) => is(w.look));
  return (
    all((l) => l.font === font && has(l, "colour") && l.colour !== colour) ||
    (!p.cell && all((l) => l.font === font && l.bold && l.size >= size * LOUD)) ||
    (all((l) => own.has(l.font) && l.size < size) && (isAside(p.said) || (italic === false && all((l) => l.italic !== false))))
  );
}

/** Whether a paragraph shows as its style does, one that stood on empty lines alone before: a subtitle left open and filled in now. */
function filledIn(p: TextPara, is: string, was: WordRead, now: WordRead): boolean {
  const id = p.para.styleId;
  const those = id === null ? [] : was.paras.filter((o) => o.para.styleId === id);
  return those.length > 0 && those.every((o) => o.words === "") && typeOf(styleLook(now.view.wdoc.sheet, id)) === is;
}

/**
 * Whether a paragraph shows as another one of its own style does, as a heading beside headings: not where that style is
 * the text's. A note or a caption, where it shows as its style does and that has the text's typeface or one of its own.
 */
function asItsStyle(p: TextPara, is: string, stood: readonly TextPara[], sheet: StyleSheet): boolean {
  const id = p.para.styleId;
  if (id === null || id === sheet.defaultParagraph) return false;
  const [own, base] = [styleLook(sheet, id), styleLook(sheet, null)];
  if (isAside(p.said) && typeOf(own) === is && (own.font !== base.font || stood.some((o) => wordsOf(o).some((w) => w.look.font === own.font)))) return true;
  const those = stood.filter((o) => o.para.styleId === id);
  return those.some((o) => typeface(wordsOf(o)) === is) || (those.length > 0 && typeOf(styleLook(sheet, id)) === is);
}

/** The tables with new words alone, all in one typeface and size: a new table made to look so. */
function ownTables(now: WordRead, pairs: ParaPairs): ReadonlySet<number> {
  const fresh = new Set(pairs.fresh);
  const tables = Map.groupBy(now.paras.filter((p) => p.words !== ""), (p) => p.body?.cell?.table ?? null);
  return new Set([...tables].flatMap(([table, ps]) => (table !== null && ps.every((p) => fresh.has(p)) && new Set(ps.flatMap(wordsOf).map((w) => typeOf(w.look))).size === 1 ? [table] : [])));
}

/** Lines in one look, larger than the text, from which on it is the look of the file's headings. */
const HEADINGS = 3;
/** The looks that a file's headings were given by hand: a line in a table's cell that shows in one is another heading. */
function handHeadings(stood: readonly TextPara[]): ReadonlySet<string> {
  const each = stood.map(wordsOf);
  const [size] = [...Map.groupBy(each.flat(), (w) => w.look.size)].toSorted((a, b) => b[1].length - a[1].length)[0] ?? [Infinity];
  const larger = each.filter((ws) => ws.length > 0 && ws.every((w) => w.look.size > size && typeOf(w.look) === typeface(ws)));
  return new Set([...Map.groupBy(larger, typeface)].flatMap(([look, all]) => (all.length >= HEADINGS ? [look] : [])));
}

/** New paragraphs in a typeface or size that no other one of their kind shows, now or before. */
function strangeParas(was: WordRead, now: WordRead, pairs: ParaPairs): Finding[] {
  const [cover, tables] = [coverEnds(now, pairs), ownTables(now, pairs)];
  const stood = [...was.paras.filter((p) => p.words !== ""), ...pairs.to.values()];
  const seen = Map.groupBy(stood, role);
  const known = new Map([...seen].map(([r, ps]) => [r, new Set(ps.flatMap((p) => wordsOf(p).map((w) => typeOf(w.look))))] as const));
  const headings = handHeadings(stood);
  const usual = new Map([...seen].map(([r, ps]) => [r, usualOf(ps.flatMap(wordsOf))] as const));
  const odd = pairs.fresh.filter((p) => p.index >= cover).flatMap((p) => {
    const [types, text] = [known.get(role(p)), usual.get(role(p))];
    const is = typeface(wordsOf(p));
    if (types === undefined || text === undefined || is === "" || isSign(p.words) || types.has(is)) return [];
    if (tables.has(p.body?.cell?.table ?? -1) || asItsStyle(p, is, stood, now.view.wdoc.sheet) || (p.cell && headings.has(is))) return [];
    if (wordsOf(p).every((w) => w.look.size <= SMALL) || setApart(p, text)) return [];
    return filledIn(p, is, was, now) ? [] : [{ words: p.words, said: p.said, is, p }];
  });
  return [...Map.groupBy(odd, (o) => `${o.is} ${role(o.p)}`).values()].flatMap((os): Finding[] => {
    const [o] = os;
    if (o === undefined) return [];
    const like = typeface((seen.get(role(o.p)) ?? []).flatMap((p) => wordsOf(p)));
    return [
      {
        key: `strange paragraphs ${os.map((x) => x.words.slice(0, 40)).join("|")}`,
        at: "the text",
        seen: `${os.length === 1 ? "a new paragraph shows" : `${os.length} new paragraphs show`} in ${o.is}, where the document's ${o.p.cell ? "other table cells" : "others"} show in ${like}: ${quotes(os)}`,
        fix: "Give them the style and the look of the paragraphs beside them",
        rank: 2,
      },
    ];
  });
}

/**
 * Paragraphs that stood and got other words, all of them in a typeface or size that no other one of their kind shows,
 * where most of those that nobody touched show the one it had: as a script leaves one whose words it sets as a whole.
 */
function strangeAnew(was: WordRead, all: readonly Side[], same: readonly Side[]): { readonly findings: readonly Finding[]; readonly told: ReadonlySet<TextPara> } {
  const known = new Map([...Map.groupBy([...was.paras, ...same.map((s) => s.to)], role)].map(([r, ps]) => [r, new Set(ps.flatMap((p) => wordsOf(p).map((w) => typeOf(w.look))))] as const));
  const shown = new Map([...Map.groupBy(same, (s) => role(s.to))].map(([r, ss]) => [r, ss.map((s) => typeface(s.now))] as const));
  const odd = all.flatMap((s) => {
    const [had, is, words] = [typeface(s.was), typeface(s.now), s.to.words];
    if (s.from.words === words || had === is || CODE_FACE.test(is) || (s.kept.length === 0 && !s.to.cell) || isSign(words) || s.now.some((w) => typeOf(w.look) !== is)) return [];
    if (known.get(role(s.to))?.has(is) === true) return [];
    const others = shown.get(role(s.to)) ?? [];
    const still = others.filter((x) => x === had).length;
    return still * 2 <= others.length ? [] : [{ to: s.to, said: s.to.said, cell: s.to.cell, words, is, had }];
  });
  const findings = [...Map.groupBy(odd, (o) => `${o.is}|${o.had}|${o.cell}`).values()].flatMap((os): Finding[] => {
    const [o] = os;
    if (o === undefined) return [];
    const [one, what] = [os.length === 1, o.cell ? "table cell" : "paragraph"];
    return [
      {
        key: `strange anew ${os.map((x) => x.words.slice(0, 40)).join("|")}`,
        at: "the text",
        seen: `${one ? `a ${what} with new words shows` : `${os.length} ${what}s with new words show`} in ${o.is} now, where ${one ? "it" : "they"} showed in ${o.had} as the document's others do: ${quotes(os)}`,
        fix: `Write the words into the run that held the old ones (python-docx: p.runs[0].text, not ${o.cell ? "cell" : "p"}.text), or give them that typeface and size`,
        rank: 2,
      },
    ];
  });
  return { findings, told: new Set(odd.map((o) => o.to)) };
}

/** Rows that stood in a table, all alike in a column, from which a new one's cell there has their look to take. */
const ROWS = 2;
interface Cell {
  readonly p: TextPara;
  readonly column: number;
  readonly is: string;
}
/** The rows of each table under its heading, by the words of their cells. */
const rowsOf = (read: WordRead): (readonly Cell[])[][] => {
  const cells = read.paras.flatMap((p) => (p.words === "" || p.body?.cell == null || p.body.cell.row === 1 ? [] : [{ p, ...p.body.cell, is: typeface(wordsOf(p)) }]));
  return [...Map.groupBy(cells, (c) => c.table).values()].map((all) => [...Map.groupBy(all, (c) => c.row).values()]);
};
/** The fill of its cell, by the token of each paragraph in a table. */
function fillsIn(read: WordRead): ReadonlyMap<number, string> {
  const body = read.view.wdoc.stories.find((s) => s.scope === "body");
  if (body === undefined) return new Map();
  const { named: n, blocks } = body;
  const cells = blocks.flatMap((b) => (b.k === "tbl" ? b.rows.flatMap((r) => r.cells) : []));
  const fill = (at: number): string => (attr(n, child(n, child(n, at, "w:tcPr"), "w:shd"), "w", "fill") ?? "auto").replace("auto", "");
  return new Map(cells.flatMap((c) => c.blocks.map((b) => [b.at, fill(c.at)] as const)));
}
/** New rows bold among plain ones, a table at a time. */
function rowsBold(was: WordRead, now: WordRead): Finding[] {
  const rows = (read: WordRead): RowCell[][][] => {
    const fills = fillsIn(read);
    const cells = read.paras.flatMap((p) => (p.body?.cell == null ? [] : [{ p, ...p.body.cell }]));
    return [...Map.groupBy(cells, (c) => c.table).values()].map((all) => [...Map.groupBy(all, (c) => c.row).values()].map((row) =>
      [...Map.groupBy(row, (c) => c.column).values()].map((ps): RowCell => ({ text: ps.map((c) => c.p.said).join(" ").trim(), bold: ps.flatMap((c) => wordsOf(c.p)).every((w) => w.look.bold), fill: fills.get(ps[0]?.p.para.at ?? -1) ?? "" }))));
  };
  return boldRows("the text", rows(was), rows(now));
}
const saidIn = (row: readonly Cell[]): string => row.map((c) => c.p.said).join(" | ");
/**
 * New rows of a table that stood, in another typeface or size than each of the rows beside them has in every such column,
 * though some other cell of the document had it: `strangeParas` names the look that none had.
 */
function strangeRows(was: WordRead, now: WordRead): Finding[] {
  const had = new Set(rowsOf(was).flatMap((rows) => rows.map(saidIn)));
  const known = new Set(was.paras.flatMap((p) => (p.cell ? wordsOf(p).map((w) => typeOf(w.look)) : [])));
  const odd = rowsOf(now).flatMap((rows) => {
    const [stood, fresh] = [rows.filter((r) => had.has(saidIn(r))), rows.filter((r) => !had.has(saidIn(r)))];
    if (stood.length < ROWS) return [];
    const looks = new Map([...Map.groupBy(stood.flat(), (c) => c.column)].map(([column, cs]) => [column, new Set(cs.map((c) => c.is))] as const));
    return fresh.flatMap((row) => {
      const [[is = "", other], [beside = "", another]] = [new Set(row.map((c) => c.is)), new Set(row.flatMap((c) => [...(looks.get(c.column) ?? [])]))];
      return row.length < 2 || is === "" || beside === "" || other !== undefined || another !== undefined || is === beside || !known.has(is) ? [] : [{ said: saidIn(row), is, beside }];
    });
  });
  return [...Map.groupBy(odd, (o) => `${o.is}|${o.beside}`).values()].flatMap((os): Finding[] => {
    const [o] = os;
    if (o === undefined) return [];
    return [{
      key: `strange rows ${os.map((x) => x.said.slice(0, 40)).join("|")}`,
      at: "the text",
      seen: `${os.length === 1 ? "a new table row shows" : `${os.length} new table rows show`} in ${o.is}, where the rows beside ${os.length === 1 ? "it" : "them"} show in ${o.beside}: ${quotes(os)}`,
      fix: `Give ${os.length === 1 ? "its" : "their"} cells the look of the row above, run by run, as a copy of that row has it`,
      rank: 2,
    }];
  });
}

/** Text of this size, in points, is large print, which nobody sets by the way. */
const LARGE = 14;

/**
 * Whether the letters are all that is new, with every word as it was: larger ones, in all of the text or in its headings
 * alone, or one typeface from end to end, each in the size it had.
 */
function onlyLetters(same: readonly Side[], pairs: ParaPairs): boolean {
  const worded = [...pairs.to].filter(([a]) => a.words !== "").length;
  if (same.length !== worded || [...pairs.fresh, ...pairs.cut].some((p) => p.words !== "")) return false;
  const larger = same.every(({ was: [a], now: [b] }) => a !== undefined && b !== undefined && a.look.font === b.look.font && (a.look.size < b.look.size || typeOf(a.look) === typeOf(b.look)));
  const faces = new Set(same.flatMap((s) => s.now.map((w) => w.look.font)));
  return larger || (faces.size === 1 && same.every(({ was: [a], now: [b] }) => a?.look.size === b?.look.size));
}

/** The most, in points, that text grows or shrinks by to fit its pages, as nobody sees who has not both files. */
const STEP = 1;

/**
 * Whether a style's text is set a little larger or smaller and nothing else, all of it: none of the text that showed in
 * the typeface and size of `from` stayed behind.
 */
const isSetFiner = (from: Look, to: Look, same: readonly Side[]): boolean =>
  from.font === to.font && Math.abs(from.size - to.size) <= STEP &&
  !same.some(({ from: p, was: [a], now: [b] }) => p.heading === null && a !== undefined && b !== undefined && typeOf(a.look) === typeOf(from) && typeOf(b.look) === typeOf(from));

/** The sizes in points between which the print of a table is read with no trouble, and is no heading. */
const [FINE, COARSE] = [7, 14];
/** Whether a style that tables alone are set in was made smaller or larger as a whole and nothing else, as one asks for whose table is to fit. */
const isTablePrint = (from: Look, to: Look, those: readonly Side[]): boolean =>
  from.font === to.font && to.size >= FINE && to.size <= COARSE &&
  those.every(({ from: p, to: q, now: [w] }) => p.cell && q.cell && (w === undefined || typeOf(w.look) === typeOf(to)));

/**
 * The styles that show otherwise now, with the paragraphs nobody wrote anew that show it. Where most styles in use
 * changed alike, or text was made larger or put in one typeface and nothing else, it was to change; and where all of a
 * style's text is a little smaller, as many words were to fit.
 */
function changedStyles(was: WordRead, now: WordRead, same: readonly Side[], pairs: ParaPairs): Finding[] {
  if (restyled(same).length > 0 || onlyLetters(same, pairs)) return [];
  const [a, b] = [was.view.wdoc.sheet, now.view.wdoc.sheet];
  const first = (words: readonly Word[]): string => (words[0] === undefined ? "" : typeOf(words[0].look));
  const [body, own] = [styleLook(a, null), styleLook(b, null)];
  if (own.font === body.font && own.size > body.size && own.size >= LARGE) return [];
  const looks = [...Map.groupBy(same, (s) => s.from.para.styleId)].flatMap(([id, ss]) => {
    const [before, after] = [styleLook(a, id), styleLook(b, id)];
    const [from, to] = [typeOf(before), typeOf(after)];
    const n = ss.filter((s) => first(s.was) !== first(s.now)).length;
    return from === to || n === 0 || isSetFiner(before, after, same) || isTablePrint(before, after, ss) ? [] : [{ said: `"${paragraphStyleName(a, id)}" (${from} before, ${to} now)`, n }];
  });
  if (looks.length === 0) return [];
  const n = looks.reduce((sum, x) => sum + x.n, 0);
  return [
    {
      key: `styles changed ${looks.map((x) => x.said).join("|")}`,
      at: `the ${looks.length === 1 ? "style" : "styles"} ${looks.toSorted((x, y) => y.n - x.n).slice(0, NAMED).map((x) => x.said).join(", ")}${more(looks.length)}`,
      seen: `${n === 1 ? "a paragraph nobody wrote anew looks" : `${n} paragraphs nobody wrote anew look`} otherwise than before`,
      fix: "Give the new words a look of their own, not one through the style, unless the whole document was to change",
      rank: 3,
    },
  ];
}

/** Whether a paragraph stands under another heading than it did, and beside no item of a list: it went from its list into running text. */
function leftItsList(was: WordRead, now: WordRead, pairs: ParaPairs): (a: TextPara, b: TextPara) => boolean {
  const over = (paras: readonly TextPara[], at: number): TextPara | undefined => paras.slice(0, at).findLast((p) => p.heading !== null);
  return (a, b) => {
    const [from, to] = [over(was.paras, a.index), over(now.paras, b.index)];
    return (from === undefined ? undefined : pairs.to.get(from)) !== to && [b.index - 1, b.index + 1].every((k) => (now.paras[k]?.label ?? null) === null);
  };
}

/** Headings and list items whose words still stand, as plain text. One that went into a table's cell has its style still. */
function plainNow(was: WordRead, now: WordRead, pairs: ParaPairs): Finding[] {
  const isHeading = ({ heading, para }: TextPara): boolean => heading !== null || headingLevel(now.view.wdoc.sheet, para.styleId, para.outlineLvl) !== null;
  const all = [...pairs.to];
  // A heading typed over again as a contents list's line stands where it stood.
  const heads = (ps: Iterable<TextPara>, words: string): number => [...ps].filter((p) => p.heading !== null && p.words === words).length;
  const paras = [...pairs.to.values(), ...pairs.fresh];
  const lost = (words: string): boolean => heads(paras, words) < heads([...pairs.to.keys(), ...pairs.cut], words);
  const headings = all.filter(([a, b]) => a.heading !== null && !isHeading(b) && a.words === b.words && lost(a.words)).map(([, b]) => b);
  // One whose end is struck runs into the next, and has that one's number.
  const moved = leftItsList(was, now, pairs);
  const items = all.filter(([a, b]) => a.heading === null && a.label !== null && b.label === null && b.para.mark === null && a.words === b.words && !moved(a, b)).map(([, b]) => b);
  const said = (ps: readonly TextPara[], one: string, many: string, its: string): Finding[] =>
    ps.length === 0
      ? []
      : [
          {
            key: `plain now ${one} ${ps.map((p) => p.words.slice(0, 40)).join("|")}`,
            at: "the text",
            seen: `${ps.length === 1 ? `${one} is` : `${ps.length} ${many} are`} plain text now: ${quotes(ps)}`,
            fix: `Give ${ps.length === 1 ? "it" : "each"} its ${its}`,
            rank: 2,
          },
        ];
  return [
    ...said(headings, "a heading", "headings", "heading style"),
    ...said(items, "a list item", "list items", "bullet or number, the document's own and not a typed one, unless it was to be plain text"),
  ];
}

/** The looks that the words of the headers and footers lost, each held against the one on the same pages of the same section. */
function headLooks(was: WordRead, now: WordRead): Finding[] {
  const olds = new Map(headsShown(was).map((h) => [`${h.at} ${h.section} ${h.pages}`, h.scope] as const));
  const scopes = new Map(headsShown(now).flatMap((h) => {
    const old = olds.get(`${h.at} ${h.section} ${h.pages}`);
    return old === undefined ? [] : [[h.scope, { old, at: `the ${h.at}` }] as const];
  }));
  return [...scopes].flatMap(([scope, { old, at }]) => {
    const all = sides(paired(spokenIn(was, old), spokenIn(now, scope), (p) => p.words));
    return [...lostMarks(all, at), ...lostWhole(was, now, all, new Set(), at)];
  });
}

/** `whole`: that the file's look as a whole is another is said already. */
export function lookFindings(was: WordRead, now: WordRead, pairs: ParaPairs, whole = false): Finding[] {
  const all = sides(pairs);
  const same = all.filter((s) => s.from.words === s.to.words && s.from.para.styleId === s.to.para.styleId);
  const own = [...plainNow(was, now, pairs), ...lostMarks(all)];
  if (whole) return own;
  const anew = strangeAnew(was, all, same);
  const typefaces = styledAnew(was, now, pairs) ? [] : [...strangeParas(was, now, pairs), ...anew.findings, ...lostWhole(was, now, all, anew.told), ...headLooks(was, now), ...lostPlace(was, now, all), ...strangeRows(was, now), ...rowsBold(was, now), ...changedStyles(was, now, same, pairs)];
  return [...own, ...strangeWords(all), ...typefaces, ...passedOver(same)];
}
