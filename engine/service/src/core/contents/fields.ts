// The tables of contents of a story: each TOC field, the paragraphs its result stands in, the switches that say
// which headings it collects, and the entries it shows now. Word's own TOC switches: \o "1-3" the heading levels,
// \t "Style,1,Other,2" styles at levels, \u a paragraph's own outline level, \n "2-3" levels shown without a page
// number, \h entries as links, \z and \w and \x for the web and tabs, \c "Figure" a list of figures: the paragraphs
// that a SEQ field of that name numbers, in place of headings, \b "Name" the part of the text a bookmark marks, as each
// file's own has where files were joined. Any other switch builds a list a save does not make (of TC entries), so such
// a field is left as it is. Words and breaks beside the field in its first or last paragraph, a page break after its end among them, are kept as they are.
import { allPieces, type Named, type WBlock, type WPara } from "../wml/index.ts";
import { apart } from "@agentic-office/contracts/marks";
import { joined, keptByRun, keptWith } from "../kept.ts";
import { keptByNames } from "../wml/names.ts";
import { attr, children, fieldName, placesAmong, placesOf } from "../wml/index.ts";
import { elementRange, textContent, TOKEN } from "../xml/index.ts";
import { isCaption, seriesIn } from "./captions.ts";
import { symbolAt } from "./listed.ts";
import { deleted } from "./struck.ts";

export interface TocSwitches {
  /** The heading levels collected, from and to, from 1; null when \o is absent. */
  readonly levels: readonly [number, number] | null;
  /** Styles collected by \t, by their lower-case name, with their levels. */
  readonly styles: ReadonlyMap<string, number>;
  /** The levels whose entries show no page number. */
  readonly noPages: readonly [number, number] | null;
  /** \u: a paragraph's own outline level collects it. */
  readonly outline: boolean;
  /** \c: the series of captions collected, by its SEQ fields' name in small letters; null for a list of headings. */
  readonly captions: string | null;
  /** \b: the bookmark whose part of the text alone is collected; null for the whole text. */
  readonly bookmark: string | null;
}

/** One entry as the field shows it now: its level, from its TOC style (held.ts tells one in another), and its words, page number apart. */
export interface OldEntry {
  readonly para: WPara;
  readonly level: number | null;
  readonly words: string;
  readonly page: string;
  /** Its page number is not known yet: a tab, and a field with no result. */
  readonly blank?: true;
}

export interface TocField {
  /** The tokens of its begin, separate and end characters. */
  readonly begin: number;
  readonly separate: number;
  readonly end: number;
  readonly instr: string;
  /** The paragraphs the field stands in, in order: the begin's to the end's, every one a sibling of the first. */
  readonly paras: readonly WPara[];
  readonly switches: TocSwitches;
  /** The tokens between which the paragraphs it collects begin. */
  readonly part: { readonly from: number; readonly to: number };
  readonly entries: readonly OldEntry[];
  /** The lines right under it that stand in the styles of its entries and in no such field: entries it left out. */
  readonly under: readonly OldEntry[];
  /** The runs beside the field, before its begin in its first paragraph and after its end in its last, as markup. */
  readonly before: string;
  readonly after: string;
  /** Why a save does not update it, in words that end a sentence: a switch it does not build, or a shape. */
  readonly unsupported: string | null;
  /** Its paragraphs stand side by side and hold nothing beside it. */
  readonly alone: boolean;
}

const BUILT = new Set(["o", "t", "u", "n", "h", "z", "w", "x", "c", "b"]);

/** A switch's quoted or bare argument after `at` in the instruction's words. */
const argOf = (words: readonly string[], at: number): string =>
  (words[at + 1] ?? "").replace(/^"|"$/gu, "");

const range = (text: string): readonly [number, number] | null => {
  const m = /^(\d)(?:-(\d))?$/u.exec(text);
  return m === null ? null : [Number(m[1]), Number(m[2] ?? m[1])];
};

/** The switches of a TOC instruction; `unbuilt`: the one that asks for more than is built here, and so why none is. */
export function tocSwitches(instr: string): { readonly switches: TocSwitches; readonly unbuilt: string | null } {
  const words = instr.match(/"[^"]*"|\S+/gu) ?? [];
  let levels: readonly [number, number] | null = null;
  let noPages: readonly [number, number] | null = null;
  const styles = new Map<string, number>();
  let outline = false;
  let captions: string | null = null;
  let bookmark: string | null = null;
  let [unbuilt, others] = [null as string | null, false];
  for (const [k, w] of words.entries()) {
    const s = /^\\(\w)$/u.exec(w)?.[1]?.toLowerCase();
    if (s === undefined) continue;
    if (!BUILT.has(s)) unbuilt ??= `its \\${s} switch builds a list a save does not make`;
    // \a lists captions without their label and number, \f fields of its own.
    if (s === "f") others = true;
    if (s === "u") outline = true;
    if (s === "c" || s === "a") captions = argOf(words, k).toLowerCase();
    if (s === "b") bookmark = argOf(words, k).toLowerCase();
    if (s === "o") levels = range(argOf(words, k)) ?? [1, 9];
    if (s === "n") noPages = range(argOf(words, k)) ?? [1, 9];
    if (s === "t") {
      const parts = argOf(words, k).split(/[,;]/u);
      for (let i = 0; i + 1 < parts.length; i += 2)
        styles.set((parts[i] ?? "").trim().toLowerCase(), Number(parts[i + 1]));
    }
  }
  if (captions !== null && (captions === "" || outline || levels !== null || styles.size > 0))
    unbuilt ??= "its \\c switch stands beside another way to pick its lines";
  if (captions === null && !others && levels === null && styles.size === 0) levels = [1, 9];
  return { switches: { levels, styles, noPages, outline, captions, bookmark }, unbuilt };
}

/** The tokens between which a bookmark of this name, its case aside, stands; null for none. */
function marked(n: Named, name: string): TocField["part"] | null {
  let [from, id] = [-1, ""];
  for (const i of placesAmong(n, ["w:bookmarkStart", "w:bookmarkEnd"])) {
    if (from < 0 && n.name[i] === "w:bookmarkStart" && attr(n, i, "w", "name")?.toLowerCase() === name)
      [from, id] = [i, attr(n, i, "w", "id") ?? ""];
    else if (from >= 0 && n.name[i] === "w:bookmarkEnd" && attr(n, i, "w", "id") === id) return { from, to: i };
  }
  return null;
}

/** The paragraph that holds token `i`, or -1. */
export function paraOf(n: Named, i: number): number {
  let p = n.t.parent[i] ?? -1;
  while (p >= 0 && n.name[p] !== "w:p") p = n.t.parent[p] ?? -1;
  return p;
}

/** What a run's elements other than its text show. */
const SHOWN: Readonly<Record<string, string>> = { "w:tab": "⇥", "w:noBreakHyphen": "\u2011", "w:softHyphen": "\u00AD" };

/** Whether element `i` stands in a table's cell. */
function inCell(n: Named, i: number): boolean {
  let a = n.t.parent[i] ?? -1;
  while (a >= 0 && n.name[a] !== "w:tc") a = n.t.parent[a] ?? -1;
  return a >= 0;
}

/** The text a paragraph shows between tokens `from` and `to`: its w:t, a w:tab as ⇥, a hyphen of its own mark. */
export function textBetween(n: Named, from: number, to: number, symbol: typeof symbolAt = () => ""): string {
  let out = "";
  for (let i = from; i < to; i++) {
    if (n.t.kind[i] !== TOKEN.start && n.t.kind[i] !== TOKEN.empty) continue;
    if (n.name[i] === "w:t" && !deleted(n, i)) out += textContent(n.t, i);
    else if (n.name[n.t.parent[i] ?? -1] === "w:r" && !deleted(n, i)) out += SHOWN[n.name[i] ?? ""] ?? symbol(n, i);
  }
  return out;
}

/** Each paragraph of the story, its controls' too, by its token. */
const parasOf = (blocks: readonly WBlock[]): ReadonlyMap<number, WPara> =>
  joined([...parasByRun(blocks, [], [], (from, to) => parasInto(new Map(), blocks.slice(from, to)))]);
const parasByRun = keptByRun<ReadonlyMap<number, WPara>>();
function parasInto(out: Map<number, WPara>, blocks: readonly WBlock[]): Map<number, WPara> {
  for (const b of blocks)
    if (b.k === "p") out.set(b.at, b);
    else if (b.k === "sdt") parasInto(out, b.blocks);
  return out;
}

/**
 * A page number as an entry shows one: digits, roman numerals, or a letter as Word counts pages in letters; "- 3 -", "3rd",
 * and one after its chapter's, "2-14".
 */
const PAGE_LABEL = /^(?:\d+(?:st|nd|rd|th)?|[ivxlcdm]+|[IVXLCDM]+|([a-z])\1*|([A-Z])\2*|- ?\d+ ?-|(?:\d+|[IVXLCDM]+|[A-Z])[-.:\u2013\u2014]\d+)$/u;

/** What the last PAGEREF field of a paragraph shows, which is a page's number in whatever form; null for none. */
function referred(n: Named, para: WPara): string | null {
  const [from, to] = [para.at, n.t.pair[para.at] ?? para.at];
  const code = placesOf(n, "w:instrText").findLast((i) => i > from && i < to && /\bPAGEREF\b/iu.test(textContent(n.t, i)));
  const marks = code === undefined ? [] : placesOf(n, "w:fldChar").filter((i) => i > code && i < to);
  const separate = marks.find((i) => attr(n, i, "w", "fldCharType") === "separate");
  const end = marks.find((i) => attr(n, i, "w", "fldCharType") === "end");
  return separate === undefined || end === undefined || end < separate ? null : textBetween(n, separate, end, symbolAt);
}

const entriesBy = keptWith<OldEntry>();
/** The entry a paragraph shows between tokens `from` and `to`. `name`: its style's, whose level, as of "toc 2", is the entry's. */
const oldEntry = (n: Named, para: WPara, from: number, to: number, name: string): OldEntry =>
  entriesBy(para, [from, to, name], () => entryIn(n, para, from, to, name));

function entryIn(n: Named, para: WPara, from: number, to: number, name: string): OldEntry {
  const level = /^toc (\d)$/iu.exec(name)?.[1];
  const shown = apart(textBetween(n, from, to, symbolAt));
  const cut = shown.lastIndexOf("⇥");
  const page = cut < 0 ? "" : shown.slice(cut + 1);
  const blank = cut > 0 && page === "";
  const words = blank || PAGE_LABEL.test(page) || (page !== "" && page === referred(n, para)) ? shown.slice(0, cut) : shown;
  return {
    para,
    level: level === undefined ? null : Number(level),
    words,
    page: words === shown ? "" : page,
    ...(blank ? { blank } : {}),
  };
}

/** The next paragraph beside paragraph `p`, past text and marks between them (a bookmark's end); -1 for none. */
function nextPara(n: Named, p: number): number {
  let next = (n.t.pair[p] ?? p) + 1;
  while (
    next < n.t.count &&
    (n.t.kind[next] === TOKEN.text || (n.t.kind[next] === TOKEN.empty && n.name[next] !== "w:p"))
  )
    next++;
  return n.t.kind[next] === TOKEN.start && n.name[next] === "w:p" ? next : -1;
}

/** The lines right under a field's last paragraph `last` in the style of an entry, outside the fields' own `held`. */
function linesUnder(
  n: Named,
  paras: ReadonlyMap<number, WPara>,
  last: number,
  held: ReadonlySet<number>,
  styleName: (para: WPara) => string,
): OldEntry[] {
  const out: OldEntry[] = [];
  for (let p = nextPara(n, last); p >= 0 && !held.has(p); p = nextPara(n, p)) {
    const para = paras.get(p);
    const entry = para && oldEntry(n, para, p, n.t.pair[p] ?? p, styleName(para));
    if (entry === undefined || entry.level === null) break;
    if (entry.words !== "") out.push(entry);
  }
  return out;
}

/** The TOC fields of a story's top level, outside any pending deletion, each with its paragraphs and entries. */
export const tocFields = (n: Named, blocks: readonly WBlock[], styleName: (para: WPara) => string): readonly TocField[] =>
  fieldsBy(blocks, [n], () => tocFieldsIn(n, blocks, styleName));
/** By the story's blocks, which are read with the styles that `styleName` names. */
const fieldsBy = keptWith<readonly TocField[]>();

/** A TOC field by the tokens of its begin, separate and end characters, and its instruction. */
type Span = Pick<TocField, "begin" | "separate" | "end" | "instr">;
const spansBy = keptByNames<readonly Span[]>(["w:instrText", "w:fldChar"]);

function spansIn(n: Named): Span[] {
  const out: Span[] = [];
  const stack: { begin: number; instr: string; separate: number }[] = [];
  for (const i of placesAmong(n, ["w:instrText", "w:fldChar"])) {
    const top = stack.at(-1);
    if (n.name[i] === "w:instrText" && top !== undefined && top.separate < 0)
      top.instr += textContent(n.t, i);
    if (n.name[i] !== "w:fldChar" || deleted(n, i)) continue;
    const type = attr(n, i, "w", "fldCharType");
    if (type === "begin") stack.push({ begin: i, instr: "", separate: -1 });
    else if (type === "separate" && top !== undefined) top.separate = i;
    else if (type === "end" && top !== undefined) {
      stack.pop();
      if (stack.length === 0 && fieldName(top.instr) === "TOC") out.push({ ...top, instr: apart(top.instr), end: i });
    }
  }
  return out;
}

function tocFieldsIn(
  n: Named,
  blocks: readonly WBlock[],
  styleName: (para: WPara) => string,
): TocField[] {
  const found = spansBy(n, [], () => spansIn(n));
  if (found.length === 0) return [];
  const paras = parasOf(blocks);
  const out = found.map((f) => field(n, paras, f, f.end, styleName));
  const held = new Set(out.flatMap((f) => f.paras.map((p) => p.at)));
  const loose = (series: string | null): boolean =>
    series !== null && seriesIn(n).get(series) !== [...allPieces(blocks)].filter((p) => isCaption(p, series)).length;
  return out.map((f) => {
    const unsupported = f.unsupported ?? (loose(f.switches.captions) ? "a caption of it stands in a text box" : null);
    const last = f.paras.at(-1)?.at;
    const none = last === undefined || f.switches.captions !== null;
    return { ...f, unsupported, under: none ? [] : linesUnder(n, paras, last, held, styleName) };
  });
}

function field(
  n: Named,
  paras: ReadonlyMap<number, WPara>,
  f: { begin: number; instr: string; separate: number },
  end: number,
  styleName: (para: WPara) => string,
): Omit<TocField, "under"> {
  const first = paraOf(n, f.begin);
  const last = paraOf(n, end);
  const parent = n.t.parent[first] ?? -1;
  const list: WPara[] = [];
  let shape: string | null = inCell(n, first) ? "it stands in a table" : null;
  for (let p = first; p >= 0 && shape === null;) {
    const para = paras.get(p);
    if (para === undefined || n.t.parent[p] !== parent)
      shape = "its paragraphs are not side by side";
    if (para !== undefined) list.push(para);
    if (p === last) break;
    p = nextPara(n, p);
    if (p < 0) shape = "something other than a paragraph stands among its entries";
  }
  const before = shape === null ? beside(n, first, f.begin, false) : "";
  const after = shape === null ? beside(n, last, end, true) : "";
  if (before === null || after === null)
    shape = "something other than words and breaks stands beside it in its first or last paragraph";
  if (shape === null && list.some((p) => p.sect >= 0)) shape = "a section break stands in it";
  const { switches, unbuilt } = tocSwitches(f.instr);
  const { bookmark, captions } = switches;
  const part = bookmark === null ? { from: 0, to: n.t.count } : marked(n, bookmark);
  if (part === null) shape ??= "the bookmark its \\b switch names is not in the file";
  const start = (p: WPara): number => (p.at === first ? Math.max(f.separate, f.begin) : p.at);
  const stop = (p: WPara): number => (p.at === last ? end : (n.t.pair[p.at] ?? p.at));
  const entries = list
    .map((p) => oldEntry(n, p, start(p), stop(p), styleName(p)))
    // The entries of a list of captions stand side by side, in "Table of Figures" or any other style.
    .map((e) => (captions === null ? e : { ...e, level: 1 }))
    .filter((e) => e.words !== "");
  return {
    begin: f.begin,
    separate: f.separate,
    end,
    instr: f.instr,
    paras: list,
    switches,
    part: part ?? { from: 0, to: 0 },
    entries,
    before: before ?? "",
    after: after ?? "",
    unsupported: unbuilt ?? shape,
    alone: shape === null && before === "" && after === "",
  };
}

/** What a run beside the field may hold for a rebuild to keep it: words, tabs, breaks and their look. */
const KEPT = new Set([
  "w:rPr",
  "w:t",
  "w:tab",
  "w:br",
  "w:cr",
  "w:sym",
  "w:noBreakHyphen",
  "w:softHyphen",
  "w:lastRenderedPageBreak",
]);

/**
 * The runs of paragraph `para` before the run that holds the field's character `at`, or with `after` the runs after
 * it, as markup; a proofing mark among them is dropped. Null when anything else stands there, or shares that run.
 */
function beside(n: Named, para: number, at: number, after: boolean): string | null {
  const items = children(n, para).flatMap((c) => (n.name[c] === "w:ins" ? children(n, c) : [c]));
  let out = "";
  let past = false;
  for (const c of items) {
    const name = n.name[c] ?? "";
    if (name === "w:pPr") continue;
    if (c <= at && at <= (n.t.pair[c] ?? c)) {
      const own = (k: number): boolean => n.name[k] === "w:rPr" || n.name[k] === "w:fldChar";
      if (name !== "w:r" || !children(n, c).every(own)) return null;
      past = true;
    } else if (past === after && name !== "w:proofErr") {
      if (name !== "w:r" || !children(n, c).every((k) => KEPT.has(n.name[k] ?? ""))) return null;
      const range = elementRange(n.t, c);
      out += n.t.source.slice(range.from, range.to);
    }
  }
  return out;
}
