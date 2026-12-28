// origin: which of some earlier versions a file was made from that came back from another program, by what stands in
// them: the paragraphs of a document or a deck, the cells of a workbook, and their order. The version it was made from
// differs from it by what was done there alone; any other differs by that and by what lies between the two versions.
import { apart } from "@agentic-office/contracts/marks";
import { inTurns, type Steps } from "@agentic-office/contracts/turns";
import { decodeText, DEFAULT_LIMITS, increasing, textSteps, wordsOf, type PackageKind } from "@agentic-office/service/core";
import type { Origin, Refused } from "./types.ts";

const FORMATS: Readonly<Record<PackageKind, Origin["format"]>> = { wordprocessing: "word", spreadsheet: "workbook", presentation: "deck" };
/** Of all that stands in the two files, so much must be in both, by its length, for one to be made from the other. */
const SHARED = 0.3;
const READ = /\.(?:main|header|footer|footnotes|endnotes|comments|worksheet|sharedstrings|slide|notesslide)\+xml$/u;

/** What each saving of a file writes anew. */
const NOISE = /\s(?:\w+:rsid\w*|w14:(?:paraId|textId)|spans|xml:space)="[^"]*"|<w:(?:proofErr|lastRenderedPageBreak)\b[^>]*>/gu;

/** A piece of a part from the end of one paragraph, or row, to the end of the next. */
class Piece {
  /** What it says: a paragraph's line, or one for each cell that holds something. */
  readonly lines: readonly string[];
  /** The number of its row in a sheet. */
  readonly row: number;
  readonly #xml: string;
  #look: string | null = null;
  constructor(xml: string, lines: readonly string[], row = 0) {
    this.lines = lines;
    this.row = row;
    this.#xml = xml;
  }
  /** How it is written, but for what each saving writes anew and the numbers of rows. */
  get look(): string {
    return (this.#look ??= this.#xml.replace(NOISE, "").replace(/(\sr="[A-Z]*)\d+"/gu, '$1"'));
  }
}
/** The pieces made so far, each by its markup: one that several versions have is made once. */
type Made = Map<string, Piece>;

interface Content {
  readonly pieces: readonly Piece[];
  readonly lines: readonly string[];
  /** Each line, with how often it stands there. */
  readonly times: ReadonlyMap<string, number>;
}

const said = (xml: string, tag: RegExp): string => decodeText([...xml.matchAll(tag)].map((m) => m[1]).join(""));
const WORDS = /<w:t(?:\s[^>]*)?>([^<]*)</gu;
const STRUCK = /<w:delText(?:\s[^>]*)?>([^<]*)</gu;
const DRAWN = /<a:t(?:\s[^>]*)?>([^<]*)</gu;
const [T, V, F] = [/<t(?:\s[^>]*)?>([^<]*)</gu, /<v(?:\s[^>]*)?>([^<]*)</gu, /<f(?:\s[^>]*)?>([^<]*)</gu];

function paragraph(xml: string): Piece {
  const struck = xml.includes("<w:delText") ? said(xml, STRUCK) : "";
  return new Piece(xml, [`${said(xml, WORDS)}${struck === "" ? "" : `\n${struck}`}`]);
}
const drawn = (xml: string): Piece => new Piece(xml, [said(xml, DRAWN)]);

/** A reference to a cell in a formula, its row not held fast by a "$". */
const CELL = /(?<![\w$.])(\$?[A-Z]{1,3})(\d+)(?![\w(])/gu;
/** A row's cells. A formula names others by how many rows they are away, since a row put in anywhere above moves them all. */
function row(xml: string, strings: readonly string[]): Piece {
  const at = Number([...xml.matchAll(/<row\s[^>]*?\br="(\d+)"/gu)].at(-1)?.[1] ?? 0);
  const lines: string[] = [];
  for (const [, given = "", inner = ""] of xml.matchAll(/<c\s([^>]*?)(?:\/>|>(.*?)<\/c>)/gsu)) {
    const value = /(?:^|\s)t="s"/u.test(given) ? (strings[Number(said(inner, V))] ?? "") : `${said(inner, V)}${said(inner, T)}`;
    const formula = said(inner, F).replace(CELL, (_, column: string, n: string) => `${column}[${Number(n) - at}]`);
    if (value + formula !== "") lines.push(`${/(?:^|\s)r="([A-Z]+)/u.exec(given)?.[1] ?? ""} ${value}${formula === "" ? "" : ` =${formula}`}`);
  }
  return new Piece(xml, lines, at);
}
/** A sheet's text, or that of the list of strings, without the prefix that some programs set before each name. */
function plainNames(text: string): string {
  const prefix = /<(\w+:)(?:worksheet|sst)[\s>]/u.exec(text.slice(0, 2000))?.[1];
  return prefix === undefined ? text : text.replaceAll(`<${prefix}`, "<").replaceAll(`</${prefix}`, "</");
}

/** So many pieces are made in one step. */
const STEP = 500;
function* piecesOf(text: string, end: string, made: Made, make: (xml: string) => Piece): Steps<Piece[]> {
  const out: Piece[] = [];
  for (const xml of text.split(end)) {
    if (out.length % STEP === 0) yield;
    let piece = made.get(xml);
    if (piece === undefined) {
      const own = apart(xml);
      piece = make(own);
      made.set(own, piece);
    }
    out.push(piece);
  }
  return out;
}

/** What stands in a file, and its kind. `madeOf`: the pieces made so far under the same list of strings, which a workbook's cells are read by. */
function* contentOf(bytes: Uint8Array, madeOf: Map<string, Made>): Steps<(Content & { readonly kind: PackageKind }) | null> {
  const read = yield* textSteps(bytes, DEFAULT_LIMITS, READ);
  if (read === null) return null;
  const { kind, parts } = read;
  const table = plainNames(parts.find((p) => /sharedstrings\+xml$/u.test(p.type))?.xml.text ?? "");
  const made = madeOf.get(table) ?? new Map<string, Piece>();
  madeOf.set(table, made);
  const strings = [...table.matchAll(/<si>(.*?)<\/si>|<si\/>/gsu)].map((m) => said(m[1] ?? "", T));
  const pieces: Piece[] = [];
  const lines: string[] = [];
  for (const { type, xml } of parts) {
    if (/sharedstrings\+xml$/u.test(type)) continue;
    let last = 0;
    for (const piece of kind === "spreadsheet"
      ? yield* piecesOf(plainNames(xml.text), "</row>", made, (x) => row(x, strings))
      : yield* piecesOf(xml.text, kind === "presentation" ? "</a:p>" : "</w:p>", made, kind === "presentation" ? drawn : paragraph)) {
      pieces.push(piece);
      if (kind === "spreadsheet" && piece.lines.length > 0) {
        // Rows with nothing in them stand in a file or not, as the program has it that wrote it.
        if (piece.row > last + 1) lines.push(`${piece.row - last - 1} empty`);
        last = piece.row;
      }
      for (const line of piece.lines) lines.push(line);
    }
  }
  yield;
  const times = new Map<string, number>();
  for (const line of lines) times.set(line, (times.get(line) ?? 0) + 1);
  return { kind, pieces, lines, times };
}

/** By their length, how much of what stands in the two is in both, from 0 to 1. */
function shared(a: Content, b: Content): number {
  let [all, both] = [0, 0];
  for (const { times } of [a, b]) for (const [line, n] of times) if (line !== "") all += (line.length + 1) * n;
  for (const [line, n] of a.times) if (line !== "") both += (line.length + 1) * Math.min(n, b.times.get(line) ?? 0);
  return all === 0 ? 1 : (2 * both) / all;
}

/** What stands in `a` and not in `b`, each as often as it does there more. */
function without(a: readonly string[], b: readonly string[]): string[] {
  const left = new Map<string, number>();
  for (const x of b) left.set(x, (left.get(x) ?? 0) + 1);
  return a.filter((x) => {
    const n = left.get(x) ?? 0;
    left.set(x, n - 1);
    return n <= 0;
  });
}
/** How many of two rows of things are otherwise: one that stands for another is one, and so is one more or one less. */
const differing = (a: readonly string[], b: readonly string[]): number => Math.max(without(a, b).length, without(b, a).length);

const wordsIn = (line: string): string[] => wordsOf(line).flatMap((w) => (w.kind === "space" ? [] : [w.key]));
/** A word that stands in more of the lines at hand than so many tells none of them from the others. */
const COMMON = 12;
/**
 * How many lines and words are otherwise between two places. A line that has half of its words in common with one there
 * was changed, and the words that were are what counts; any other came or went, itself and each of its words.
 */
function changed(gone: readonly string[], come: readonly string[]): number {
  const [was, now] = [gone.map(wordsIn), come.map(wordsIn)];
  const holds = new Map<string, number[]>();
  now.forEach((words, k) => {
    for (const w of new Set(words)) {
      const lines = holds.get(w);
      if (lines === undefined) holds.set(w, [k]);
      else lines.push(k);
    }
  });
  const free = new Set(now.keys());
  const [left, right] = [[] as string[], [] as string[]];
  let out = 0;
  for (const words of was) {
    const both = new Map<number, number>();
    for (const w of new Set(words)) for (const k of (holds.get(w)?.length ?? 0) > COMMON ? [] : (holds.get(w) ?? [])) if (free.has(k)) both.set(k, (both.get(k) ?? 0) + 1);
    const [k = -1] = [...both].reduce<readonly [number, number] | []>((best, x) => (x[1] > (best[1] ?? 0) ? x : best), []);
    const other = now[k] ?? [];
    if (k >= 0 && 4 * (words.length - without(words, other).length) >= words.length + other.length) {
      out += differing(words, other);
      free.delete(k);
    } else {
      out++;
      left.push(...words);
    }
  }
  for (const k of free) right.push(...(now[k] ?? []));
  return out + free.size + without(left, right).length + without(right, left).length;
}

/**
 * How much has to be done to make the one of the other: a line put in another place is one thing, and so is a word, or a
 * line, that came, went or stands for another. Lines that stand once in both and in the same order stayed, and what is
 * between two of them is held against what is between them in the other.
 */
function* farFrom(a: Content, b: Content): Steps<number> {
  const at = new Map(b.lines.flatMap((line, k) => (b.times.get(line) === 1 && a.times.get(line) === 1 ? [[line, k] as const] : [])));
  yield;
  const stayed = increasing(a.lines.flatMap((line, k) => (at.has(line) ? [[k, at.get(line) ?? 0] as const] : [])));
  yield;
  const between: { readonly gone: string[]; readonly come: string[] }[] = [];
  let [i, k] = [0, 0];
  for (const [x, y] of [...stayed, [a.lines.length, b.lines.length] as const]) {
    let from = 0;
    while (i + from < x && k + from < y && a.lines[i + from] === b.lines[k + from]) from++;
    if (i + from < x || k + from < y) {
      const [was, now] = [a.lines.slice(i + from, x), b.lines.slice(k + from, y)];
      between.push({ gone: without(was, now), come: without(now, was) });
    }
    [i, k] = [x + 1, y + 1];
  }
  const [gone, come] = [between.flatMap((g) => g.gone), between.flatMap((g) => g.come)];
  const [went, came] = [without(gone, come), without(come, gone)].map((lines) => {
    const times = new Map<string, number>();
    for (const line of lines) times.set(line, (times.get(line) ?? 0) + 1);
    return { size: lines.length, times };
  });
  const taken = (lines: readonly string[], of: Map<string, number> | undefined): string[] =>
    lines.filter((line) => {
      const n = of?.get(line) ?? 0;
      of?.set(line, n - 1);
      return n > 0;
    });
  let out = gone.length - (went?.size ?? 0);
  for (const g of between) {
    yield;
    out += changed(taken(g.gone, went?.times), taken(g.come, came?.times));
  }
  return out;
}

/** How many pieces the two have written otherwise; Infinity where that is over half of them, since a program that writes a file its own way tells nothing by it. */
function writtenApart(a: Content, b: Content): number {
  const out = differing(a.pieces.map((p) => p.look), b.pieces.map((p) => p.look));
  return 4 * out > a.pieces.length + b.pieces.length ? Number.POSITIVE_INFINITY : out;
}

const isSame = (a: Uint8Array, b: Uint8Array): boolean => a.length === b.length && Buffer.compare(a, b) === 0;
/** The answer, where these versions would do as well as each other and better than any other. */
export const originAmong = (format: Origin["format"], alike: readonly number[]): Origin => ({ ok: true, format, index: alike.at(-1) ?? null, sure: alike.length === 1, alike });

function* steps(theirs: Uint8Array, earlier: readonly Uint8Array[]): Steps<Origin | Refused> {
  const made = new Map<string, Made>();
  const its = yield* contentOf(theirs, made);
  if (its === null) return { ok: false, refused: [{ edit: null, code: "file_unreadable", said: "`theirs` is no Word document, workbook, deck or PDF that can be read." }] };
  const format = FORMATS[its.kind];
  const equal = earlier.flatMap((e, k) => (isSame(e, theirs) ? [k] : []));
  if (equal.length > 0) return originAmong(format, equal);
  let near: { readonly index: number; readonly content: Content }[] = [];
  let least = Number.POSITIVE_INFINITY;
  for (const [index, e] of earlier.entries()) {
    const content = yield* contentOf(e, made);
    if (content === null || content.kind !== its.kind || shared(content, its) < SHARED) continue;
    const far = yield* farFrom(content, its);
    if (far > least) continue;
    if (far < least) near = [];
    near.push({ index, content });
    least = far;
  }
  if (near.length < 2) return originAmong(format, near.map((x) => x.index));
  const written = near.map(({ index, content }) => ({ index, apart: writtenApart(content, its) }));
  const fewest = Math.min(...written.map((x) => x.apart));
  return originAmong(format, written.filter((x) => x.apart === fewest).map((x) => x.index));
}

/** Which of `earlier` the file `theirs` was made from. */
export const originOf = (theirs: Uint8Array, earlier: readonly Uint8Array[]): Promise<Origin | Refused> => inTurns(steps(theirs, earlier));
