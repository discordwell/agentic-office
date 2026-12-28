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
  /** What it says: a paragraph's line, and one for each empty paragraph before it; of a row, one where a cell of it holds something. */
  readonly lines: readonly string[];
  /** In a sheet, the row's number, and the formulas in it that other cells share. */
  readonly row: number;
  readonly shared: readonly (readonly [string, string])[];
  readonly #xml: string;
  #look: string | null = null;
  constructor(xml: string, lines: readonly string[], row = 0, shared: Piece["shared"] = []) {
    this.lines = lines;
    this.row = row;
    this.shared = shared;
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

/** A piece's lines: the words before the paragraph's end, and an empty one for each paragraph before it that has no end of its own. What stands behind a part's last paragraph is no line. */
function linesOf(xml: string, tag: "w:p" | "a:p", words: string): string[] {
  const starts = [...xml.matchAll(tag === "w:p" ? /<w:p(?:\s[^>]*|\/)?>/gu : /<a:p(?:\s[^>]*|\/)?>/gu)].map((m) => m[0]);
  const empty = starts.filter((start) => start.endsWith("/>"));
  return [...empty.map(() => ""), ...(words !== "" || starts.length > empty.length ? [words] : [])];
}
function paragraph(xml: string): Piece {
  const struck = xml.includes("<w:delText") ? said(xml, STRUCK) : "";
  return new Piece(xml, linesOf(xml, "w:p", `${said(xml, WORDS)}${struck === "" ? "" : `\n${struck}`}`));
}
const drawn = (xml: string): Piece => new Piece(xml, linesOf(xml, "a:p", said(xml, DRAWN)));

const columnOf = (letters: string): number => [...letters].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
/** A reference to a cell in a formula. */
const CELL = /(?<![\w$.])\$?[A-Z]{1,3}\$?\d+(?![\w(])/gu;
/** A formula without the cells it names: a row or a column that somebody puts in anywhere has it name others. */
const shapeOf = (formula: string): string => formula.replace(CELL, "#").replace(/\s+/gu, "");
/** A cell that takes a formula from another: by this sign and its number, until the sheet is read. */
const SHARES = "\u0001";
/** A number as it is typed: of the last digits of a sum each program writes its own. */
const typed = (value: string): string => (/^-?[\d.]+(?:E[-+]?\d+)?$/iu.test(value) ? String(Number(Number(value).toPrecision(12))) : value);
/** So many cells or rows with nothing in them are told apart from one more. */
const EMPTY = 50;

/** A row as one line. A cell that works its value out counts by its formula, since that value follows from what stands elsewhere. */
function row(xml: string, strings: readonly string[]): Piece {
  const at = Number([...xml.matchAll(/<row\s[^>]*?\br="(\d+)"/gu)].at(-1)?.[1] ?? 0);
  const shared: (readonly [string, string])[] = [];
  let [line, column, last] = ["", 0, 0];
  for (const [, given = "", inner = ""] of xml.matchAll(/<c\s([^>]*?)(?:\/>|>(.*?)<\/c>)/gsu)) {
    const letters = /(?:^|\s)r="([A-Z]+)/u.exec(given)?.[1];
    column = letters === undefined ? column + 1 : columnOf(letters);
    const [, how = ""] = /<f(\s[^>]*?)?\/?>/u.exec(inner) ?? [];
    const number = /\st="shared"/u.test(how) ? /\ssi="(\d+)"/u.exec(how)?.[1] : undefined;
    const formula = shapeOf(said(inner, F));
    if (number !== undefined && formula !== "") shared.push([number, formula]);
    const value = /(?:^|\s)t="s"/u.test(given) ? (strings[Number(said(inner, V))] ?? "") : `${typed(said(inner, V))}${said(inner, T)}`;
    const holds = formula !== "" ? `=${formula}` : number !== undefined ? `=${SHARES}${number};` : value;
    if (holds === "") continue;
    line += `${"\t".repeat(Math.min(column - last, EMPTY))}${holds}`;
    last = column;
  }
  return new Piece(xml, line === "" ? [] : [line], at, shared);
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
    const formulas = new Map<string, string>();
    for (const piece of kind === "spreadsheet"
      ? yield* piecesOf(plainNames(xml.text), "</row>", made, (x) => row(x, strings))
      : yield* piecesOf(xml.text, kind === "presentation" ? "</a:p>" : "</w:p>", made, kind === "presentation" ? drawn : paragraph)) {
      pieces.push(piece);
      if (kind === "spreadsheet" && piece.lines.length > 0) {
        // Rows with nothing in them stand in a file or not, as the program has it that wrote it.
        if (piece.row > last + 1) lines.push("\t".repeat(Math.min(piece.row - last - 1, EMPTY)));
        last = piece.row;
      }
      for (const [number, formula] of piece.shared) formulas.set(number, formula);
      for (const line of piece.lines) lines.push(line.includes(SHARES) ? line.replace(/\u0001(\d+);/gu, (_, number: string) => formulas.get(number) ?? "") : line);
    }
  }
  yield;
  return { kind, pieces, lines, times: counted(lines) };
}

/** By their length, how much of the things in the two is in both, from 0 to 1. */
function shared(a: ReadonlyMap<string, number>, b: ReadonlyMap<string, number>): number {
  let [all, both] = [0, 0];
  for (const things of [a, b]) for (const [thing, n] of things) if (thing !== "") all += (thing.length + 1) * n;
  for (const [thing, n] of a) if (thing !== "") both += (thing.length + 1) * Math.min(n, b.get(thing) ?? 0);
  return all === 0 ? 1 : (2 * both) / all;
}
const counted = (things: Iterable<string>): Map<string, number> => {
  const times = new Map<string, number>();
  for (const x of things) times.set(x, (times.get(x) ?? 0) + 1);
  return times;
};
/** Signs from Thai on, some of which are words by themselves, and all others of which are not split in two by a space alone. */
const LATER = /[\u0e00-\u1fff\u2e80-\uffff]/u;
const wordsIn = (line: string): string[] => (LATER.test(line) ? wordsOf(line).flatMap((w) => (w.kind === "space" ? [] : [w.key])) : line.split(/[^\S\u00a0\u202f\u2007]+/u).filter((w) => w !== ""));
/** Each two words that follow one another: any two texts have words in common, and hardly these. */
function* pairsIn(lines: readonly string[]): Generator<string> {
  for (const line of lines) {
    let last = "";
    for (const word of wordsIn(line)) {
      yield `${last} ${word}`;
      last = word;
    }
  }
}
/** Whether the one can have been made of the other: enough of its lines stand there, or, where something was changed in each line, of its words. */
/** So much more at most was done to a version for which the words of the file can still speak. */
const NEAR = 2;
const isKin = (a: Content, b: Content): boolean => shared(a.times, b.times) >= SHARED || shared(counted(pairsIn(a.lines)), counted(pairsIn(b.lines))) >= SHARED;

/** What stands in `a` and not in `b`, each as often as it does there more. */
function without(a: readonly string[], b: readonly string[]): string[] {
  const left = counted(b);
  return a.filter((x) => {
    const n = left.get(x) ?? 0;
    left.set(x, n - 1);
    return n <= 0;
  });
}

/** How much was done. Where that is as much for two versions, the words count that were in neither, and then the lines and words struck. */
interface Done {
  readonly acts: number;
  readonly typed: number;
  readonly struck: number;
}
/** A word that stands in more lines than so many, or in more than a quarter of all, tells none of them from the others. */
const MANY = 12;
function* commonIn(lines: readonly string[]): Steps<ReadonlySet<string>> {
  const times = new Map<string, number>();
  for (const [k, line] of lines.entries()) {
    if (k % STEP === 0) yield;
    for (const word of new Set(wordsIn(line))) times.set(word, (times.get(word) ?? 0) + 1);
  }
  const many = Math.min(MANY, Math.max(2, lines.length / 4));
  return new Set([...times].flatMap(([word, n]) => (n > many ? [word] : [])));
}
/**
 * What was done where the lines `gone` stood and `come` stand. One that has half of its words in common with one there,
 * but for the `common` ones, was changed. What was typed counts by the word, since nobody types by chance what another
 * version has; what was struck counts once, however much it is.
 */
function doneTo(gone: readonly string[], come: readonly string[], common: ReadonlySet<string>): Done {
  const now = come.map(wordsIn);
  const own = (words: readonly string[]): string[] => words.filter((w) => !common.has(w));
  const telling = now.map(own);
  const holds = new Map<string, number[]>();
  telling.forEach((words, k) => {
    for (const w of new Set(words)) {
      const lines = holds.get(w);
      if (lines === undefined) holds.set(w, [k]);
      else lines.push(k);
    }
  });
  const fresh = new Set(now.keys());
  const left: string[][] = [];
  let [acts, struck] = [0, 0];
  for (const line of gone) {
    const words = wordsIn(line);
    const its = own(words);
    const both = new Map<number, number>();
    for (const w of new Set(its)) for (const k of holds.get(w) ?? []) if (fresh.has(k)) both.set(k, (both.get(k) ?? 0) + 1);
    let [k, most] = [-1, 0];
    for (const [other, n] of both) if (n > most) [k, most] = [other, n];
    const there = telling[k] ?? [];
    if (k >= 0 && 4 * (its.length - without(its, there).length) >= its.length + there.length) {
      const lost = without(words, now[k] ?? []).length;
      acts += Math.max(1, without(now[k] ?? [], words).length + (lost > 0 ? 1 : 0));
      struck += lost;
      fresh.delete(k);
    } else {
      left.push(its);
      struck += 1 + words.length;
    }
  }
  for (const k of fresh) acts += 1 + (now[k]?.length ?? 0);
  const typed = without([...fresh].flatMap((k) => telling[k] ?? []), left.flat()).length;
  return { acts: acts + (left.length > 0 ? 1 : 0), typed, struck };
}

/**
 * What was done to make `b` of `a`. Lines that stand once in both and in the same order stayed, and what is between two of
 * them is held against what is between them in the other; lines that stand in another place, one behind the other as
 * before, were moved at once.
 */
function* done(a: Content, b: Content, common: ReadonlySet<string>): Steps<Done> {
  const at = new Map(b.lines.flatMap((line, k) => (b.times.get(line) === 1 && a.times.get(line) === 1 ? [[line, k] as const] : [])));
  yield;
  const stayed = increasing(a.lines.flatMap((line, k) => (at.has(line) ? [[k, at.get(line) ?? 0] as const] : [])));
  yield;
  const between: { readonly gone: string[]; readonly come: string[] }[] = [];
  let [i, k, acts, typed, struck] = [0, 0, 0, 0, 0];
  for (const [x, y] of [...stayed, [a.lines.length, b.lines.length] as const]) {
    let from = 0;
    while (i + from < x && k + from < y && a.lines[i + from] === b.lines[k + from]) from++;
    if (i + from < x || k + from < y) {
      const [was, now] = [a.lines.slice(i + from, x), b.lines.slice(k + from, y)];
      const [gone, come] = [without(was, now), without(now, was)];
      if (gone.length + come.length > 0) between.push({ gone, come });
      // What stands in both, in another order.
      const [left, right] = [without(was, gone), without(now, come)];
      if (left.some((line, n) => line !== right[n])) acts++;
    }
    [i, k] = [x + 1, y + 1];
  }
  const [gone, come] = [between.flatMap((g) => g.gone), between.flatMap((g) => g.come)];
  const moved = counted(without(gone, without(gone, come)));
  const taken = (lines: readonly string[], of: Map<string, number>): string[] =>
    lines.filter((line) => {
      const n = of.get(line) ?? 0;
      of.set(line, n - 1);
      return n > 0;
    });
  const [here, there] = [taken(gone, new Map(moved)), taken(come, new Map(moved))];
  const beside = new Set(here.map((line, n) => `${here[n - 1] ?? ""}\n${line}`));
  acts += there.filter((line, n) => n === 0 || !beside.has(`${there[n - 1] ?? ""}\n${line}`)).length;
  const [went, came] = [counted(without(gone, here)), counted(without(come, there))];
  for (const g of between) {
    yield;
    const one = doneTo(taken(g.gone, went), taken(g.come, came), common);
    acts += one.acts;
    typed += one.typed;
    struck += one.struck;
  }
  return { acts, typed, struck };
}

/** How many pieces the two have written otherwise; Infinity where that is over half of them, since a program that writes a file its own way tells nothing by it. */
function writtenApart(a: Content, b: Content): number {
  const [was, now] = [a.pieces.map((p) => p.look), b.pieces.map((p) => p.look)];
  const out = Math.max(without(was, now).length, without(now, was).length);
  return 4 * out > was.length + now.length ? Number.POSITIVE_INFINITY : out;
}

/** Each two words that stand beside one another in a line, its two ends too. */
function besideIn(line: string): string[] {
  const words = line === "" ? [] : wordsIn(line);
  return words.length === 0 ? [] : ["", ...words].map((w, k) => `${w}\u0000${words[k] ?? ""}`);
}
/** Each two lines that follow one another; of some that are the same, as empty ones, how many stand together tells too. */
function following(lines: readonly string[]): Map<string, number> {
  const runs: string[] = [];
  let first = 0;
  lines.forEach((line, k) => {
    if (line === lines[k + 1]) return;
    runs.push(k === first ? line : `${line}\u0000${String(k + 1 - first)}`);
    first = k + 1;
  });
  return counted(["", ...runs].map((run, k) => `${run}\n${runs[k] ?? ""}`));
}
/** How often what the file has is in the one version and not in the other. */
function onlyIn(its: ReadonlyMap<string, number>, one: ReadonlyMap<string, number>, other: ReadonlyMap<string, number>): number {
  let out = 0;
  for (const [thing, n] of its) out += Math.max(0, Math.min(n, one.get(thing) ?? 0) - Math.min(n, other.get(thing) ?? 0));
  return out;
}

/** A version that the file can have been made of. */
interface Version {
  readonly index: number;
  readonly content: Content;
  readonly done: Done;
}
/** Tells for a line of the file which line of a version it is, or was: the one that has most of its neighbouring words, else most of its words. */
function* placedIn({ lines, times }: Content, its: Content, common: ReadonlySet<string>): Steps<(line: string) => string> {
  const left = without(lines, its.lines).filter((line) => line !== "");
  /** Its neighbouring words, but for two small ones that any line has. */
  const telling = (line: string): string[] => besideIn(line).slice(1, -1).filter((two) => two.split("\u0000").some((w) => !common.has(w)));
  const holds = new Map<string, number[]>();
  const add = (key: string, k: number): void => void (holds.get(key)?.push(k) ?? holds.set(key, [k]));
  for (const [k, line] of left.entries()) {
    if (k % STEP === 0) yield;
    for (const two of new Set(telling(line))) add(two, k);
    for (const word of new Set(wordsIn(line))) if (!common.has(word)) add(word, k);
  }
  const nearest = (keys: readonly string[]): string | undefined => {
    const both = new Map<number, number>();
    for (const key of new Set(keys)) for (const k of holds.get(key) ?? []) both.set(k, (both.get(k) ?? 0) + 1);
    return left[[...both].reduce(([k, most], [other, n]) => (n > most ? [other, n] : [k, most]), [-1, 0])[0] as number];
  };
  return (line) => ((times.get(line) ?? 0) >= (its.times.get(line) ?? 0) ? line : (nearest(telling(line)) ?? nearest(wordsIn(line)) ?? ""));
}

/**
 * Which of two versions the file speaks for, by what it has at a place and only one of them has there: nobody types by
 * chance the word that another version has at that place, or takes out just what it has not. Below 0 for `a`, above 0 for
 * `b`, and 0 where that tells nothing and the one is no more than a word farther from the file than the other.
 */
function* between(a: Version, b: Version, its: Content, common: ReadonlySet<string>): Steps<number> {
  const [inA, inB] = [yield* placedIn(a.content, its, common), yield* placedIn(b.content, its, common)];
  let [forA, forB] = [0, 0];
  for (const [line, n] of its.times) {
    if (line === "" || ((a.content.times.get(line) ?? 0) >= n && (b.content.times.get(line) ?? 0) >= n)) continue;
    const [own, one, other] = [line, inA(line), inB(line)].map((x) => counted(besideIn(x))) as [Map<string, number>, Map<string, number>, Map<string, number>];
    forA += onlyIn(own, one, other);
    forB += onlyIn(own, other, one);
  }
  yield;
  const [own, one, other] = [its, a.content, b.content].map((x) => following(x.lines)) as [Map<string, number>, Map<string, number>, Map<string, number>];
  forA += onlyIn(own, one, other);
  forB += onlyIn(own, other, one);
  if (forA > 0 !== forB > 0) return forA > 0 ? -1 : 1;
  const [more, struck] = [a.done.acts - b.done.acts, a.done.struck - b.done.struck];
  return Math.abs(more) <= 1 && Math.abs(struck) <= 1 ? 0 : byDone(a, b);
}
/** The one that less was done to first. */
const byDone = ({ done: a }: Version, { done: b }: Version): number => a.acts - b.acts || a.typed - b.typed || a.struck - b.struck;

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
  const common = yield* commonIn(its.lines);
  let near: Version[] = [];
  let least = Number.POSITIVE_INFINITY;
  for (const [index, e] of earlier.entries()) {
    const content = yield* contentOf(e, made);
    if (content === null || content.kind !== its.kind || !isKin(content, its)) continue;
    const one = { index, content, done: yield* done(content, its, common) };
    least = Math.min(least, one.done.acts);
    // Of what nothing was done to, no other version is.
    near = [...near, one].filter((x) => x.done.acts <= (least === 0 ? 0 : least + NEAR));
  }
  near.sort(byDone);
  let [best] = near;
  if (best === undefined) return originAmong(format, []);
  if (least > 0) for (const x of near) if (x !== best && (yield* between(best, x, its, common)) > 0) best = x;
  const alike: Version[] = [];
  for (const x of near) if (x === best || (least === 0 ? byDone(x, best) === 0 : (yield* between(best, x, its, common)) === 0)) alike.push(x);
  alike.sort((a, b) => a.index - b.index);
  // What says the same in several is told apart by how it is written.
  const text = alike[0]?.content.lines.join("\n");
  if (alike.length < 2 || alike.some((x) => x.content.lines.join("\n") !== text)) return originAmong(format, alike.map((x) => x.index));
  const written = alike.map(({ index, content }) => ({ index, apart: writtenApart(content, its) }));
  const fewest = Math.min(...written.map((x) => x.apart));
  return originAmong(format, written.filter((x) => x.apart === fewest).map((x) => x.index));
}

/** Which of `earlier` the file `theirs` was made from. */
export const originOf = (theirs: Uint8Array, earlier: readonly Uint8Array[]): Promise<Origin | Refused> => inTurns(steps(theirs, earlier));
