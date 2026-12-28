// The documents that were there when a session's request came, by the copies the plugin keeps of them, and the plain
// files beside them: what a change has in common with one of them was given, and is no fault of the change.
import { readFileSync } from "node:fs";
import { figuresIn, worthOf } from "@agentic-office/service/ao";
import { pdfLetters, type Finding } from "@agentic-office/service/ao/check";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import type { Limit } from "../limit.ts";
import { aoPorts } from "../ports.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import { givenHere, givenLike, notesHere } from "./copy-of.ts";
import { bytesOf, kindOf } from "./kinds.ts";

const booksOf = (bytes: Uint8Array): WorkbookModel[] => {
  const read = modelOf(bytes);
  return typeof read === "string" ? [] : [read.model];
};

export const givenBooks = (env: NodeJS.ProcessEnv): WorkbookModel[] => givenLike("workbook", env).flatMap((copy) => booksOf(bytesOf(copy)));

/** The figures of a text's lines, and of each word and each cell of a line by itself, as columns stand side by side. */
function numbersIn(text: string, cellsOf: (line: string) => readonly string[] = (line) => line.split(/[\s|]+/u)): number[] {
  return text.split(/[\r\n]+/u).flatMap((line) => [line, ...cellsOf(line)].flatMap((t) => figuresIn(t).map((f) => worthOf(f).n)));
}
const cellsIn = (line: string): readonly string[] =>
  (/[;\t]/u.test(line) ? line.split(/[;\t]/u) : (line.match(/"[^"]*"|[^,]+/gu) ?? [])).map((c) => c.replaceAll('"', ""));

const WORDS = /^\/?(?:word\/(?:document|footnotes|endnotes|header\d*|footer\d*)|ppt\/(?:slides\/slide|notesSlides\/notesSlide)\d+)\.xml$/u;
/** The words of a Word file or a deck, a paragraph a line. */
function wordsOf(bytes: Uint8Array): string {
  const read = openPackage(bytes, DEFAULT_LIMITS, ["wordprocessing", "presentation"]);
  if (!read.ok) return "";
  const texts = packageParts(read.doc).flatMap((p) => {
    const xml = WORDS.test(p.name) ? partXml(read.doc, p.name) : undefined;
    return xml?.ok === true ? [xml.xml.text] : [];
  });
  return texts.map((t) => t.replace(/<\/\w+:p>|<\w+:(?:tab|br)\b[^>]*>/gu, "\n").replace(/<[^>]*>/gu, "")).join("\n");
}

const numbersOfBook = (m: WorkbookModel): number[] =>
  m.sheets.flatMap((s) =>
    s.cells.rowNumbers().flatMap((r) =>
      s.cells.row(r).flatMap((c) => {
        if (c.input.kind === "number") return [Math.abs(c.input.n)];
        if (c.cached?.kind === "number") return [Math.abs(c.cached.n)];
        return c.cached?.kind === "text" ? numbersIn(c.cached.s) : [];
      }),
    ),
  );

/** Every number of each file that was given, but of `olds`, one file after another. */
async function* givenNumbers(olds: readonly Uint8Array[], env: NodeJS.ProcessEnv, limit: Limit): AsyncGenerator<readonly number[]> {
  for (const note of notesHere(env)) yield numbersIn(readFileSync(note, "utf8"), /sv$/iu.test(note) ? cellsIn : undefined);
  const ports = aoPorts(env, null, limit);
  try {
    for (const [was, copy] of givenHere(env)) {
      const [bytes, kind] = [bytesOf(copy), kindOf(was)];
      if (olds.some((old) => Buffer.from(old).equals(bytes))) continue;
      if (kind === "workbook") yield booksOf(bytes).flatMap(numbersOfBook);
      else yield numbersIn(kind === "pdf" ? await pdfLetters(bytes, ports.of("pdf").pdfium) : wordsOf(bytes));
    }
  } finally {
    await ports.close();
  }
}

/** Whether each figure stands among the numbers, or one of them rounded as the figure is. */
const allIn = (figures: readonly string[], numbers: readonly number[]): boolean =>
  figures.every((text) => {
    const [f] = figuresIn(text);
    if (f === undefined) return false;
    const by = worthOf(f).n / Number(f.n) || 1;
    return numbers.some((x) => Number((x / by).toFixed(f.n.split(".")[1]?.length ?? 0)) === Number(f.n));
  });

/** Whether a request names a paper. A letter is also written on any: "Letter" is a paper beside a word for one, or with its capital beside another size. */
function namesPaper(asked: string, paper: string): boolean {
  const name = paper.toLowerCase();
  if (/^a\d$/u.test(name)) return new RegExp(`\\b${name}\\b`, "iu").test(asked);
  return [
    new RegExp(`\\bUS[- ]${name}\\b|\\b${name}[- ]?(?:paper|sized?|format)\\b`, "iu"),
    new RegExp(`\\b(?:[Pp]aper|[Ss]ize|[Ff]ormat|A\\d)\\b[^.]{0,20}\\b${paper}\\b|\\b${paper}\\b[^.]{0,20}\\bA\\d\\b`, "u"),
  ].some((r) => r.test(asked));
}

/** What a look that turned as a whole is said to have changed, each with the words by which a request asks for it. */
const LOOKS: readonly (readonly [turned: RegExp, asked: RegExp])[] = [
  [/^margins /u, /\bmargins?\b/iu],
  [/^text in /u, /\b(?:type|fonts?|typefaces?|print|lettering|letters|text size|\d+ ?-?(?:pt|points?))\b/iu],
  [/^line spacing /u, /\b(?:spacing|spaced)\b/iu],
];
/** What asks for a look to stay. */
const KEEPS = /\b(?:keep|keeps|same|leave|unchanged|match(?:es|ing)?|as (?:it|they) (?:is|are|was|were)|(?:don['’]?t|do not|without) chang\p{L}*)\b/iu;
/** Whether a request asks for each part of a look that turned as a whole: big type, wide margins. */
function asksFor(asked: string, turned: readonly string[]): boolean {
  const wishes = asked.split(/(?<=[.!?;])\s|\n/u).filter((t) => !KEEPS.test(t)).join("\n");
  return turned.every((t) => LOOKS.some(([is, words]) => is.test(t) && words.test(wishes)));
}

/** Whether a finding tells only what the request gave: typed numbers, 12% as 12 or as 0.12, another paper, or a look of its own. */
export function isGivenIn(asked: string, { typed = [], paper, turned }: Finding): boolean {
  if (paper !== undefined) return namesPaper(asked, paper);
  if (turned !== undefined) return asksFor(asked, turned);
  const numbers = typed.length === 0 ? [] : numbersIn(asked);
  return typed.length > 0 && typed.every((n) => numbers.some((x) => [x, x / 100].some((v) => Math.abs(v - Math.abs(n)) < 1e-9)));
}

/** How long the files that were given are read for the totals of one part, in ms. */
const READING_MS = 4000;

/**
 * What a check found, less each total that does not work out and whose figures all stand in one file that was given: who
 * gave them so meant them so. `olds`: what the file is held against, which is no such file.
 */
export async function lessGiven<T extends { readonly figures?: readonly string[] | undefined }>(found: readonly T[], olds: readonly Uint8Array[], env: NodeJS.ProcessEnv, limit: Limit): Promise<readonly T[]> {
  const totals = found.filter((f) => (f.figures ?? []).length > 0);
  if (totals.length === 0) return found;
  const given = new Set<T>();
  const until = performance.now() + Math.min(READING_MS, limit.left() / 2);
  for await (const numbers of givenNumbers(olds, env, limit)) {
    for (const f of totals) if (allIn(f.figures ?? [], numbers)) given.add(f);
    if (given.size === totals.length || performance.now() > until) break;
  }
  return found.filter((f) => !given.has(f));
}
