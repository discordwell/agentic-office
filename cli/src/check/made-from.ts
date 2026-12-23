// The documents a new one was made from: the one of its kind most of whose content it still holds, or that it is a
// part of, most of its own standing there; and, where it was joined from several, each other one that the rest of it
// holds nearly whole. A text is known by each three words in a row, since two letters share most of their single words;
// a workbook by its texts, its numbers and its formulas; and a deck whose words are all others, as a translation's are,
// by where the pieces of its slides stand. A Word file that records changes was made from the one it holds without them,
// and not from one that has them made, as a draft of the other side's may.
import { statSync } from "node:fs";
import { pdfLetters } from "@agentic-office/service/ao/check";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import { limitOf } from "../limit.ts";
import { aoPorts, type Ports } from "../ports.ts";
import { keepsSheetOf } from "./kept-sheet.ts";
import { bytesOf, kindOf } from "./kinds.ts";
import type { FileKind } from "./parts.ts";

/** Things a document holds, each with how often. */
type Held = ReadonlyMap<string, number>;
/** What a document is known by: its words, or a workbook's texts and figures, and the places of the pieces on a deck's slides. */
interface Content {
  readonly words: Held;
  readonly places: Held;
  /** Of a Word file that records changes. */
  readonly recorded: Recorded | null;
}
/** The words of a file that records changes, with none of them made, and with what they take out and put in both. */
interface Recorded {
  readonly before: Held;
  readonly both: Held;
}

/** The share of the old document's content that a document made from it still holds. */
const MOST = 0.5;
/** The share of a new document's own content that stands in one it is a part of, and how much that is at least. A workbook
 *  is known by no such part: the same small numbers stand in many. */
const PART = 0.7;
const PART_MUCH = 40;
/** And the share of each further one, of what the others leave: the same letter with another date is no second source. */
const WHOLE = 0.8;
/** A document that holds less than this is known again by nothing. */
const ENOUGH = 8;
/** The share of an old deck's places, and how many it has at least, that a deck made from it in other words still has. */
const PLACED = 0.7;
const PLACES = 10;

const counted = (things: readonly string[]): Held => {
  const held = new Map<string, number>();
  for (const t of things) held.set(t, (held.get(t) ?? 0) + 1);
  return held;
};

const WORD = /[぀-鿿가-힣]|[\p{L}\p{M}]+|\d[\d.,]*/gu;
function inThrees(text: string): string[] {
  const words = text.match(WORD) ?? [];
  return words.slice(2).map((w, i) => `${words[i] ?? ""} ${words[i + 1] ?? ""} ${w}`);
}

const TEXTS = /^\/?(?:word\/document|ppt\/slides\/slide\d+|xl\/sharedStrings|xl\/worksheets\/sheet\d+)\.xml$/u;
/** A cell's own number or formula, and a shared or an inline text. */
const IN_BOOK = /<(?:\w+:)?(?:t|f)(?:\s[^>]*)?>([^<]+)<|<(?:\w+:)?c (?![^>]*\bt="s")[^>]*><(?:\w+:)?v>([^<]+)</gu;
const IN_TEXT = /<(?:\w+:)?t(?:\s[^>]*)?>([^<]*)</gu;
/** The same with the words that a recorded change takes out, and what one puts in. */
const IN_BOTH = /<w:(?:t|delText)(?:\s[^>]*)?>([^<]*)</gu;
const PUT_IN = /<w:(ins|moveTo)\s[^>]*[^/]>.*?<\/w:\1>/gsu;
const RECORDS = /<w:(?:ins|del|moveFrom|moveTo)\s/u;
const PLACE = /<a:off [^>]*>\s*<a:ext [^>]*>/gu;

function inPackage(bytes: Uint8Array, kind: FileKind): Content {
  const read = openPackage(bytes, DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]);
  if (!read.ok) return { words: new Map(), places: new Map(), recorded: null };
  const texts = packageParts(read.doc).flatMap((p) => {
    const xml = TEXTS.test(p.name) ? partXml(read.doc, p.name) : undefined;
    return xml?.ok === true ? [xml.xml.text] : [];
  });
  const threes = (xmls: readonly string[], of: RegExp): Held => counted(inThrees(xmls.flatMap((x) => [...x.matchAll(of)].map((m) => m[1] ?? "")).join("\n")));
  const words = kind === "workbook" ? counted(texts.flatMap((x) => [...x.matchAll(IN_BOOK)].map((m) => m[1] ?? m[2] ?? ""))) : threes(texts, IN_TEXT);
  const recorded = kind === "docx" && texts.some((x) => RECORDS.test(x)) ? { before: threes(texts.map((x) => x.replace(PUT_IN, "")), IN_BOTH), both: threes(texts, IN_BOTH) } : null;
  return { words, places: counted(kind === "pptx" ? texts.flatMap((x) => x.match(PLACE) ?? []) : []), recorded };
}

/** How long a reader takes on documents that a new one may have been made from, in ms: a folder may hold a hundred, and a person waits. */
const READING_MS = 8000;

/** Reads what documents hold, each once, with one engine for all of them. */
export class Reader {
  readonly #env: NodeJS.ProcessEnv;
  readonly #until: number;
  readonly #read = new Map<string, Promise<Content>>();
  #ports: Ports | null = null;

  constructor(env: NodeJS.ProcessEnv, ms: number = READING_MS) {
    this.#env = env;
    this.#until = performance.now() + ms;
  }

  held(file: string): Promise<Content> {
    const read = this.#read.get(file) ?? this.#heldIn(file);
    this.#read.set(file, read);
    return read;
  }

  /** The same while there is time; null for one that was not read by then. */
  heldInTime(file: string): Promise<Content | null> {
    return this.#read.has(file) || performance.now() < this.#until ? this.held(file) : Promise.resolve(null);
  }

  async close(): Promise<void> {
    await this.#ports?.close();
  }

  async #heldIn(file: string): Promise<Content> {
    const kind = kindOf(file);
    if (kind !== "pdf") return inPackage(bytesOf(file), kind ?? "docx");
    this.#ports ??= aoPorts(this.#env, null, limitOf(this.#env));
    return { words: counted(inThrees(await pdfLetters(bytesOf(file), this.#ports.of("pdf").pdfium))), places: new Map(), recorded: null };
  }
}

const sizeOf = (held: Held): number => [...held.values()].reduce((sum, n) => sum + n, 0);

/** How much of `old` stands in `now`, and which share of it that is. */
function sharedIn(old: Held, now: Held): { readonly much: number; readonly share: number } {
  const all = sizeOf(old);
  const both = [...old].reduce((sum, [t, n]) => sum + Math.min(n, now.get(t) ?? 0), 0);
  return { much: both, share: all < ENOUGH ? 0 : both / all };
}

/** How far two files are apart in size: a document made from another is near it more often than not. */
const apart = (a: string, b: string): number => Math.abs(Math.log(statSync(a).size / statSync(b).size));

const without = (now: Held, old: Held): Held => new Map([...now].map(([t, n]) => [t, Math.max(0, n - (old.get(t) ?? 0))]));

/** The share of `old` that must stand in a file that is the same document, worked on. */
const NEARLY = 0.8;
/** Whether `file` holds nearly all that `old` does. */
export const holdsNearly = async (file: string, old: string, reader: Reader): Promise<boolean> => sharedIn((await reader.held(old)).words, (await reader.held(file)).words).share >= NEARLY;

/** Whether two Word files record changes of one text. */
export async function sameDraft(a: string, b: string, reader: Reader): Promise<boolean> {
  const [one, other] = [(await reader.held(a)).recorded, (await reader.held(b)).recorded];
  return one !== null && other !== null && sharedIn(one.before, other.before).share >= NEARLY && sharedIn(other.before, one.before).share >= NEARLY;
}

/** Whether a PDF is of a Word file or a deck as it was, `old`, and not as it is, `now`: it says what stood there, and nothing of what stands there instead. */
export async function isOfOld(pdf: string, old: string, now: string, reader: Reader): Promise<boolean> {
  const [is, before, after] = [(await reader.held(pdf)).words, (await reader.held(old)).words, (await reader.held(now)).words];
  const [taken, brought] = [without(before, after), without(after, before)];
  const had = (some: Held): number => [...some].reduce((sum, [t, n]) => sum + (is.has(t) ? n : 0), 0);
  return sharedIn(before, is).share >= MOST && sizeOf(brought) > 0 && had(brought) === 0 && had(taken) >= sizeOf(taken) * MOST;
}

/** Whether `file` holds so much that `old`, the same document as it was, did not that another may have been put into it. */
export async function holdsMore(file: string, old: string, reader: Reader): Promise<boolean> {
  const more = without((await reader.held(file)).words, (await reader.held(old)).words);
  return sizeOf(more) >= ENOUGH;
}

interface Known extends Content {
  readonly old: string;
}
type Shared = ReturnType<typeof sharedIn>;
/** That of `olds` which most of stands in what `now` holds, where that is enough. */
const mostIn = (now: Held, olds: readonly Known[], of: "words" | "places", isEnough: (o: Shared) => boolean, share = (o: Known): Shared => sharedIn(o[of], now)): Known | undefined =>
  olds.map((o) => ({ o, ...share(o) })).filter(isEnough).toSorted((a, b) => b.much - a.much)[0]?.o;

/** How much of `old` a file that records changes holds: before they are made, or with the changes that `old` records already. */
const recordedIn = (old: Known, { before, both }: Recorded): Shared => (old.recorded === null ? sharedIn(old.words, before) : sharedIn(old.recorded.both, both));

/** Those whose words `now` holds. `least`: how much of one is enough for a document that is a part of it. */
function byWords({ words: now, recorded }: Content, olds: readonly Known[], least: number): string[] {
  const first = mostIn(now, olds, "words", (o) => o.share >= MOST || o.much >= least, recorded === null ? undefined : (o) => recordedIn(o, recorded));
  const from: string[] = [];
  for (let [next, held, left] = [first, now, olds]; next !== undefined; next = mostIn(held, left, "words", (o) => o.share >= WHOLE)) {
    const { old, words } = next;
    from.push(old);
    left = left.filter((o) => o.old !== old);
    held = without(held, words);
  }
  return from;
}

/** Those of `olds`, documents of its kind, that `file` was made from, the one that makes most of it first: a pack before
 *  the papers in it, where they stand beside it. Those of a size like its own are read first, and none past the reader's time. */
export async function madeFrom(file: string, olds: readonly string[], reader: Reader): Promise<readonly string[]> {
  if (olds.length === 0) return [];
  const content = await reader.held(file);
  const { words, places } = content;
  const known: Known[] = [];
  for (const old of olds.toSorted((a, b) => apart(a, file) - apart(b, file))) {
    const held = await reader.heldInTime(old);
    if (held !== null) known.push({ old, ...held });
  }
  const from = byWords(content, known, kindOf(file) === "workbook" ? Infinity : Math.max(PART_MUCH, PART * sizeOf(words)));
  const placed = from.length > 0 ? undefined : mostIn(places, known.filter((o) => sizeOf(o.places) >= PLACES), "places", (o) => o.share >= PLACED);
  if (placed !== undefined) return [placed.old];
  return kindOf(file) === "workbook" ? from.filter((old) => keepsSheetOf(bytesOf(old), bytesOf(file))) : from;
}
