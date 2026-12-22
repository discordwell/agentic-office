// The documents a new one was made from: the one of its kind most of whose content it still holds, or that it is a
// part of, most of its own standing there; and, where it was joined from several, each other one that the rest of it
// holds nearly whole. A text is known by each three words in a row, since two letters share most of their single words;
// a workbook by its texts, its numbers and its formulas.
import { statSync } from "node:fs";
import { pdfLetters } from "@agentic-office/service/ao/check";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import { limitOf } from "../limit.ts";
import { aoPorts, type Ports } from "../ports.ts";
import { bytesOf, kindOf } from "./kinds.ts";

/** What a document holds, each thing with how often. */
type Held = ReadonlyMap<string, number>;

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

function inPackage(bytes: Uint8Array, book: boolean): string[] {
  const read = openPackage(bytes, DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]);
  if (!read.ok) return [];
  const texts = packageParts(read.doc).flatMap((p) => {
    const xml = TEXTS.test(p.name) ? partXml(read.doc, p.name) : undefined;
    return xml?.ok === true ? [xml.xml.text] : [];
  });
  if (book) return texts.flatMap((x) => [...x.matchAll(IN_BOOK)].map((m) => m[1] ?? m[2] ?? ""));
  return inThrees(texts.flatMap((x) => [...x.matchAll(IN_TEXT)].map((m) => m[1] ?? "")).join("\n"));
}

/** How long a reader takes on documents that a new one may have been made from, in ms: a folder may hold a hundred, and a person waits. */
const READING_MS = 8000;

/** Reads what documents hold, each once, with one engine for all of them. */
export class Reader {
  readonly #env: NodeJS.ProcessEnv;
  readonly #until: number;
  readonly #read = new Map<string, Promise<Held>>();
  #ports: Ports | null = null;

  constructor(env: NodeJS.ProcessEnv, ms: number = READING_MS) {
    this.#env = env;
    this.#until = performance.now() + ms;
  }

  held(file: string): Promise<Held> {
    const read = this.#read.get(file) ?? this.#heldIn(file);
    this.#read.set(file, read);
    return read;
  }

  /** The same while there is time; null for one that was not read by then. */
  heldInTime(file: string): Promise<Held | null> {
    return this.#read.has(file) || performance.now() < this.#until ? this.held(file) : Promise.resolve(null);
  }

  async close(): Promise<void> {
    await this.#ports?.close();
  }

  async #heldIn(file: string): Promise<Held> {
    const kind = kindOf(file);
    if (kind !== "pdf") return counted(inPackage(bytesOf(file), kind === "workbook"));
    this.#ports ??= aoPorts(this.#env, null, limitOf(this.#env));
    return counted(inThrees(await pdfLetters(bytesOf(file), this.#ports.of("pdf").pdfium)));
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

/** Whether `file` holds so much that `old`, the same document as it was, did not that another may have been put into it. */
export async function holdsMore(file: string, old: string, reader: Reader): Promise<boolean> {
  const more = without(await reader.held(file), await reader.held(old));
  return sizeOf(more) >= ENOUGH;
}

/** Those of `olds`, documents of its kind, that `file` was made from, the one that makes most of it first: a pack before
 *  the papers in it, where they stand beside it. Those of a size like its own are read first, and none past the reader's time. */
export async function madeFrom(file: string, olds: readonly string[], reader: Reader): Promise<readonly string[]> {
  if (olds.length === 0) return [];
  let now = await reader.held(file);
  let left: { readonly old: string; readonly held: Held }[] = [];
  for (const old of olds.toSorted((a, b) => apart(a, file) - apart(b, file))) {
    const held = await reader.heldInTime(old);
    if (held !== null) left.push({ old, held });
  }
  const from: string[] = [];
  const least = kindOf(file) === "workbook" ? Infinity : Math.max(PART_MUCH, PART * sizeOf(now));
  const isFrom = (o: ReturnType<typeof sharedIn>): boolean => (from.length === 0 ? o.share >= MOST || o.much >= least : o.share >= WHOLE);
  for (;;) {
    const [best] = left.map((o) => ({ ...o, ...sharedIn(o.held, now) })).filter(isFrom).toSorted((a, b) => b.much - a.much);
    if (best === undefined) return from;
    from.push(best.old);
    left = left.filter((o) => o.old !== best.old);
    now = without(now, best.held);
  }
}
