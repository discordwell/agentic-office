// The documents a new one was made from: the one of its kind most of whose content it still holds, and, where it was
// joined from several, each other one that the rest of it holds nearly whole. A text is known by each three words in a
// row, since two letters share most of their single words; a workbook by its texts, its numbers and its formulas.
import type { PdfRead } from "@agentic-office/service/ao/check";
import { pdfRead } from "@agentic-office/service/ao/check";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import { limitOf } from "../limit.ts";
import { aoPorts } from "../ports.ts";
import { bytesOf, kindOf } from "./kinds.ts";

/** What a document holds, each thing with how often. */
type Held = ReadonlyMap<string, number>;

/** The share of the old document's content that a document made from it still holds. */
const MOST = 0.5;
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

async function inPdf(bytes: Uint8Array, env: NodeJS.ProcessEnv): Promise<string[]> {
  const ports = aoPorts(env, null, limitOf(env));
  try {
    const read = await pdfRead(bytes, ports.of("pdf").pdfium);
    return typeof read === "string" ? [] : inThrees(textOf(read));
  } finally {
    await ports.close();
  }
}
const textOf = ({ model }: PdfRead): string => model.pages.flatMap((p) => p.lines.map((l) => l.text)).join("\n");

async function heldIn(file: string, env: NodeJS.ProcessEnv): Promise<Held> {
  const kind = kindOf(file);
  return counted(kind === "pdf" ? await inPdf(bytesOf(file), env) : inPackage(bytesOf(file), kind === "workbook"));
}

/** How much of `old` stands in `now`, and which share of it that is. */
function sharedIn(old: Held, now: Held): { readonly much: number; readonly share: number } {
  let [all, both] = [0, 0];
  for (const [t, n] of old) {
    all += n;
    both += Math.min(n, now.get(t) ?? 0);
  }
  return { much: both, share: all < ENOUGH ? 0 : both / all };
}

const without = (now: Held, old: Held): Held => new Map([...now].map(([t, n]) => [t, Math.max(0, n - (old.get(t) ?? 0))]));

/** Those of `olds`, documents of its kind, that `file` was made from, the one that makes most of it first: a pack before
 *  the papers in it, where they stand beside it. */
export async function madeFrom(file: string, olds: readonly string[], env: NodeJS.ProcessEnv): Promise<readonly string[]> {
  if (olds.length === 0) return [];
  let now = await heldIn(file, env);
  let left: { readonly old: string; readonly held: Held }[] = [];
  for (const old of olds) left.push({ old, held: await heldIn(old, env) });
  const from: string[] = [];
  for (;;) {
    const least = from.length === 0 ? MOST : WHOLE;
    const [best] = left.map((o) => ({ ...o, ...sharedIn(o.held, now) })).filter((o) => o.share >= least).toSorted((a, b) => b.much - a.much);
    if (best === undefined) return from;
    from.push(best.old);
    left = left.filter((o) => o.old !== best.old);
    now = without(now, best.held);
  }
}
