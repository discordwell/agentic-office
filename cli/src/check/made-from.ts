// The document a new one was made from: the one of its kind most of whose content it still holds. A text is known by
// each three words in a row, since two letters share most of their single words; a workbook by its texts, its numbers
// and its formulas.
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

function shareOf(old: Held, now: Held): number {
  let [all, both] = [0, 0];
  for (const [t, n] of old) {
    all += n;
    both += Math.min(n, now.get(t) ?? 0);
  }
  return all < ENOUGH ? 0 : both / all;
}

/** The one of `olds`, documents of its kind, that `file` was made from; null where it holds most of none. */
export async function madeFrom(file: string, olds: readonly string[], env: NodeJS.ProcessEnv): Promise<string | null> {
  if (olds.length === 0) return null;
  const now = await heldIn(file, env);
  let best: { readonly old: string; readonly share: number } | null = null;
  for (const old of olds) {
    const share = shareOf(await heldIn(old, env), now);
    if (share >= MOST && share > (best?.share ?? 0)) best = { old, share };
  }
  return best?.old ?? null;
}
