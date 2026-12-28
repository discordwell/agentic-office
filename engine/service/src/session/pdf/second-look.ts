// A page's changed words read back with the second reader, which goes by a font's own list of letters where PDFium goes
// by their place in it: what one shows the other can leave blank.
import type { EngineDoc, SecondReader } from "@agentic-office/contracts";
import { isGenerated } from "../../core/pdf/read/index.ts";
import { missesNone, newlyMissed, type Missed, type TouchedPage, type TwoReads } from "../../core/pdf/words/index.ts";

const DEADLINE_MS = 10_000;

export type SecondLook =
  /** What it misses of each page, from 0, that it did not miss before the change; none for a change it shows whole. */
  | { readonly k: "read"; readonly missed: readonly (Missed & { readonly index: number })[] }
  | { readonly k: "unread"; readonly why: string };

interface Written {
  /** The file before the change, and PDFium's reading of it. */
  readonly before: { readonly bytes: Uint8Array; readonly engine: EngineDoc };
  readonly after: Uint8Array;
  readonly pages: readonly TouchedPage[];
}

async function missedIn({ before, after, pages }: Written, second: SecondReader): Promise<(Missed & { index: number })[]> {
  const read = async (bytes: Uint8Array, first: readonly string[]): Promise<TwoReads[]> => {
    const letters = await second.letters(bytes, pages.map((p) => p.index), DEADLINE_MS);
    return first.map((f, k) => ({ first: f, second: letters[k] ?? { text: "", blank: "" } }));
  };
  const now = await read(after, pages.map((p) => p.letters.map((l) => l.ch).join("")));
  if (now.every(missesNone)) return [];
  const first: string[] = [];
  for (const { index } of pages) {
    const chars = await before.engine.chars(index);
    first.push(chars.filter((c) => !isGenerated(c)).map((c) => c.ch).join(""));
  }
  const was = await read(before.bytes, first);
  return pages.flatMap(({ index }, k) => {
    const [a, b] = [was[k], now[k]];
    const missed = a === undefined || b === undefined ? null : newlyMissed(a, b);
    return missed === null ? [] : [{ index, ...missed }];
  });
}

/** The changed pages as the second reader shows them. One that does not answer costs nothing but the look. */
export async function secondLook(w: Written, second: SecondReader | null): Promise<SecondLook> {
  if (second === null) return { k: "unread", why: "no second reader is asked" };
  try {
    return { k: "read", missed: await missedIn(w, second) };
  } catch (e) {
    return { k: "unread", why: e instanceof Error ? e.message : String(e) };
  }
}
