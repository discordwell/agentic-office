// The words on a PDF's pages that some readers leave blank or draw as other letters, said beside the pages' drawings,
// which show them as they should be, and by the save that wrote them.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import type { SecondReader } from "@agentic-office/contracts";
import { missedSeen, pageFile, unshownFix, unshownSeen } from "@agentic-office/service/ao/pdf";
import { openObjects } from "@agentic-office/service/core/pdf/objects";
import { pageTree } from "@agentic-office/service/core/pdf/read";
import { lettersIn, unshownIn } from "@agentic-office/service/core/pdf/words";
import type { SecondLook } from "@agentic-office/service/session/pdf";
import type { Paths } from "@agentic-office/host/state";
import type { StillFault } from "@agentic-office/service/ao/found";

interface Named {
  readonly page: number;
  readonly line: string;
}

/** A page's file in the folder, by the page and how many the file has; null where the way to mend it goes through none. */
type FileOf = (page: number, of: number) => string | null;

/** The words of each font of each page of `pages`, from 1, that are such, and how many pages the file has. */
async function namedOn(p: Paths, pages: readonly number[], fileOf: FileOf): Promise<{ readonly named: Named[]; readonly of: number }> {
  const read = await openObjects(new Uint8Array(readFileSync(p.file)));
  if (!read.ok) return { named: [], of: 0 };
  const [tree, find] = [pageTree(read.doc), unshownIn(read.doc)];
  const named = pages.flatMap((page) => {
    const node = tree[page - 1];
    const found = node === undefined ? [] : find(node);
    return found.map((u) => ({ page, line: `Page ${page}: ${unshownSeen(u)}. ${unshownFix(fileOf(page, tree.length))}.` }));
  });
  return { named, of: tree.length };
}

/** A line for each font of each page of `pages`, from 1, with such words, as an open says it, which lays out the folder;
 *  none for a file that has none. */
export const unshownLines = async (p: Paths, pages: readonly number[]): Promise<string[]> =>
  (await namedOn(p, pages, pageFile)).named.map((n) => n.line);

const LOOK_MS = 5_000;

/** Those lines, and one for each page that has none and letters the second reader leaves blank, in the pages' order. */
export async function blankInAny(p: Paths, pages: readonly number[], second: SecondReader | null): Promise<string[]> {
  const laidOut: FileOf = (page, of) => (existsSync(join(p.folder, pageFile(page, of))) ? pageFile(page, of) : null);
  const { named, of } = await namedOn(p, pages, laidOut);
  const rest = pages.filter((n) => named.every((x) => x.page !== n));
  if (rest.length === 0) return named.map((n) => n.line);
  const read = (await second?.letters(new Uint8Array(readFileSync(p.file)), rest.map((n) => n - 1), LOOK_MS).catch(() => [])) ?? [];
  const blank = read.flatMap((r, k): Named[] => {
    const [page, letters] = [rest[k] ?? 0, lettersIn(r.blank)];
    if (letters === "") return [];
    return [{ page, line: `Page ${page}: ${missedSeen({ blank: letters, other: "" }, false)}. ${unshownFix(laidOut(page, of))}.` }];
  });
  return [...named, ...blank].sort((a, b) => a.page - b.page).map((n) => n.line);
}

const KIND = "unshown";

/** What a save says of the pages whose words it changed, and the faults it left on them. */
export interface WordsShown {
  readonly pages: readonly number[];
  readonly lines: readonly string[];
  readonly faults: readonly StillFault[];
}

/** `pages`: those a save changed words of, from 1, which it read from the folder; `second`: what the second reader made of
 *  them. */
export async function wordsShown(p: Paths, pages: readonly number[], second: SecondLook): Promise<WordsShown> {
  const { named, of } = await namedOn(p, pages, pageFile);
  const lines = named.map((n) => n.line);
  if (second.k === "unread")
    return { pages, lines: [...lines, `The new words were not read back with a second reader: ${second.why}. How they show in Firefox or Preview is not known.`], faults: [] };
  const faults = second.missed.map((m): StillFault => {
    const [page, seen] = [m.index + 1, missedSeen(m, true)];
    const fix = unshownFix(pageFile(page, of));
    const line = named.find((n) => n.page === page)?.line ?? `Page ${page}: ${seen}. ${fix}.`;
    return {
      ...{ key: `${KIND} ${page}`, at: `page ${page}`, seen, fix, rank: 1, named: true, line },
      watch: { kind: KIND, sheet: "", cells: [String(page)], found: m.blank + m.other },
    };
  });
  return { pages, lines: [...new Set([...lines, ...faults.flatMap((f) => f.line ?? [])])], faults };
}

/** The faults of this kind that stand after a save: its own, and those `stood` lists on the pages it left alone. */
export function unshownLeft(now: WordsShown | null, stood: readonly StillFault[], pagesMoved: boolean): StillFault[] {
  const left = stood.filter((f) => !pagesMoved && f.watch?.kind === KIND && now?.pages.includes(Number(f.watch.cells[0])) !== true);
  return [...left, ...(now?.faults ?? [])];
}
