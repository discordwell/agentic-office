// What ao look says of a Word file's pages as LibreOffice ends them. Every page is read, drawn or not, so a look of
// some pages names what is wrong on each: an agent that asks for the first two learns of a line left alone on the
// ninth. Each page's place in the folder, its words and what changed there stand on its own line in the answer.
import type { Paths } from "@agentic-office/host/state";
import type { FaceOff } from "@agentic-office/service/print";
import { blankLines } from "./blank-equations.ts";
import { offStopNotes } from "./footer-stops.ts";
import { movesPages } from "./laid-pages.ts";
import type { Limit } from "./limit.ts";
import { LIBRE } from "./page-drawer.ts";
import {
  bodyFeetOf,
  bodyLinesOf,
  bodyStepsOf,
  bodyTexts,
  changedPages,
  folderLines,
  wordPages,
  type PageText,
} from "./page-lines.ts";
import { firstNamed } from "./said-once.ts";
import { footLines, pushedFeet } from "./typed-foot.ts";
import { unshownOnPages } from "./unshown.ts";
import { lookBroken } from "./narrow-columns.ts";
import { lookWide, wideIn } from "./wide-tables.ts";
import { writtenTableNotes } from "./written-tables.ts";

/** What a drawn page's own line says: its folder lines, whether it changed since the last look, its first words. */
export interface PageFacts {
  readonly anchors: string;
  readonly changed: boolean;
  readonly unshown: string;
  readonly body: readonly string[];
}

export interface WordLooked {
  /** By the page's number. */
  readonly pages: ReadonlyMap<number, PageFacts>;
  /** What is wrong on the pages, a line each. */
  readonly notes: readonly string[];
}

/** `first`: the file as the session first read it; `whole`: every page of it is drawn. */
export async function wordLooked(
  p: Paths,
  pages: readonly PageText[],
  file: { readonly bytes: Uint8Array; readonly first: Uint8Array | null; readonly whole: boolean },
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<WordLooked> {
  const { bytes, first, whole } = file;
  const lines = folderLines(p.folder);
  const tables = wideIn(bytes);
  const body = bodyLinesOf(pages);
  const numbers = pages.map((g) => g.page);
  const typed = await pushedFeet(p, first, { pages, by: LIBRE, off: [] }, env, limit);
  const said = typed.map((t) => t.page);
  const { anchors, breaks, spans } = wordPages(body, numbers, p.folder, bodyFeetOf(pages), bodyStepsOf(pages), said, pages);
  const changed = changedPages(p.state, body, whole);
  const unshown = unshownOnPages(body, lines, bodyTexts(p.folder));
  const facts = numbers.map((page, i) => {
    const of = { anchors: anchors[i] ?? "", changed: changed[i] === true, unshown: unshown[i] ?? "", body: body[i] ?? [] };
    return [page, of] as const;
  });
  return {
    pages: new Map(facts),
    notes: [
      ...blankLines(bytes, { pages: numbers, spans, lines }, env),
      ...footLines(typed),
      ...breaks,
      ...lookWide(first, tables, lines),
      ...lookBroken(first, tables, lines),
      ...writtenTableNotes(first, bytes, lines),
      ...(first === null ? [] : offStopNotes(first, bytes, p.folder)),
    ],
  };
}

/** The faces of the file that were drawn in other widths, a line each, once a session where the file has a folder. */
export function facesSaid(p: Paths, off: readonly FaceOff[], env: NodeJS.ProcessEnv): string[] {
  const fresh = firstNamed(p, "look-faces", off.map((f) => f.named), env);
  return off.flatMap((f) => {
    if (!fresh.includes(f.named)) return [];
    const ends = movesPages(f) ? "its lines and the file's pages" : "its lines";
    return `"${f.named}" is not installed here, drawn with ${f.drawnWith ?? "another face"}, so ${ends} may end elsewhere.`;
  });
}
