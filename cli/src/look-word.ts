// What ao look says of a Word file's pages as LibreOffice ends them. Every page is read, drawn or not, so a look of
// some pages names what is wrong on each: an agent that asks for the first two learns of a line left alone on the
// ninth. Each page's place in the folder, its words and what changed there stand on its own line in the answer.
import { join } from "node:path";
import { z } from "zod";
import { readJson, writeJson, type Paths } from "@agentic-office/host/state";
import type { FaceOff } from "@agentic-office/service/print";
import { offStopNotes } from "./footer-stops.ts";
import { movesPages } from "./laid-pages.ts";
import type { Limit } from "./limit.ts";
import { LIBRE, sessionOf } from "./page-drawer.ts";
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
import { footLines, pushedFeet } from "./typed-foot.ts";
import { unshownOnPages } from "./unshown.ts";
import { lookWide } from "./wide-tables.ts";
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
  const body = bodyLinesOf(pages);
  const numbers = pages.map((g) => g.page);
  const typed = await pushedFeet(p, first, { pages, by: LIBRE, off: [] }, env, limit);
  const said = typed.map((t) => t.page);
  const { anchors, breaks } = wordPages(body, numbers, p.folder, bodyFeetOf(pages), bodyStepsOf(pages), said, pages);
  const changed = changedPages(p.state, body, whole);
  const unshown = unshownOnPages(body, lines, bodyTexts(p.folder));
  const facts = numbers.map((page, i) => {
    const of = { anchors: anchors[i] ?? "", changed: changed[i] === true, unshown: unshown[i] ?? "", body: body[i] ?? [] };
    return [page, of] as const;
  });
  return {
    pages: new Map(facts),
    notes: [
      ...footLines(typed),
      ...breaks,
      ...lookWide(first, bytes, lines),
      ...writtenTableNotes(first, bytes, lines),
      ...(first === null ? [] : offStopNotes(first, bytes, p.folder)),
    ],
  };
}

/** The faces a session's looks named, and the session. */
const FacesSchema = z.strictObject({ session: z.nullable(z.string()), named: z.array(z.string()) });

/** The faces of the file that were drawn in other widths, a line each, once a session where the file has a folder. */
export function facesSaid(p: Paths, off: readonly FaceOff[], open: boolean, env: NodeJS.ProcessEnv): string[] {
  const kept = join(p.state, "look-faces.json");
  const session = sessionOf(env);
  const had = open ? readJson(kept, FacesSchema) : null;
  const named = had?.session === session ? had.named : [];
  const fresh = off.filter((f) => !named.includes(f.named));
  if (open && fresh.length > 0) writeJson(kept, { session, named: [...named, ...fresh.map((f) => f.named)] });
  return fresh.map((f) => {
    const ends = movesPages(f) ? "its lines and the file's pages" : "its lines";
    return `"${f.named}" is not installed here, drawn with ${f.drawnWith ?? "another face"}, so ${ends} may end elsewhere.`;
  });
}
