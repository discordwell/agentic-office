// What LibreOffice's layout of a Word file told of its pages, where they end and what a reader would mind of them, kept
// for a day in ao's folder (assets.ts aoData) under the file's bytes, what laid them out and the version of ao that read
// it. A close removes the folder that held it, and the next open of the same bytes would wait for the same layout again.
import { createHash } from "node:crypto";
import { mkdirSync, readdirSync, rmSync, statSync } from "node:fs";
import { join } from "node:path";
import { z } from "zod";
import { versionAt } from "@agentic-office/host/door";
import type { PageMark } from "@agentic-office/host/page-marks";
import { sofficeOf } from "@agentic-office/host/soffice";
import { readJson, writeJson, type Paths } from "@agentic-office/host/state";
import { aoData } from "../build/assets.ts";
import { drawnWith } from "./kept-conversions.ts";
import { AO_VERSION } from "./version.ts";

export interface KeptPages {
  /** Where they end. */
  readonly marks: readonly PageMark[];
  /** How many they are, and the keys of what is to be minded of them (page-note.ts). */
  readonly pages: number;
  readonly keys: readonly string[];
}
const PagesSchema = z.strictObject({
  marks: z.array(z.strictObject({ anchor: z.string(), words: z.string() })),
  pages: z.number().int(),
  keys: z.array(z.string()),
});

const DAY_MS = 24 * 60 * 60_000;
/** Kept files past this many lose their oldest. */
const MOST = 100;

const dirOf = (): string => join(aoData(process.env), "pages");

/** Where the pages of the file as it is on disk are kept; null with no LibreOffice of this machine's. */
function pathOf(p: Paths, env: NodeJS.ProcessEnv): string | null {
  const program = sofficeOf(env);
  if (program === null) return null;
  const of = createHash("sha256").update(`${AO_VERSION}\n${versionAt(p.file)}\n${drawnWith(program)}`).digest("hex");
  return join(dirOf(), `${of.slice(0, 32)}.json`);
}

/** The pages kept of the file as it is on disk; null where none are, or they do not read. */
export function pagesKept(p: Paths, env: NodeJS.ProcessEnv): KeptPages | null {
  try {
    const path = pathOf(p, env);
    return path === null ? null : readJson(path, PagesSchema);
  } catch {
    return null;
  }
}

/** Those past their day removed, and the oldest past MOST. */
function swept(dir: string): void {
  const byAge = readdirSync(dir)
    .map((n) => ({ path: join(dir, n), at: statSync(join(dir, n), { throwIfNoEntry: false })?.mtimeMs ?? 0 }))
    .sort((a, b) => b.at - a.at);
  for (const [k, { path, at }] of byAge.entries())
    if (k >= MOST || Date.now() - at > DAY_MS) rmSync(path, { force: true });
}

/** Keeps the pages of the file as it is on disk. */
export function keepPages(p: Paths, env: NodeJS.ProcessEnv, pages: KeptPages): void {
  try {
    const path = pathOf(p, env);
    if (path === null) return;
    mkdirSync(dirOf(), { recursive: true, mode: 0o700 });
    writeJson(path, pages);
    swept(dirOf());
  } catch {
    // No folder of ao's can be written: the next open lays the file out again.
  }
}
