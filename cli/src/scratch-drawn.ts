// The page images ao look drew into the folder for scratch files, by path, each with its size and time, kept in the
// session's state: a close takes that folder away where it holds nothing but them (working.ts).
import { existsSync, lstatSync } from "node:fs";
import { join, resolve } from "node:path";
import { z } from "zod";
import { pathsOf, readJson, writeAtomic, type Paths } from "@agentic-office/host/state";
import type { Said } from "./verbs.ts";

/** A file as it stands: one written again since has another size or time. */
export const stampOf = (path: string): string => {
  const s = lstatSync(path);
  return `${s.size} ${s.mtimeMs}`;
};

const Drawn = z.record(z.string(), z.string());
const keptIn = (p: Paths): string => join(p.state, "drawn-out.json");

/** The images looks of this session drew into folders the caller named, each with its stamp then. */
export const drawnOut = (p: Paths): ReadonlyMap<string, string> =>
  new Map(Object.entries(readJson(keptIn(p), Drawn) ?? {}));

/** A look's answer as it is, its images in `out` kept as drawn; a file with no folder open keeps none. */
export function withDrawnOut(file: string, out: string | null | undefined, s: Said): Said {
  const p = pathsOf(file);
  if (out === null || out === undefined || s.drawn === undefined || !existsSync(p.state)) return s;
  const all = new Map(drawnOut(p));
  for (const path of s.drawn.paths.map((x) => resolve(x))) all.set(path, stampOf(path));
  writeAtomic(keptIn(p), `${JSON.stringify(Object.fromEntries(all), null, 1)}\n`);
  return s;
}
