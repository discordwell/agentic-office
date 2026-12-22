// How to work with any format's folder, which every open prints under its first line and every save that finds
// scratch inside the folder repeats: a request's edits and its save go in one message, and scripts and scratch files go
// in one folder named by its full path, outside the document's folder and that of a person's files (scratch.ts).
import { existsSync } from "node:fs";
import { join } from "node:path";
import { pathsOf, type Paths } from "@agentic-office/host/state";
import { scratchMade } from "./scratch.ts";

/** The line every open prints; the folder it names for scratch files is there from then on. */
export const workingLine = (p: Paths): string =>
  `Make a request's edits and its ao save in one message: the calls of one message run in order, so the edits land before the save. Scripts and scratch files go in ${scratchMade(p)}/ only, not in this folder, which ao close removes.`;

/** A path of the folder under work/: the agent's scratch, which a save neither reads nor removes. */
export const isScratch = (path: string): boolean => path.split("/")[0] === "work";

/** A save's answer, with a line naming where scripts and scratch go while the folder holds a work/ folder. */
export function withScratchNote<S extends { readonly text: string }>(file: string, s: S): S {
  const p = pathsOf(file);
  if (!existsSync(join(p.folder, "work"))) return s;
  const note = `${p.folder}/work/ is no part of the document: scripts and scratch files go in ${scratchMade(p)}/.`;
  return { ...s, text: `${s.text}\n${note}` };
}
