// How to work with any format's folder, which every open prints under its first line and every save that finds
// scratch inside the folder repeats: a request's edits and its save go in one message, and scripts and scratch files go
// in one folder named by its full path, beside the folder and not in it, since ao close removes the folder.
import { existsSync } from "node:fs";
import { dirname, join } from "node:path";
import { aoHost } from "@agentic-office/host/host";
import { pathsOf, type Paths } from "@agentic-office/host/state";

/** Where scripts and scratch files go: the host's folder for them, else work/ beside the file. */
const scratchOf = (p: Paths): string => aoHost().scratch?.(p.file) ?? join(dirname(p.file), "work");

export const workingLine = (p: Paths): string =>
  `Make a request's edits and its ao save in one message: the calls of one message run in order, so the edits land before the save. Scripts and scratch files go in ${scratchOf(p)}/ only, not in this folder, which ao close removes.`;

/** A path of the folder under work/: the agent's scratch, which a save neither reads nor removes. */
export const isScratch = (path: string): boolean => path.split("/")[0] === "work";

/** A save's answer, with a line naming where scripts and scratch go while the folder holds a work/ folder. */
export function withScratchNote<S extends { readonly text: string }>(file: string, s: S): S {
  const p = pathsOf(file);
  if (!existsSync(join(p.folder, "work"))) return s;
  const note = `Move ${p.folder}/work/ out of the folder, which ao close removes: scripts and scratch files go in ${scratchOf(p)}/, beside it.`;
  return { ...s, text: `${s.text}\n${note}` };
}
