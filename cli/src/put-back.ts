// The folder of a save whose turn wrote nothing: the save had laid it out as the file would have been, so it is put
// back as the agent left it, and its edits are there to save again.
import { existsSync, rmSync } from "node:fs";
import { join } from "node:path";
import type { Turn } from "@agentic-office/host/session";
import { folderText } from "@agentic-office/host/page-marks";
import type { Paths } from "@agentic-office/host/state";
import { filesUnder } from "@agentic-office/host/store";

/** Every file of the folder as `left` has it, by path, and none it does not name. */
export function putBack(p: Paths, t: Turn, left: ReadonlyMap<string, string>): void {
  for (const path of filesUnder(p.folder)) if (!left.has(path)) rmSync(join(p.folder, path));
  const differs = (path: string, text: string): boolean => {
    const at = join(p.folder, path);
    return !existsSync(at) || folderText(at) !== text;
  };
  t.store.rewrite(new Map([...left].filter(([path, text]) => differs(path, text))));
}
