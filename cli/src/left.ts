// What a save of a Word file left in the folder as it ended: the lines it did not write stay there as typed, and its
// receipt offers ao undo beside them. The undo of that save tells those lines, which it keeps, from edits typed since,
// which no save has seen (undo.ts).
import { createHash } from "node:crypto";
import { join } from "node:path";
import { z } from "zod";
import { VersionIdSchema } from "@agentic-office/contracts";
import { versionAt } from "@agentic-office/host/door";
import { folderText } from "@agentic-office/host/page-marks";
import { readJson, writeAtomic, type Paths } from "@agentic-office/host/state";
import { filesUnder } from "@agentic-office/host/store";
import type { VersionId } from "@agentic-office/types";
import { isScratch } from "./working.ts";

const LeftSchema = z.strictObject({ version: VersionIdSchema, files: z.string() });
const leftPath = (p: Paths): string => join(p.state, "left.json");

/** The folder's files in one digest, but the guide, which ao writes anew by itself, and the agent's scratch. */
function digestOf(p: Paths): string {
  const h = createHash("sha256");
  for (const path of filesUnder(p.folder).filter((f) => f !== "README.md" && !isScratch(f)))
    h.update(`${path}\0`).update(folderText(join(p.folder, path))).update("\0");
  return h.digest("hex");
}

/** A save that wrote the file has laid the folder out: what it left there. */
export const noteLeft = (p: Paths): void =>
  writeAtomic(leftPath(p), `${JSON.stringify({ version: versionAt(p.file), files: digestOf(p) })}\n`);

/** Whether the folder is as the save that wrote `version` left it, its lines not written among the rest. */
export function asLeft(p: Paths, version: VersionId): boolean {
  const left = readJson(leftPath(p), LeftSchema);
  return left?.version === version && left.files === digestOf(p);
}
