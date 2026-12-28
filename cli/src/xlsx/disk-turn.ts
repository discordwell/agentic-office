// A workbook's save on disk: each of its turns runs on the file as the last one left it, writes the file and lays it
// out again, and all of them together are one step of ao undo.
import { readHost, readUndos, writeUndos, type HostRecord, type Paths } from "@agentic-office/host/state";
import type { OpenTurn, SheetTurn } from "@agentic-office/service/folder/xlsx";
import type { SheetEdit } from "@agentic-office/service/ao/xlsx";
import type { Limit } from "../limit.ts";
import { aoPorts } from "../ports.ts";
import { openSheetTurn } from "./engine.ts";
import { laidOutNow, type LaidOut } from "./folder.ts";
import { rulesSaid } from "./rules-said.ts";

/** The file as a turn left it, and what each colour rule the turn made does in it (rules-made.ts). */
export interface After extends LaidOut {
  readonly rules: readonly string[];
}

/** What a save's turns of the engine run on. */
export interface OnDisk {
  readonly p: Paths;
  readonly h: HostRecord;
  /** The version the save began on, which ao undo puts back. */
  readonly first: LaidOut["version"];
  readonly env: NodeJS.ProcessEnv;
  readonly limit: Limit;
}

/** The last two saves the folder can undo, a save's first step and its rest, as one from the version `before`. */
function oneUndo(p: Paths, before: LaidOut["version"]): void {
  const undos = readUndos(p);
  const [first, rest] = undos.slice(-2);
  if (first?.before === before && rest?.before === first.after)
    writeUndos(p, [...undos.slice(0, -2), { before, after: rest.after }]);
}

export async function openDiskTurn({ p, h, first, env, limit }: OnDisk, now: After): Promise<OpenTurn<After>> {
  const ports = aoPorts(env, null, limit);
  // The record as an earlier turn of this save left it, which counts the turns, under this save's author.
  const { s, door, render, call, close } = openSheetTurn(p, { ...(readHost(p) ?? h), author: h.author }, ports, limit);
  const t: SheetTurn = { s, file: h.file, render, call };
  return {
    ...t,
    async close(written: readonly SheetEdit[]) {
      // The close keeps the version the folder was laid out from, which ao undo puts back.
      await close([now.version]);
      // The undo record goes with the write, before the read back.
      const wrote = door.onDisk().version;
      if (wrote !== now.version) writeUndos(p, [...readUndos(p), { before: now.version, after: wrote }]);
      oneUndo(p, first);
      const after = laidOutNow(p, h);
      if (typeof after === "string") throw new Error(`the save wrote ${p.name} so it reads no more: ${after}`);
      const rules = await rulesSaid(p.file, now.layout.model, written, ports.of("xlsx").calculator, limit);
      return { ...after, rules };
    },
    end: () => ports.close(),
  };
}
