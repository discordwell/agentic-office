// ao undo on a deck: the file put back as it was before the folder's last save, from the version the door kept,
// and the folder laid out again from it, as Word's undo does.
import { existsSync } from "node:fs";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { pathsOf, readHost, writeUndos } from "@agentic-office/host/state";
import { undoneClosed, undosOf } from "../kept-undo.ts";
import { NOT_ASKED, type Said } from "../verbs.ts";
import { readBase, unsavedOf } from "./on-disk.ts";
import { deckOpen } from "./verbs.ts";

export async function deckUndo(file: string, env: NodeJS.ProcessEnv): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return { exit: 2, text: `ao: no file ${p.file}` };
  const host = readHost(p);
  const base = readBase(p);
  if (host === null || base === null) return undoneClosed(p);
  const undos = undosOf(p);
  const last = undos.at(-1);
  if (last === undefined)
    return { exit: 0, text: `Nothing to undo: no save of ${p.name} through its folder is kept.` };
  const door = new DiskVersionDoor(p, host.file, null);
  if (door.onDisk().version !== last.after)
    return {
      exit: 1,
      text: `Not undone: ${p.name} changed on disk since the folder's last save, and is left as it is.`,
    };
  const edits = unsavedOf(p, base);
  const back = (await door.read(host.file, last.before)).bytes;
  await door.putBack(back);
  writeUndos(p, undos.slice(0, -1));
  const open = await deckOpen(file, NOT_ASKED, true, env);
  if (open.exit !== 0) return open;
  return {
    exit: 0,
    text: [
      `Undone: ${p.name} is back as it was before the last save, and the folder is laid out again from it.`,
      ...(edits.length === 0 ? [] : [`Your edits no save took, in ${edits.join(", ")}, are gone.`]),
      ...open.text.split("\n").slice(1),
    ].join("\n"),
  };
}
