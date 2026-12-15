// ao undo: the file put back as it was before the folder's last save, and the folder laid out again from it. Each
// save that wrote is kept in `.state/undo.json`, the last ten.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { openTurn, unsaved } from "@agentic-office/host/session";
import { forgetKept, pathsOf, readHost, readUndos, writeUndos } from "@agentic-office/host/state";
import { aoOpen, numbered, type Said } from "./verbs.ts";

export async function aoUndo(file: string): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return { exit: 2, text: `ao: no file ${p.file}` };
  const host = readHost(p);
  if (host === null) return { exit: 2, text: `ao: no folder for ${p.name}: run ao open first` };
  const undos = readUndos(p);
  const last = undos.at(-1);
  if (last === undefined)
    return { exit: 0, text: `Nothing to undo: no save of ${p.name} through its folder is kept.` };
  const t = await openTurn(p, host);
  const edits = await unsaved(t);
  const same = t.door.onDisk().version === last.after;
  const back = same ? (await t.door.read(t.file, last.before)).bytes : null;
  await t.close();
  if (back === null)
    return {
      exit: 1,
      text: `Not undone: ${p.name} changed on disk since the folder's last save, and is left as it is.`,
    };
  await t.door.putBack(back);
  writeUndos(p, undos.slice(0, -1));
  forgetKept(p, last.after);
  // The body keeps the files the agent works in, so the agent need not list the folder again after an undo.
  const open = await aoOpen(file, { track: false, author: null }, true, false);
  if (open.exit !== 0) return open;
  const body = join(p.folder, "body.md");
  return {
    exit: 0,
    text: [
      `Undone: ${p.name} is back as it was before the last save, and the folder is laid out again from it.`,
      ...(edits.length === 0 ? [] : [`Your edits no save took, in ${edits.join(", ")}, are gone.`]),
      ...(existsSync(body) ? ["", "body.md:", numbered(readFileSync(body, "utf8"))] : []),
    ].join("\n"),
  };
}
