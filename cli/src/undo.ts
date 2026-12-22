// ao undo: the file put back as it was before the folder's last save, and the folder laid out again from it. Each
// save that wrote is kept in `.state/undo.json`, the last ten. While the folder holds edits no save took, as after a
// refused save, it says what it would take back and does nothing.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { asking, openTurn } from "@agentic-office/host/session";
import { forgetKept, pathsOf, readHost, readUndos, writeUndos } from "@agentic-office/host/state";
import { filesUnder } from "@agentic-office/host/store";
import { goneLine } from "./layout.ts";
import { aoOpen, numbered, type Said } from "./verbs.ts";

/** What an undo would take back, said before it does, while the folder holds edits no save took. */
const heldFor = (name: string, edits: readonly string[]): string =>
  [
    `Not undone: the folder holds edits no save took, in ${edits.join(", ")}. ao undo would drop them and take back the last save that wrote ${name} as well, with every change its receipt listed.`,
    `To drop only those edits, run ao open "${name}" --fresh. To take back that save too, run ao undo "${name}" after it.`,
  ].join("\n");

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
  const edits = await asking(t);
  // An undo would drop the edits no save took with the save before them: the agent whose last save was refused
  // asks only to drop those edits, which ao open --fresh does.
  if (edits.length > 0) {
    await t.close();
    return { exit: 1, text: heldFor(p.name, edits) };
  }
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
  const before = filesUnder(p.folder);
  const open = await aoOpen(file, { track: false, author: null }, true);
  if (open.exit !== 0) return open;
  const now = filesUnder(p.folder);
  const gone = before.filter((path) => !now.includes(path));
  const body = join(p.folder, "body.md");
  return {
    exit: 0,
    text: [
      `Undone: ${p.name} is back as it was before the last save, and the folder is laid out again from it.`,
      ...goneLine(gone, now),
      ...(existsSync(body) ? ["", "body.md:", numbered(readFileSync(body, "utf8"))] : []),
    ].join("\n"),
  };
}
