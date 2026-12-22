// ao undo: the file put back as it was before the folder's last save, and the folder laid out again from it. Each
// save that wrote is kept in `.state/undo.json`, the last ten. Lines that last save did not write stay in the folder as
// typed (left.ts). While the folder holds other edits no save took, as after a refused save, it says what it would take
// back and does nothing.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { asking, openTurn, unsaved } from "@agentic-office/host/session";
import {
  forgetKept,
  pathsOf,
  readHost,
  writeUndos,
  type HostRecord,
  type Paths,
} from "@agentic-office/host/state";
import { filesUnder } from "@agentic-office/host/store";
import { undoneClosed, undosOf } from "./kept-undo.ts";
import { goneLine, lostLines } from "./layout.ts";
import { asLeft } from "./left.ts";
import { numbered } from "./open-print.ts";
import { marksWritten } from "./page-marks.ts";
import { aoOpen, followed, NOT_ASKED, type Calls, type Said } from "./verbs.ts";

/** What an undo would take back, said before it does, while the folder holds edits no save took. */
const heldFor = (name: string, edits: readonly string[]): string =>
  [
    `Not undone: the folder holds edits no save took, in ${edits.join(", ")}. ao undo would drop them and take back the last save that wrote ${name} as well, with every change its receipt listed.`,
    `To drop only those edits, run ao open "${name}" --fresh. To take back that save too, run ao undo "${name}" after it.`,
  ].join("\n");

export async function aoUndo(file: string, calls: Calls | null = null): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return { exit: 2, text: `ao: no file ${p.file}` };
  const host = readHost(p);
  if (host === null) return undoneClosed(p);
  const undos = undosOf(p);
  const last = undos.at(-1);
  if (last === undefined)
    return { exit: 0, text: `Nothing to undo: no save of ${p.name} through its folder is kept.` };
  const t = await openTurn(p, host);
  const edits = await asking(t);
  // An undo would drop the edits no save took with the save before them: the agent whose last save was refused
  // asks only to drop those edits, which ao open --fresh does.
  const left = edits.length > 0 && asLeft(p, last.after);
  if (edits.length > 0 && !left) {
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
  if (left) return keptAsTyped(p, host);
  const before = filesUnder(p.folder);
  const open = await aoOpen(file, NOT_ASKED, true, calls);
  if (open.exit !== 0) return open;
  const now = filesUnder(p.folder);
  const gone = before.filter((path) => !now.includes(path));
  return undone(p, ".", goneLine(gone, now));
}

/** What an undo says, `rest` after its first sentence, and body.md as the folder now holds it. */
function undone(p: Paths, rest: string, lines: readonly string[]): Said {
  const body = join(p.folder, "body.md");
  return {
    exit: 0,
    text: [
      `Undone: ${p.name} is back as it was before the last save, and the folder is laid out again from it${rest}`,
      ...lines,
      ...(existsSync(body) ? ["", "body.md:", ...numbered(readFileSync(body, "utf8"))] : []),
    ].join("\n"),
  };
}

/** The folder laid out from the file put back, with the lines the save taken back did not write as they were typed. */
async function keptAsTyped(p: Paths, host: HostRecord): Promise<Said> {
  const t = await openTurn(p, host);
  const { held, lost, gone, fresh } = await followed(p, t, await unsaved(t));
  marksWritten(p);
  const rest =
    held.length === 0 ? "." : `, with the lines that save did not write as you typed them, in ${held.join(", ")}.`;
  return undone(p, rest, [...goneLine(gone, [...fresh.keys()]), ...lostLines(lost)]);
}
