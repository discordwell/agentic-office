// ao open, save, undo and close on a workbook. Open lays the folder out from the file and prints its guide and its
// files; again on an unchanged file it keeps the agent's edits, and on a file a person changed it lays the file out
// anew and names the edits it dropped. Save writes every changed line in one turn of the workbook session, prints the
// receipt and lays the folder out again, each cell, row or note line it did not write kept as the agent wrote it; it
// refuses when the file changed since the layout. Undo puts the file back as it was before the last save.
import { existsSync } from "node:fs";
import {
  nowNamed,
  saidWithSigns,
  statesStanding,
  newTableTotals,
  totalLine,
  unnamedColumns,
  unnamedLine,
} from "@agentic-office/service/ao/xlsx";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { faultsIn, keepFaults } from "../still-faults.ts";
import { notBeside } from "../dates-given.ts";
import { undoneClosed, undosOf } from "../kept-undo.ts";
import { limitOf, type Limit } from "../limit.ts";
import { newHost } from "@agentic-office/host/session";
import {
  pathsOf,
  readHost,
  readUndos,
  writeHost,
  writeUndos,
  type HostRecord,
  type Paths,
} from "@agentic-office/host/state";
import {
  closeFolder,
  closedAfter,
  closedUnless,
  cleared,
  folderThere,
  nothingOpen,
  NOT_ASKED,
  withAsked,
  type Asked,
  type Said,
} from "../verbs.ts";
import { isScratch, withScratchNote } from "../working.ts";
import { filterShort } from "./filter-short.ts";
import { bookBegan } from "./began.ts";
import { saveBook, withSorts, type Files, type Saved } from "@agentic-office/service/folder/xlsx";
import { copiesSaid } from "./copies-said.ts";
import { cutKept, cutLines } from "./cut-lines.ts";
import { NotWritten, openDiskTurn, type After } from "./disk-turn.ts";
import {
  editedSince,
  laidOutNow,
  nowText,
  readBase,
  isOwnWrite,
  unsavedOf,
  writeLayout,
  type LaidOut,
  type XlsxBase,
} from "./folder.ts";
import { folderLines } from "./folder-lines.ts";
import { keptLines } from "./kept.ts";
import { bookLeft, madeBy, stateSaid } from "@agentic-office/service/ao/found";
import { bookUntrue } from "./left-untrue.ts";
import type { Folders } from "./lines-now.ts";
import { bookOpened } from "./lines.ts";
import { goneSheets } from "./gone.ts";
import { marksSaid } from "./marks-said.ts";
import { mendedSaid } from "./mended-said.ts";
import { namedInText } from "./named-in-text.ts";
import { xlsxReceipt } from "./receipt.ts";
import { linesPut } from "./lines-put.ts";
import { rowsPut } from "./rows-put.ts";
import { signsPut } from "./signs-put.ts";
import { workedOutAgain } from "./stale.ts";
import { wentInto } from "./went.ts";

const said = (exit: Said["exit"], ...lines: string[]): Said => ({ exit, text: lines.join("\n") });
const withAuthor = (h: HostRecord, author: string | null): HostRecord => ({
  ...h,
  author: author ?? h.author,
});
const CHANGED = (name: string): string =>
  `Not saved: ${name} changed on disk since the folder was laid out, and nothing was written. Run ao open on it to bring those changes into the folder.`;
/** `stepped`: the sheets the save renamed or copied first are in the file. */
const notWrittenAtClose = (name: string, why: readonly string[], stepped: boolean): string =>
  `Not written: the file these lines make fails ao's own check of it${why.length === 0 ? "" : ` (${why.join("; ")})`}, so ${name} ${stepped ? "has its sheets' new names and copies and nothing else of them" : "is as it was"}. The lines stand in the folder as you wrote them: save them a few at a time to find the one it is.`;

/** `env` and `limit` reach the engine, which runs only on a file changed since its folder was laid out. */
export async function xlsxOpen(
  file: string,
  asked: Asked,
  fresh: boolean,
  env: NodeJS.ProcessEnv = {},
  limit: Limit = limitOf(env),
): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return said(2, `ao: no file ${p.file}`);
  const host = readHost(p);
  if (host === null && !fresh && folderThere(p))
    return said(
      2,
      `ao: ${p.folder} is there and holds no ao state: move it away, or run ao open --fresh`,
    );
  if (fresh) cleared(p, host);
  const h = withAsked(host ?? newHost(), asked);
  writeHost(p, h);
  const base = fresh ? null : readBase(p);
  const moved =
    base !== null && new DiskVersionDoor(p, h.file, null).onDisk().version !== base.version;
  const worked = moved ? await workedOutAgain(p, h, base.version, env, limit) : null;
  const now = laidOutNow(p, h);
  if (typeof now === "string") return said(2, `ao: ${p.name} cannot be opened: ${now}`);
  const edits = base === null ? [] : unsavedOf(p, base);
  let first: string | null = fresh
    ? `The folder was laid out anew from ${p.name}; edits no save took are gone.`
    : null;
  if (base !== null && base.version === now.version) {
    const kept = new Map(
      edits.flatMap((path) => {
        const text = nowText(p, path);
        return text === null ? [] : [[path, text] as const];
      }),
    );
    writeLayout(p, now.version, now.layout, kept);
    first =
      edits.length === 0
        ? `${p.name} has not changed since the folder was laid out.`
        : `${p.folder}/ holds edits no save took: ${edits.join(", ")}. ${p.name} has not changed since.`;
  } else {
    writeLayout(p, now.version, now.layout);
    if (base !== null)
      first = isOwnWrite(p, now.version)
        ? `${p.name} was written by the save that was ended: the folder now holds the file as that save wrote it${edits.length === 0 ? "" : `, with your edits in ${edits.join(", ")}`}. An edit made after that save started is not in it.`
        : `${p.name} changed on disk since the folder was laid out: the folder now holds the file as it is${edits.length === 0 ? "" : `, and your edits in ${edits.join(", ")} were not kept: make them again`}.`;
  }
  const head = [first, worked].filter((x) => x !== null);
  return bookOpened(p, now.layout, ...head);
}

export async function xlsxSave(
  file: string,
  author: string | null,
  env: NodeJS.ProcessEnv,
  close: boolean,
  limit: Limit = limitOf(env),
): Promise<Said> {
  const s = withScratchNote(file, await saved(file, author, env, limit));
  if (!close || s.exit !== 0) return close ? closedAfter(file, s, env) : s;
  const p = pathsOf(file);
  const base = readBase(p);
  // A scratch file is no line a save writes.
  const left = (base === null ? [] : unsavedOf(p, base)).filter((path) => !isScratch(path));
  if (left.length === 0) return closedAfter(file, s, env);
  return said(
    1,
    s.text,
    `Not closed: ${p.folder}/ stays, since ${left.join(", ")} still ${left.length === 1 ? "holds" : "hold"} lines no save wrote: fix them and save again, or run ao close --discard to drop them.`,
  );
}

async function saved(file: string, author: string | null, env: NodeJS.ProcessEnv, limit: Limit): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return said(2, `ao: no file ${p.file}`);
  const host = readHost(p);
  const base = readBase(p);
  if (host === null || base === null)
    return said(2, `ao: no folder for ${p.name}: run ao open first`);
  const typed = unsavedOf(p, base);
  if (typed.length === 0)
    return said(0, `Nothing to save: no file of ${p.folder}/ differs from ${p.name}.`);
  const h = withAuthor(host, author);
  const started = performance.now();
  const now = laidOutNow(p, h);
  const layoutMs = performance.now() - started;
  if (typeof now === "string") return said(2, `ao: ${p.name} cannot be opened: ${now}`);
  if (now.version !== base.version) return said(1, CHANGED(p.name));
  const put = linesPut(p, now.layout, typed);
  let read: Read = { base, laid: now, changed: [], seen: new Map(), notes: put };
  const files = (laid: LaidOut, from: XlsxBase): Files => {
    const changed = unsavedOf(p, from);
    const seen = new Map(changed.map((path) => [path, nowText(p, path)] as const));
    const mended = laid === read.laid ? [] : mendedSaid(read.laid.layout, laid.layout);
    const notes = [...read.notes, ...mended, ...signsPut(p, laid.layout, seen), ...rowsPut(p, laid.layout, seen)];
    read = { base: from, laid, changed, seen, notes };
    // A scratch file is no line a save writes.
    return { changed: changed.filter((path) => !isScratch(path)), text: (path) => nowText(p, path) };
  };
  const saving = saveBook<After>({
    now: { ...now, rules: [] },
    limit,
    layoutMs,
    files: files(now, base),
    open: (from) => openDiskTurn({ p, h, first: base.version, env, limit }, from),
    stepped(after, kept) {
      writeLayout(p, after.version, after.layout, kept);
      return files(after, readBase(p) ?? base);
    },
  });
  const s = await saving.catch((e: unknown) => (e instanceof NotWritten ? e : Promise.reject(e)));
  if (s instanceof NotWritten) return said(1, notWrittenAtClose(p.name, s.why, read.base.version !== base.version));
  return answered({ p, env, first: base, ...read }, s);
}

/** What the last turn of a save read: the folder's base, the agent's files changed since, and what the receipt says of them. */
interface Read {
  readonly base: XlsxBase;
  readonly laid: LaidOut;
  readonly changed: readonly string[];
  readonly seen: ReadonlyMap<string, string | null>;
  readonly notes: readonly string[];
}
interface Saving extends Read {
  readonly p: Paths;
  readonly env: NodeJS.ProcessEnv;
  /** The base before the save's first step, where it made renames or copies on their own first. */
  readonly first: XlsxBase;
}

/**
 * The save's answer from the file as it left it: the folder laid out again, and the receipt, which names the cells its
 * lines wrote as they stood before its sorts.
 */
function answered(s: Saving, r: Saved<After>): Said {
  const { p, base } = s;
  const { sent, cut, last } = r;
  const [now, after, end] = [r.now.layout, r.after.layout, r.end.layout];
  const moved = editedSince(p, base, s.seen);
  const waits = [...r.problems, ...cutKept(cut.edits, { wrote: s.seen })];
  const { files, lost } = keptLines(p, now, end, s.changed, waits, sent);
  const kept = withSorts(files, last, end);
  if (moved.length === 0) writeLayout(p, r.end.version, end, kept);
  const written = sent.applied.flatMap((a) => a.edits);
  const folders: Folders = {
    wrote: s.seen,
    laid: (path) => now.sheets.get(path),
    now: (path) =>
      moved.length > 0 ? (s.seen.get(path) ?? undefined) : (kept.get(path) ?? end.files.get(path)?.text),
    kept: new Set(kept.keys()),
    lost,
  };
  const named = nowNamed(now.model, after.model);
  const problems = [...r.problems, ...cutLines(cut, folders, named)];
  const states = statesStanding(end.model, r.states);
  const untrue = bookUntrue(p, now, base.version, end, s.env);
  const receipt = xlsxReceipt({
    name: p.name,
    problems,
    notes: [
      ...s.notes,
      ...r.notes,
      ...r.after.rules,
      ...states.map(stateSaid),
      ...wentInto(now, after, written),
      ...filterShort(now.model, after, written),
      ...unnamedColumns(now.model, end.model).map(unnamedLine),
      ...newTableTotals(now.model, end.model).map(totalLine),
      ...marksSaid(p.file, now.model, after.model),
      ...mendedSaid(now, after),
      ...goneSheets(p.file, now.model, after.model, written),
      ...namedInText(after.model, written),
    ],
    copies: copiesSaid(after, written, named),
    sorted: last?.said ?? [],
    sent,
    before: now.model,
    after: after.model,
    beside: (found) => notBeside(found, p.file, s.env),
    folders,
    names: untrue?.names ?? [],
    began: () => bookBegan(p),
  });
  const stood = faultsIn(p);
  const made = madeBy(sent, now.model, end.model);
  const faults = bookLeft({ before: now.model, after: end.model, made, states }, stood);
  keepFaults(p, [...faults, ...(untrue?.faults ?? stood.filter((f) => f.watch === undefined))], s.env);
  const all = sent.refused.length + problems.length === 0;
  const folder = folderLines(s.first, end, { kept, wrote: s.seen, problems, lost }, moved);
  return said(all ? 0 : 1, saidWithSigns(receipt, p.name), ...(untrue?.lines ?? []), ...folder);
}

export async function xlsxClose(
  file: string,
  discard: boolean,
  env: NodeJS.ProcessEnv = process.env,
): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.folder)) return nothingOpen(p);
  if (!folderThere(p)) return closeFolder(p);
  if (readHost(p) === null)
    return said(2, `ao: ${p.folder} holds no ao state: ao leaves it as it is`);
  const base = readBase(p);
  return discard || base === null ? closeFolder(p) : closedUnless(p, unsavedOf(p, base), env);
}

/**
 * The kept version a save went from, when the file on disk is still what that save wrote, whether or not the folder
 * was laid out from it (a save does not lay it out over edits made while it ran).
 */
async function lastBefore(p: Paths, host: HostRecord): Promise<Uint8Array | string> {
  const last = undosOf(p).at(-1);
  if (last === undefined)
    return `Nothing to undo: no save of ${p.name} through its folder is kept.`;
  const door = new DiskVersionDoor(p, host.file, null);
  if (door.onDisk().version !== last.after)
    return `Not undone: ${p.name} changed on disk since the folder's last save, and is left as it is.`;
  return (await door.read(host.file, last.before)).bytes;
}

export async function xlsxUndo(file: string): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return said(2, `ao: no file ${p.file}`);
  const host = readHost(p);
  if (host === null) return undoneClosed(p);
  const base = readBase(p);
  const edits = base === null ? [] : unsavedOf(p, base);
  const back = await lastBefore(p, host);
  if (typeof back === "string") return said(back.startsWith("Nothing") ? 0 : 1, back);
  await new DiskVersionDoor(p, host.file, null).putBack(back);
  writeUndos(p, readUndos(p).slice(0, -1));
  const open = await xlsxOpen(file, NOT_ASKED, true);
  if (open.exit !== 0) return open;
  return said(
    0,
    `Undone: ${p.name} is back as it was before the last save, and the folder is laid out again from it: read a file again before you edit it.`,
    ...(edits.length === 0 ? [] : [`Your edits no save took, in ${edits.join(", ")}, are gone.`]),
  );
}
