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
  type Problem,
  type StateGiven,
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
import { collectEdits } from "./collect.ts";
import { copiesCut, copiesFirst, filesCopied, inOrder, NOTHING, notTried, together, type Before } from "./copies-first.ts";
import { copiesSaid } from "./copies-said.ts";
import { cutKept, cutLines, NONE_CUT, type Cut } from "./cut-lines.ts";
import {
  editedSince,
  laidOutNow,
  nowText,
  readBase,
  isOwnWrite,
  unsavedOf,
  writeLayout,
  type XlsxBase,
} from "./folder.ts";
import { folderLines } from "./folder-lines.ts";
import { keptLines } from "./kept.ts";
import { bookLeft, madeBy, stateSaid } from "./left-faults.ts";
import { bookUntrue } from "./left-untrue.ts";
import type { Folders } from "./lines-now.ts";
import type { WorkbookLayout } from "./layout.ts";
import { bookOpened } from "./lines.ts";
import { linesUnread } from "./going.ts";
import { goneSheets } from "./gone.ts";
import { marksSaid } from "./marks-said.ts";
import { mendedSaid } from "./mended-said.ts";
import { namedInText } from "./named-in-text.ts";
import { xlsxReceipt } from "./receipt.ts";
import { filesKept, renamesFirst } from "./renames-first.ts";
import { linesPut } from "./lines-put.ts";
import { rowsPut } from "./rows-put.ts";
import { signsPut } from "./signs-put.ts";
import type { Sent } from "./send.ts";
import { workedOutAgain } from "./stale.ts";
import { sortsLast, withSorts, type Last } from "./sorts-last.ts";
import { turned, type Turn, type Turned } from "./turned.ts";
import { wentInto } from "./went.ts";

const said = (exit: Said["exit"], ...lines: string[]): Said => ({ exit, text: lines.join("\n") });
const withAuthor = (h: HostRecord, author: string | null): HostRecord => ({
  ...h,
  author: author ?? h.author,
});
const CHANGED = (name: string): string =>
  `Not saved: ${name} changed on disk since the folder was laid out, and nothing was written. Run ao open on it to bring those changes into the folder.`;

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

async function saved(
  file: string,
  author: string | null,
  env: NodeJS.ProcessEnv,
  limit: Limit,
  before: Before | null = null,
): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return said(2, `ao: no file ${p.file}`);
  const host = readHost(p);
  const base = readBase(p);
  if (host === null || base === null)
    return said(2, `ao: no folder for ${p.name}: run ao open first`);
  const typed = unsavedOf(p, base);
  if (typed.length === 0 && before === null)
    return said(0, `Nothing to save: no file of ${p.folder}/ differs from ${p.name}.`);
  const h = withAuthor(host, author);
  const started = performance.now();
  const now = laidOutNow(p, h);
  const layoutMs = performance.now() - started;
  if (typeof now === "string") return said(2, `ao: ${p.name} cannot be opened: ${now}`);
  if (now.version !== base.version) return said(1, CHANGED(p.name));
  const put = before === null ? linesPut(p, now.layout, typed) : [];
  const changed = unsavedOf(p, base);
  const seen = new Map(changed.map((path) => [path, nowText(p, path)] as const));
  const rows = [...(before?.notes ?? []), ...put, ...signsPut(p, now.layout, seen), ...rowsPut(p, now.layout, seen)];
  const text = (path: string): string | null => nowText(p, path);
  const turn: Turn = { p, h, base, now: now.layout, wrote: text, env, limit, layoutMs };
  const s: Saving = { p, env, base, first: before?.base ?? base, now: now.layout, changed, seen, notes: rows };
  const renames = before === null ? renamesFirst(now.layout, changed, text) : [];
  const copies = renames.length > 0 ? [] : copiesFirst(now.layout, changed, text, before);
  const step = [...renames, ...copies];
  if (step.length > 0) {
    const t = await turned(turn, step);
    if (before !== null) oneUndo(p, before.base.version);
    if (renames.length > 0 && t.sent.refused.length + t.cut.edits.length > 0)
      return answered(s, t.after, t.waiting, t.sent, t.cut);
    const kept =
      renames.length > 0
        ? filesKept(renames, changed, text)
        : filesCopied({ was: now.layout, now: t.after.layout }, t.sent, changed, text);
    writeLayout(p, t.after.version, t.after.layout, kept);
    const problems = [...(before?.problems ?? []), ...t.waiting, ...copiesCut(t.cut)];
    const sent = together(before, copies.length === 0 ? t.sent : inOrder(t.sent));
    const next = { sent, problems, notes: [...rows, ...mendedSaid(now.layout, t.after.layout)], base: s.first };
    return saved(file, author, env, limit, next);
  }
  const collected = collectEdits(now.layout, changed, text);
  const problems = notTried(collected.problems, before);
  // A save with no line left to write answers from the layout alone, with no engine and no turn.
  if (collected.edits.length + collected.sorts.length === 0)
    return answered({ ...s, notes: [...rows, ...collected.notes] }, now, problems, together(before, NOTHING));
  const t: Turned =
    collected.edits.length === 0
      ? { sent: NOTHING, waiting: [], cut: NONE_CUT, after: now, rules: [] }
      : await turned(turn, collected.edits, collected.problems);
  if (before !== null) oneUndo(p, before.base.version);
  const read = [...problems, ...t.waiting, ...linesUnread(collected.edits, t.sent, now.layout, text)];
  const last = await sortsLast(turn, t, collected.sorts, read);
  if (last.after !== t.after) oneUndo(p, s.first.version);
  const notes = [...rows, ...collected.notes, ...t.rules];
  return answered({ ...s, notes, states: collected.states }, t.after, [...read, ...last.problems], together(before, together(t, last.sent)), t.cut, last);
}

/** The last two saves the folder can undo, a save's first step and its rest, as one from the version `before`. */
function oneUndo(p: Paths, before: XlsxBase["version"]): void {
  const undos = readUndos(p);
  const [first, rest] = undos.slice(-2);
  if (first?.before === before && rest?.before === first.after)
    writeUndos(p, [...undos.slice(0, -2), { before, after: rest.after }]);
}

/** What a save read before it wrote: the folder, its base, the layout it laid out again, and the agent's files. */
interface Saving {
  readonly p: Paths;
  readonly env: NodeJS.ProcessEnv;
  readonly base: XlsxBase;
  /** The base before the save's first step, where it made renames or copies on their own first. */
  readonly first: XlsxBase;
  readonly now: WorkbookLayout;
  readonly changed: readonly string[];
  readonly seen: ReadonlyMap<string, string | null>;
  readonly notes: readonly string[];
  /** The states its cells are given, by the lines of the sheets' lists. */
  readonly states?: readonly StateGiven[];
}

/**
 * The save's answer from the file as it left it: the folder laid out again, and the receipt; `cut`: what its time cut.
 * `last`, its sorts: the receipt names the cells its other lines wrote as they stood before them.
 */
function answered(
  s: Saving,
  after: { readonly version: XlsxBase["version"]; readonly layout: WorkbookLayout },
  read: readonly Problem[],
  sent: Sent,
  cut: Cut = NONE_CUT,
  last: Last | null = null,
): Said {
  const { p, base } = s;
  const moved = editedSince(p, base, s.seen);
  const end = last?.after ?? after;
  const waits = [...read, ...cutKept(cut.edits, { wrote: s.seen })];
  const { files, lost } = keptLines(p, s.now, end.layout, s.changed, waits, sent);
  const kept = withSorts(files, last, end.layout);
  if (moved.length === 0) writeLayout(p, end.version, end.layout, kept);
  const written = sent.applied.flatMap((a) => a.edits);
  const folders: Folders = {
    wrote: s.seen,
    laid: (path) => s.now.sheets.get(path),
    now: (path) =>
      moved.length > 0 ? (s.seen.get(path) ?? undefined) : (kept.get(path) ?? end.layout.files.get(path)?.text),
    kept: new Set(kept.keys()),
    lost,
  };
  const problems = [...read, ...cutLines(cut, folders, nowNamed(s.now.model, after.layout.model))];
  const states = statesStanding(end.layout.model, s.states ?? []);
  const untrue = bookUntrue(p, s.now, base.version, end.layout, s.env);
  const receipt = xlsxReceipt({
    name: p.name,
    problems,
    notes: [
      ...s.notes,
      ...states.map(stateSaid),
      ...wentInto(s.now, after.layout, written),
      ...filterShort(s.now.model, after.layout, written),
      ...unnamedColumns(s.now.model, end.layout.model).map(unnamedLine),
      ...newTableTotals(s.now.model, end.layout.model).map(totalLine),
      ...marksSaid(p.file, s.now.model, after.layout.model),
      ...mendedSaid(s.now, after.layout),
      ...goneSheets(p.file, s.now.model, after.layout.model, written),
      ...namedInText(after.layout.model, written),
    ],
    copies: copiesSaid(after.layout, written, nowNamed(s.now.model, after.layout.model)),
    sorted: last?.said ?? [],
    sent,
    before: s.now.model,
    after: after.layout.model,
    beside: (found) => notBeside(found, p.file, s.env),
    folders,
    names: untrue?.names ?? [],
    began: () => bookBegan(p),
  });
  const stood = faultsIn(p);
  const made = madeBy(sent, s.now.model, end.layout.model);
  const faults = bookLeft({ before: s.now.model, after: end.layout.model, made, states }, stood);
  keepFaults(p, [...faults, ...(untrue?.faults ?? stood.filter((f) => f.watch === undefined))], s.env);
  const all = sent.refused.length + problems.length === 0;
  const folder = folderLines(s.first, end.layout, { kept, wrote: s.seen, problems, lost }, moved);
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
