// ao open, save, undo and close on a workbook. Open lays the folder out from the file and prints its guide and its
// files; again on an unchanged file it keeps the agent's edits, and on a file a person changed it lays the file out
// anew and names the edits it dropped. Save writes every changed line in one turn of the workbook session, prints the
// receipt and lays the folder out again, each cell, row or note line it did not write kept as the agent wrote it; it
// refuses when the file changed since the layout. Undo puts the file back as it was before the last save.
import { existsSync, rmSync } from "node:fs";
import { join } from "node:path";
import type { Problem, SheetEdit } from "@agentic-office/service/ao/xlsx";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { limitOf, type Limit } from "../limit.ts";
import { aoPorts } from "../ports.ts";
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
import { filesUnder } from "@agentic-office/host/store";
import {
  closeFolder,
  closedAfter,
  closedUnless,
  folderThere,
  nothingOpen,
  type Said,
} from "../verbs.ts";
import { isScratch, withScratchNote } from "../working.ts";
import { sendAgain } from "./again.ts";
import { filterShort } from "./filter-short.ts";
import { collectEdits } from "./collect.ts";
import { openSheetTurn } from "./engine.ts";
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
import { keptLines } from "./kept.ts";
import type { WorkbookLayout } from "./layout.ts";
import { openedLines } from "./lines.ts";
import { goneSheets } from "./gone.ts";
import { marksSaid } from "./marks-said.ts";
import { xlsxReceipt } from "./receipt.ts";
import { filesKept, renamesFirst } from "./renames-first.ts";
import { callsOf, type Sent } from "./send.ts";
import { workedOutAgain } from "./stale.ts";
import { sendSetIn } from "./set-in.ts";
import { sendWithin } from "./within.ts";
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
  author: string | null,
  fresh: boolean,
  env: NodeJS.ProcessEnv = {},
  limit: Limit = limitOf(env),
): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return said(2, `ao: no file ${p.file}`);
  const host = readHost(p);
  if (host === null && folderThere(p))
    return said(
      2,
      `ao: ${p.folder} is there and holds no ao state: move it away, or run ao open --fresh`,
    );
  if (fresh) for (const path of filesUnder(p.folder)) rmSync(join(p.folder, path));
  const h = withAuthor(host ?? newHost(), author);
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
  return said(0, ...head, ...openedLines(p, now.layout));
}

export async function xlsxSave(
  file: string,
  author: string | null,
  env: NodeJS.ProcessEnv,
  close: boolean,
  limit: Limit = limitOf(env),
): Promise<Said> {
  const s = withScratchNote(file, await saved(file, author, env, limit));
  if (!close || s.exit !== 0) return close ? closedAfter(file, s) : s;
  const p = pathsOf(file);
  const base = readBase(p);
  // A scratch file is no line a save writes.
  const left = (base === null ? [] : unsavedOf(p, base)).filter((path) => !isScratch(path));
  if (left.length === 0) return closedAfter(file, s);
  return said(
    1,
    s.text,
    `Not closed: ${p.folder}/ stays, since ${left.join(", ")} still ${left.length === 1 ? "holds" : "hold"} lines no save wrote: fix them and save again, or run ao close --discard to drop them.`,
  );
}

/** The renames a save made on their own first (renames-first.ts): what it sent, and the version it began from. */
interface Renamed {
  readonly sent: Sent;
  readonly before: XlsxBase["version"];
}

async function saved(
  file: string,
  author: string | null,
  env: NodeJS.ProcessEnv,
  limit: Limit,
  renamed: Renamed | null = null,
): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return said(2, `ao: no file ${p.file}`);
  const host = readHost(p);
  const base = readBase(p);
  if (host === null || base === null)
    return said(2, `ao: no folder for ${p.name}: run ao open first`);
  const changed = unsavedOf(p, base);
  if (changed.length === 0)
    return said(0, `Nothing to save: no file of ${p.folder}/ differs from ${p.name}.`);
  const seen = new Map(changed.map((path) => [path, nowText(p, path)] as const));
  const h = withAuthor(host, author);
  const started = performance.now();
  const now = laidOutNow(p, h);
  const layoutMs = performance.now() - started;
  if (typeof now === "string") return said(2, `ao: ${p.name} cannot be opened: ${now}`);
  if (now.version !== base.version) return said(1, CHANGED(p.name));
  const text = (path: string): string | null => nowText(p, path);
  const turn: Turn = { p, h, base, now: now.layout, env, limit, layoutMs };
  const first = renamed === null ? renamesFirst(now.layout, changed, text) : [];
  if (first.length > 0) {
    const kept = filesKept(first, changed, text);
    const t = await turned(turn, first);
    if (t.sent.refused.length + t.unsent.length > 0)
      return answered({ p, base, now: now.layout, changed, seen, notes: [] }, t.after, t.unsent, t.sent);
    writeLayout(p, t.after.version, t.after.layout, kept);
    return saved(file, author, env, limit, { sent: t.sent, before: base.version });
  }
  const collected = collectEdits(now.layout, changed, text);
  const s: Saving = { p, base, now: now.layout, changed, seen, notes: collected.notes };
  const was = renamed?.sent ?? { applied: [], refused: [], said: [], same: [] };
  // A save with no line left to write answers from the layout alone, with no engine and no turn.
  if (collected.edits.length === 0) return answered(s, now, collected.problems, was);
  const t = await turned(turn, collected.edits);
  if (renamed !== null) oneUndo(p, renamed.before);
  const sent = { ...t.sent, applied: [...was.applied, ...t.sent.applied] };
  return answered(s, t.after, [...collected.problems, ...t.unsent], sent);
}

/** The last two saves the folder can undo, a save's renames and its rest, as one from the version `before`. */
function oneUndo(p: Paths, before: XlsxBase["version"]): void {
  const undos = readUndos(p);
  const [renames, rest] = undos.slice(-2);
  if (renames?.before === before && rest?.before === renames.after)
    writeUndos(p, [...undos.slice(0, -2), { before, after: rest.after }]);
}

/** What a save's turn of the engine runs on. */
interface Turn {
  readonly p: Paths;
  readonly h: HostRecord;
  readonly base: XlsxBase;
  readonly now: WorkbookLayout;
  readonly env: NodeJS.ProcessEnv;
  readonly limit: Limit;
  readonly layoutMs: number;
}

/** The edits written in one turn of the workbook session, and the file laid out as it left it. */
async function turned(
  { p, h, base, now, env, limit, layoutMs }: Turn,
  edits: readonly SheetEdit[],
): Promise<{
  readonly sent: Sent;
  readonly unsent: readonly Problem[];
  readonly after: { readonly version: XlsxBase["version"]; readonly layout: WorkbookLayout };
}> {
  const ports = aoPorts(env, null, limit);
  try {
    const t = openSheetTurn(p, h, ports, limit);
    const first = now.model.sheets.find((x) => x.kind === "worksheet");
    const read = await t.s.read({ sheet: first?.name ?? "", rows: "1" }, t.call(), t.render);
    if (!("projection" in read))
      throw new Error(`the save could not read ${p.name}: ${read.reason.code}`);
    const calls = callsOf(now.model, edits);
    const draft = read.projection.header.draft;
    const within = await sendWithin(t, h.file, draft, calls, limit, layoutMs);
    const again = await sendAgain(t, h.file, now.model, edits, within.sent);
    const sent = await sendSetIn(t, h.file, now.model, again, limit);
    // The close keeps the version the folder was laid out from, which ao undo puts back.
    await t.close([base.version]);
    // The undo record goes with the write, before the read back.
    const wrote = t.door.onDisk().version;
    if (wrote !== base.version)
      writeUndos(p, [...readUndos(p), { before: base.version, after: wrote }]);
    const after = laidOutNow(p, h);
    if (typeof after === "string")
      throw new Error(`the save wrote ${p.name} so it reads no more: ${after}`);
    return { sent, unsent: within.unsent, after };
  } finally {
    await ports.close();
  }
}

/** What a save read before it wrote: the folder, its base, the layout it laid out again, and the agent's files. */
interface Saving {
  readonly p: Paths;
  readonly base: XlsxBase;
  readonly now: WorkbookLayout;
  readonly changed: readonly string[];
  readonly seen: ReadonlyMap<string, string | null>;
  readonly notes: readonly string[];
}

/** Whether each line of a kept file is a line of the agent's text. */
function ownLines(kept: string, wrote: string | null | undefined): boolean {
  const mine = new Set((wrote ?? "").split("\n"));
  return kept.replace(/\n$/u, "").split("\n").every((l) => mine.has(l));
}

/** The save's answer from the file as it left it: the folder laid out again, and the receipt. */
function answered(
  s: Saving,
  after: { readonly version: XlsxBase["version"]; readonly layout: WorkbookLayout },
  problems: readonly Problem[],
  sent: Sent,
): Said {
  const { p, base } = s;
  const moved = editedSince(p, base, s.seen);
  const kept = keptLines(p, s.now, after.layout, s.changed, problems, sent);
  const own = [...kept].filter(([path, text]) => ownLines(text, s.seen.get(path)));
  const asWritten = new Set(own.map(([path]) => path));
  if (moved.length === 0) writeLayout(p, after.version, after.layout, kept);
  const written = sent.applied.flatMap((a) => a.edits);
  const receipt = xlsxReceipt({
    name: p.name,
    problems,
    notes: [
      ...s.notes,
      ...wentInto(s.now, after.layout, written),
      ...filterShort(s.now.model, after.layout, written),
      ...marksSaid(p.file, s.now.model, after.layout.model),
      ...goneSheets(p.file, s.now.model, written),
    ],
    sent,
    before: s.now.model,
    after: after.layout.model,
    folders: {
      wrote: s.seen,
      now: (path) =>
        moved.length > 0 ? (s.seen.get(path) ?? undefined) : (kept.get(path) ?? after.layout.files.get(path)?.text),
      kept: new Set(kept.keys()),
    },
  });
  const all = sent.refused.length + problems.length === 0;
  return said(all ? 0 : 1, receipt, ...folderLines(base, after.layout, kept, asWritten, moved));
}

/**
 * What the save did with the folder: the files kept as written to fix, those laid out anew but for the lines not
 * written, kept as written to fix, and those laid out anew; or why it laid none out.
 */
function folderLines(
  base: XlsxBase,
  after: WorkbookLayout,
  kept: ReadonlyMap<string, string>,
  asWritten: ReadonlySet<string>,
  moved: readonly string[],
): string[] {
  if (moved.length > 0)
    return [
      `The folder was not laid out again, since ${moved.join(", ")} changed while the save ran: ao open lays it out from the saved file and names the edits it drops.`,
    ];
  const again = [...after.files.keys()].filter(
    (path) => after.files.get(path)?.text !== base.files[path] && !kept.has(path),
  );
  const whole = [...kept.keys()].filter((path) => asWritten.has(path));
  const mixed = [...kept.keys()].filter((path) => !asWritten.has(path));
  return [
    ...(whole.length === 0 ? [] : [`Kept as you wrote them, to fix: ${whole.join(", ")}.`]),
    ...(mixed.length === 0
      ? []
      : [
          `The lines not written are kept as you wrote them, to fix, and the rest laid out anew from the saved file, so read before you edit them again: ${mixed.join(", ")}.`,
        ]),
    ...(again.length === 0
      ? []
      : [
          `Laid out anew from the saved file, so read before you edit them again: ${again.join(", ")}.`,
        ]),
  ];
}

export function xlsxClose(file: string, discard: boolean): Said {
  const p = pathsOf(file);
  if (!existsSync(p.folder)) return nothingOpen(p);
  if (!folderThere(p)) return closeFolder(p);
  if (readHost(p) === null)
    return said(2, `ao: ${p.folder} holds no ao state: ao leaves it as it is`);
  const base = readBase(p);
  return closedUnless(p, discard || base === null ? [] : unsavedOf(p, base));
}

/**
 * The kept version a save went from, when the file on disk is still what that save wrote, whether or not the folder
 * was laid out from it (a save does not lay it out over edits made while it ran).
 */
async function lastBefore(p: Paths, host: HostRecord): Promise<Uint8Array | string> {
  const last = readUndos(p).at(-1);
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
  if (host === null) return said(2, `ao: no folder for ${p.name}: run ao open first`);
  const base = readBase(p);
  const edits = base === null ? [] : unsavedOf(p, base);
  const back = await lastBefore(p, host);
  if (typeof back === "string") return said(back.startsWith("Nothing") ? 0 : 1, back);
  await new DiskVersionDoor(p, host.file, null).putBack(back);
  writeUndos(p, readUndos(p).slice(0, -1));
  const open = await xlsxOpen(file, null, true);
  if (open.exit !== 0) return open;
  return said(
    0,
    `Undone: ${p.name} is back as it was before the last save, and the folder is laid out again from it: read a file again before you edit it.`,
    ...(edits.length === 0 ? [] : [`Your edits no save took, in ${edits.join(", ")}, are gone.`]),
  );
}
