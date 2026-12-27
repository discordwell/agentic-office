// ao's open and save. Each is one turn of the document's session. Open lays the folder out beside the file, or brings
// a folder laid out before up to the file: a file changed on disk comes in, and the agent's unsaved edits stay where
// the file's changes do not touch them, and are named where they do. Save is the folder method's save with the built
// closing, prints ao's receipt and lays the saved file out again; it refuses when the file changed on disk since the
// folder was laid out. With no edit there is nothing to save, and none runs. Close removes the folder, a working copy
// and not something a person keeps beside the file, unless it holds unsaved edits, and with it the agent's scratch files
// (scratch.ts); so does save --close, the last save of a request, once the save wrote every line. A folder the
// caller's shell is in stays, empty, and counts as closed.
import { existsSync, readdirSync, readFileSync, rmSync, type Dirent } from "node:fs";
import { basename, dirname, join } from "node:path";
import type { GuideForm, LineAt } from "@agentic-office/contracts/folder";
import {
  aoReceipt,
  leftOut,
  asideTyped,
  changedLines,
  citedIn,
  citesIn,
  doing,
  drawnLines,
  contentsByHand,
  handHeadings,
  insertionsOf,
  linesNow,
  LONG_SAVE_LINES,
  mostTaken,
  ownPending,
  progress,
  protectedSaid,
  provenBut,
  recounted,
  reviewCount,
  signedSaid,
  staleEquations,
  staleBoxes,
  staleHeaders,
  staleProperties,
  takeReceipt,
  trackedOutside,
  trackingSaid,
  uncheckedLines,
  writtenSo,
  withCites,
} from "@agentic-office/service/ao";
import { setAsides } from "@agentic-office/service/core";
import { inFolderOrder } from "@agentic-office/service/folder";
import type { CallId } from "@agentic-office/types";
import { aoHost } from "@agentic-office/host/host";
import { astrayMarksRead } from "./astray-marks.ts";
import { withAstray } from "./astray.ts";
import { contentsPass, showsContents } from "./contents.ts";
import { closeHeld } from "./hand-over.ts";
import { heldIn } from "./held-files.ts";
import { pagesKept } from "./kept-pages.ts";
import { undosKept } from "./kept-undo.ts";
import { givenKept } from "./given-file.ts";
import { laidPages } from "./laid-pages.ts";
import { goneLine, laidOutAgain, lostLines, mergeEdits, readAgain, textsNow, withFiles } from "./layout.ts";
import { noteLeft } from "./left.ts";
import { leftUntrue, wordFound, wordUntrue } from "./left-untrue.ts";
import { overEmptyLine } from "./first-line.ts";
import { headerLinesPlaced } from "./header-lines.ts";
import { pointlessLeft } from "./pointless-left.ts";
import { statesLeft } from "./states-left.ts";
import { faultsIn, keepFaults } from "./still-faults.ts";
import { limitOf, notLaidOut, type Limit } from "./limit.ts";
import { footOfSave, footPass } from "./new-foot.ts";
import { anchorsMeant, withAnchorsRead } from "./made-up-anchors.ts";
import { languageOfSave, languageSaid } from "./new-language.ts";
import { ownFilesRead } from "./own-files.ts";
import { wordRowsRead } from "./word-rows.ts";
import { wordLooksRead } from "./word-looks.ts";
import { pageSignsRead } from "./page-signs.ts";
import { wordSignsRead } from "./word-signs.ts";
import { paperOfSave, paperSaid } from "./new-paper.ts";
import type { Opened } from "./open-print.ts";
import { pageChangeSplits } from "./page-change.ts";
import { folderLines } from "./page-lines.ts";
import { endsKept, hadMarks, keepEnds, marksSaid, marksWritten, openLimit } from "./page-marks.ts";
import { pagesOpened, pagesSaid } from "./page-news.ts";
import { offStopNotes } from "./footer-stops.ts";
import { drawnLeft } from "./drawn-left.ts";
import { brokenLeft, savedBroken } from "./narrow-columns.ts";
import { savedWide, wideIn, wideLeft } from "./wide-tables.ts";
import { pageCountPass } from "./page-count.ts";
import { putBack } from "./put-back.ts";
import { unsourcedInWord } from "./dates-given.ts";
import { addedLines, unsourcedSection } from "./dates-said.ts";
import { folderText } from "@agentic-office/host/page-marks";
import { AO_AUTHOR, asking, newHost, openTurn, unsaved, type Turn } from "@agentic-office/host/session";
import {
  forgetLayout,
  keepTables,
  pathsOf,
  readHost,
  readUndos,
  writeUndos,
  type HostRecord,
  type Paths,
} from "@agentic-office/host/state";
import { dateNow } from "@agentic-office/host/sidecar";
import { filesUnder } from "@agentic-office/host/store";
import { cameFrom, removedAll } from "./shell-folder.ts";
import { withReadAsBefore } from "./read-as-before.ts";
import { takenFile, takesIn, type Turned } from "./take.ts";
import { turnedAgain, turnedBeside } from "./turned-beside.ts";
import { withHeld, withLinesNow } from "./not-written.ts";
import { typedRules } from "./typed-rules.ts";
import { unitSpaceLine } from "./unit-space.ts";
import { versionWritten } from "./versions.ts";
import { wrongDayLine } from "./wrong-weekday.ts";
import { scratchEnd } from "./scratch.ts";
import { listed } from "./scratch-files.ts";
import { wordOpened } from "./word-opened.ts";
import { isScratch, withScratchNote } from "./working.ts";

/** What a command prints, and its exit code: 0 done or nothing to do, 1 the save refused, 2 usage or cannot open. */
export interface Said {
  readonly exit: 0 | 1 | 2;
  readonly text: string;
  /** The PNG files the command drew, which an MCP answer carries as images. */
  readonly drawn?: Drawings;
  /** What the text prints of each file the command opened (open-print.ts). */
  readonly opened?: readonly Opened[];
}

/** `paths` in the order the text names them; `read`: the text's words that ask for them to be read, or "". */
export interface Drawings {
  readonly paths: readonly string[];
  readonly read: string;
}

/** What --track, --author and --guide asked; the host record keeps each for the commands after. */
export interface Asked {
  readonly track: boolean;
  readonly author: string | null;
  /** The guide's form an open or a new asks for (guide-asked.ts); absent: the folder's own stays. */
  readonly guide?: GuideForm;
}

/** Nothing asked: what an MCP client's open and save ask, and an open that lays a folder out again. */
export const NOT_ASKED: Asked = { track: false, author: null };

const said = (exit: Said["exit"], ...lines: string[]): Said => ({ exit, text: lines.join("\n") });

export const withAsked = (h: HostRecord, a: Asked): HostRecord => ({
  ...h,
  track: h.track || a.track,
  author: a.author ?? h.author,
  ...(a.guide === undefined ? {} : { guide: a.guide }),
});

/** Why the file cannot be opened, or null when it can. */
function cannotOpen(p: Paths): string | null {
  if (!existsSync(p.file)) return `ao: no file ${p.file}`;
  if (!/\.docx$/iu.test(p.name))
    return `ao: ${p.name} is not a Word file (.docx), a workbook (.xlsx), a deck (.pptx) or a PDF: ao open lays out those`;
  return null;
}

/**
 * README.md as this turn laid it out, written where the folder's copy differs: --track given now turns the guide's
 * tracked lines on. True when written, so the command hands the guide over; a save's own layout rewrites it unsaid.
 */
function guideAgain(p: Paths, t: Turn): boolean {
  const guide = t.base.get("README.md");
  const at = join(p.folder, "README.md");
  if (guide === undefined || (existsSync(at) && readFileSync(at, "utf8") === guide)) return false;
  t.store.rewrite(new Map([["README.md", guide]]));
  return true;
}

/** --fresh: the folder's laid-out files go, or the whole folder when it holds no ao state, so open lays it out anew. */
export function cleared(p: Paths, host: HostRecord | null): void {
  if (host === null) rmSync(p.folder, { recursive: true, force: true });
  else for (const path of filesUnder(p.folder)) rmSync(join(p.folder, path));
}

/** Where a call's layouts find their programs, and its limit. */
export interface Calls {
  readonly env: NodeJS.ProcessEnv;
  readonly limit: Limit;
}

/** The marks of where the pages end put into the folder as it now is; `edited`: it holds edits no save took. */
async function pagesMarked(p: Paths, laying: Calls | null, edited = false): Promise<void> {
  if (laying !== null) await pagesOpened(p, edited ? null : textsNow(p), laying.env, laying.limit);
  marksWritten(p);
}

/**
 * `fresh`: the folder laid out anew, edits no save took dropped. `calls`: the pages are laid out too, beside the
 * folder, and waited for a few seconds, so that its body shows where each ends.
 */
export async function aoOpen(
  file: string,
  asked: Asked = NOT_ASKED,
  fresh = false,
  calls: Calls | null = null,
): Promise<Said> {
  const p = pathsOf(file);
  const why = cannotOpen(p);
  if (why !== null) return said(2, why);
  if (fresh) {
    cleared(p, readHost(p));
    forgetLayout(p);
  }
  const host = readHost(p);
  if (host === null && folderThere(p))
    return said(
      2,
      `ao: ${p.folder} is there and holds no ao state: move it away, or run ao open --fresh`,
    );
  const laying = calls === null ? null : { env: calls.env, limit: openLimit(calls.limit) };
  if (laying !== null && endsKept(p) === null && pagesKept(p, laying.env) === null)
    void laidPages(p, new Uint8Array(readFileSync(p.file)), laying.env, laying.limit);
  const t = await openTurn(p, withAsked(host ?? newHost(), asked));
  if (t.laidOut === null) {
    await t.close();
    await pagesMarked(p, laying);
    return wordOpened(p);
  }
  if (filesUnder(p.folder).length === 0) t.store.rewrite(t.base);
  const edits = await unsaved(t);
  if (t.door.onDisk().version !== t.laidOut) {
    const brought = await broughtUp(p, t, edits);
    await pagesMarked(p, laying, edits.length > 0);
    return wordOpened(p, ...brought);
  }
  guideAgain(p, t);
  await t.close();
  await pagesMarked(p, laying, edits.length > 0);
  return wordOpened(
    p,
    fresh
      ? `The folder was laid out anew from ${p.name}; edits no save took are gone.`
      : edits.length === 0
        ? `${p.name} has not changed since the folder was laid out.`
        : `${p.folder}/ holds edits no save took: ${edits.join(", ")}. ${p.name} has not changed since.`,
  );
}

/**
 * Where edits are tracked, the file's changes since the folder's version, written on the file as the agent's tracked
 * changes before the session follows it; the words that say so. Not a version ao kept, which ao undo puts back, nor a
 * newer version from a host's store, which another person wrote.
 */
async function trackedSince(p: Paths, t: Turn): Promise<string[]> {
  const outside = t.door.onDisk().via === "person" && aoHost().store(p.file) === null;
  if (!t.tracked || t.laidOut === null || !outside) return [];
  const saved = (await t.door.read(t.file, t.laidOut)).bytes;
  const now = trackedOutside(saved, new Uint8Array(readFileSync(p.file)), await t.stamp());
  if (now.k === "tracked") await t.door.putBack(now.bytes);
  return [...now.said];
}

/** The folder laid out from the file as it is now, the agent's `edits` laid onto it: which files hold them, and which edits not. */
export async function followed(
  p: Paths,
  t: Turn,
  edits: readonly string[],
): Promise<
  ReturnType<typeof mergeEdits> & Pick<Awaited<ReturnType<typeof laidOutAgain>>, "gone" | "fresh">
> {
  const agent = new Map((await t.store.read(t.file)).map((f) => [f.path, f.text] as const));
  t.door.release();
  await t.folder.sync();
  await t.close();
  const { fresh, gone } = await laidOutAgain(p, new Set(), new Set(t.base.keys()));
  return { ...mergeEdits(p, edits, { base: t.base, agent, fresh }), gone, fresh };
}

/**
 * The file's changes since the folder was laid out: the session follows the file, the folder is laid out fresh from
 * it, and the agent's edits are merged onto that layout where the file's changes do not overlap them.
 */
async function broughtUp(p: Paths, t: Turn, edits: readonly string[]): Promise<string[]> {
  const tracked = await trackedSince(p, t);
  const { held, lost, gone, fresh } = await followed(p, t, edits);
  const kept = held.length === 0 ? "" : `, with your unsaved edits in ${held.join(", ")}`;
  return [
    `${p.name} changed on disk since the folder was laid out: the folder now holds the file as it is${kept}.`,
    ...goneLine(gone, [...fresh.keys()]),
    ...tracked,
    ...lostLines(lost),
  ];
}

/** The line that starts with an anchor, in the folder's files as they are now. */
const lineOfAnchor =
  (p: Paths) =>
  (anchor: string): LineAt | null => {
    for (const file of filesUnder(p.folder)) {
      const k = readFileSync(join(p.folder, file), "utf8")
        .split("\n")
        .findIndex((l) => l.startsWith(`{${anchor}}`));
      if (k >= 0) return { file, line: k + 1 };
    }
    return null;
  };

/**
 * The line that starts with an anchor in a folder's files given by path, as the turn's base holds them; for a cell's
 * paragraph the row's line that has it.
 */
const lineIn =
  (files: ReadonlyMap<string, string>) =>
  (anchor: string): LineAt | null => {
    const inRow = new RegExp(`^\\s*\\{\\w+\\} .*[|¶] \\{${anchor}\\}`, "u");
    for (const has of [(l: string) => l.startsWith(`{${anchor}}`), (l: string) => inRow.test(l)])
      for (const [file, text] of files) {
        const k = text.split("\n").findIndex(has);
        if (k >= 0) return { file, line: k + 1 };
      }
    return null;
  };

/** A close of a file with no folder: the pages a look drew beside it removed, else nothing to close. */
export const nothingOpen = (p: Paths): Said =>
  existsSync(`${p.file}.pages`)
    ? closeFolder(p)
    : said(0, `Nothing to close: ${p.name} has no folder.`);

/** Whether the folder is there: one a close left empty for the shell inside it (removedAround) is closed. */
export const folderThere = (p: Paths): boolean =>
  existsSync(p.folder) &&
  readdirSync(p.folder, { recursive: true, withFileTypes: true }).some((e) => !e.isDirectory());

/**
 * The line a close adds while other files of the closed file's folder are still open: each whose `.ao` folder holds
 * files, or whose pages a look drew, by name. A file opened only to read is the one left behind, its folder beside
 * the person's files; the close never closes another file itself. null when none is open, as far as ao may read.
 */
function stillOpen(p: Paths): string | null {
  const dir = dirname(p.file);
  const open = new Map<string, boolean>();
  let beside: Dirent[];
  try {
    beside = readdirSync(dir, { withFileTypes: true });
  } catch {
    return null;
  }
  for (const e of beside) {
    const m = /^(.+)\.(ao|pages)$/u.exec(e.name);
    const name = m?.[1];
    if (!e.isDirectory() || name === undefined || name === basename(p.file)) continue;
    if (!existsSync(join(dir, name)) || listed(join(dir, e.name)).length === 0) continue;
    open.set(name, m?.[2] === "ao" || open.get(name) === true);
  }
  if (open.size === 0) return null;
  const names = [...open]
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([name, folder]) => `"${name}"${folder ? "" : " (its drawn pages)"}`);
  return `Still open in this folder: ${names.join(", ")}: ao close ${names.length === 1 ? "it" : "each"} once its work is done.`;
}

/** The folder and the pages ao drew beside it removed, after the scratch files are ended (scratch.ts). */
export function closeFolder(p: Paths): Said {
  const others = stillOpen(p);
  const scratch = scratchEnd(p, others !== null);
  if (scratch.stops !== null) return said(1, scratch.stops);
  const there = [p.folder, `${p.file}.pages`].filter((dir) => existsSync(dir));
  const undo = undosKept(p);
  givenKept(p);
  const { inside, stuck } = removedAll(there);
  if (stuck.length > 0)
    return said(
      1,
      ...scratch.said,
      `Not closed: ${stuck.map((d) => `${d}/`).join(" and ")} cannot be removed${stuck.length < there.length ? `; ${there.filter((d) => !stuck.includes(d)).join(" and ")}/ is` : ""}. Run chmod -R u+rwX ${stuck.map((d) => `"${d}"`).join(" ")}, then ao close "${basename(p.file)}" again.`,
    );
  const what = there.length === 1 ? `${there[0] ?? ""}/ is` : `${there.join("/ and ")}/ are`;
  const came = inside ? null : cameFrom([...there, ...scratch.gone], dirname(p.file));
  const beside = [...undo, ...scratch.said, ...(others === null ? [] : [others])];
  return said(
    0,
    // The cd to write is the last line, so an answer cut to its tail keeps it.
    ...(inside
      ? [
          ...beside,
          `Closed: ${what} removed, but for the folder your shell is in, which stays, empty, since a shell whose folder is gone fails its next command: run cd "${dirname(p.file)}" && ao close "${basename(p.file)}" to remove it too.`,
        ]
      : [`Closed: ${what} removed.`, ...beside, ...(came === null ? [] : [came])]),
  );
}

/**
 * A close's answer: refused while the folder holds edits no save took, scratch files apart, as a save never takes
 * them, and once while the file has faults the session's saves left in it (hand-over.ts); else the folder closed.
 */
export async function closedUnless(p: Paths, edits: readonly string[], env: NodeJS.ProcessEnv): Promise<Said> {
  const left = edits.filter((path) => !isScratch(path));
  if (left.length === 0) return (await closeHeld(p, env)) ?? closeFolder(p);
  return said(
    1,
    `Not closed: ${p.folder}/ holds edits no save took: ${left.join(", ")}. Run ao save first, or ao close --discard to drop them.`,
  );
}

/**
 * A save's answer with --close: the folder removed when the save wrote every line or had none to write, else kept, as
 * it is, once, for the faults the session's saves left in the file.
 */
export async function closedAfter(file: string, s: Said, env: NodeJS.ProcessEnv): Promise<Said> {
  if (s.exit === 2) return s;
  const p = pathsOf(file);
  const last: Said =
    s.exit === 0
      ? ((await closeHeld(p, env, s.text)) ?? closeFolder(p))
      : said(1, `Not closed: ${p.folder}/ stays, since this save did not write every line.`);
  const drawn = last.drawn === undefined ? {} : { drawn: last.drawn };
  return { ...s, exit: s.exit === 0 ? last.exit : s.exit, text: `${s.text}\n${last.text}`, ...drawn };
}

/**
 * The folder's save. Where a host supplies citations, the save reads the body without the markers the agent wrote,
 * and each marker's words then get their citation in the draft the turn's close commits. `over`: files it reads in
 * place of the folder's, the turned ↳ lines it holds as the base has them (turned-beside.ts).
 */
async function folderSaved(
  t: Turn,
  now: ReadonlyMap<string, string>,
  call: CallId,
  over: ReadonlyMap<string, string>,
) {
  const cites = aoHost().citations();
  const read = cites === null ? null : citesIn(t.base, new Map([...now, ...over]));
  if (read !== null || over.size > 0) t.store.over(new Map([...over, ...(read?.texts ?? [])]));
  let result;
  try {
    result = await t.folder.save({ outcome: "edited" }, call);
  } finally {
    t.store.over(null);
  }
  if (read === null || cites === null || result.outcome === "refused")
    return { result, cited: [], kept: [] };
  let n = 0;
  const next = (): CallId => `${call}:cite-${++n}` as CallId;
  const cited = await citedIn(t.doc, t.file, read, (asks) => cites.cite(asks), next);
  return { result, cited, kept: read.kept };
}

/**
 * A save whose only edits make comments their changes, or other authors' pending changes their comments (take.ts),
 * written as a version of its own under each author's name and date, and the folder laid out again; nothing written,
 * the folder too, when one cannot be made or written.
 */
async function tookSaved(file: string, t: Turn, asks: Turned, author: string): Promise<Said> {
  const p = pathsOf(file);
  const took = takenFile(p.file, asks, { author, date: dateNow() });
  if (!took.ok) {
    await t.close();
    return said(
      1,
      `Not saved: ${took.why}. Nothing was written, and the folder is as you left it.`,
    );
  }
  await t.close();
  const failed = await versionWritten(file, took.bytes, "Not saved");
  if (failed !== null) return failed;
  // The turned lines are done once the file holds their changes: the folder goes back to its base, then is laid out.
  t.store.rewrite(t.base);
  return openedAfter(file, takeReceipt(p.name, took.taken, took.left), [...t.base.keys()]);
}

/**
 * The answer of a command that wrote the file beside the core's save: its receipt, the files of the folder `before`
 * that the file's new layout lacks, and the folder as an open hands it over.
 */
export async function openedAfter(
  file: string,
  receipt: string,
  before: readonly string[],
): Promise<Said> {
  const p = pathsOf(file);
  const open = await aoOpen(file);
  if (open.exit !== 0) return open;
  const now = filesUnder(p.folder);
  const gone = before.filter((path) => !now.includes(path));
  const lines = open.text.split("\n");
  const at = lines.findIndex((l) => l.startsWith(`${p.folder}/ holds the document`));
  return said(0, receipt, ...goneLine(gone, now), "", ...lines.slice(Math.max(at, 0)));
}

export async function aoSave(
  file: string,
  asked: Asked = NOT_ASKED,
  close = false,
  env: NodeJS.ProcessEnv = process.env,
  limit: Limit = limitOf(env),
): Promise<Said> {
  const s = withScratchNote(file, withAstray(file, await saved(file, asked, env, limit)));
  return close ? closedAfter(file, s, env) : s;
}

async function saved(
  file: string,
  asked: Asked,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<Said> {
  const p = pathsOf(file);
  const why = cannotOpen(p);
  if (why !== null) return said(2, why);
  const host = readHost(p);
  if (host === null || filesUnder(p.folder).length === 0)
    return said(2, `ao: no folder for ${p.name}: run ao open first`);
  const t = await openTurn(p, withAsked(host, asked));
  const guide = guideAgain(p, t) ? ["README.md"] : [];
  const own = [...ownFilesRead(p, t.base), ...astrayMarksRead(p, t.base), ...wordSignsRead(p, t.base), ...pageSignsRead(p, t.base), ...wordLooksRead(p, t.base), ...wordRowsRead(p, t.base)];
  const edits = await unsaved(t);
  const moved = t.door.onDisk().version !== t.laidOut;
  if (edits.length === 0) {
    const nothing = `Nothing to save: no file of ${p.folder}/ differs from ${p.name}.`;
    if (moved) return said(0, nothing, ...(await broughtUp(p, t, [])));
    await t.close();
    return said(0, nothing, ...readAgain(guide));
  }
  if (moved) {
    await t.close();
    return said(
      1,
      `Not saved: ${p.name} changed on disk since the folder was laid out, and nothing was written. Run ao open on it to bring those changes into the folder; your edits stay.`,
    );
  }
  t.door.release();
  const before = t.door.onDisk().version;
  const was = new Uint8Array(readFileSync(p.file));
  const seed = t.door.seed()?.bytes ?? null;
  const typed = new Map((await t.store.read(t.file)).map((f) => [f.path, f.text] as const));
  const anchors = anchorsMeant(t.base, typed, (path) => t.store.mayChange(path));
  const now = new Map([...typed, ...anchors.over]);
  const asides = setAsides(was);
  const asks = takesIn(t.base, now, (path) => t.store.mayChange(path), asides, t.folder.pendingUnder);
  if (asks !== null) return tookSaved(file, t, asks, withAsked(host, asked).author);
  const beside = turnedBeside(t.base, now, (path) => t.store.mayChange(path));
  if (beside.refused.length > 0) {
    await t.close();
    const not = `Not saved: nothing was written to ${p.name}, and your files are as you left them.`;
    return said(1, not, ...own, ...beside.refused.map((r) => `- ${r}`));
  }
  const first = overEmptyLine(t.base, new Map([...now, ...beside.over]));
  const heads = headerLinesPlaced(t.base, now);
  const read = new Map([...now, ...beside.over, ...first, ...heads]);
  const paper = paperOfSave(p, t.base, read);
  const language = languageOfSave(p, t.base, read);
  const foot = footOfSave(p, t.base, read);
  const over = new Map([...anchors.over, ...beside.over, ...first, ...heads, ...(paper?.over ?? []), ...(language?.over ?? []), ...(foot?.over ?? [])]);
  const lines = changedLines(t.base, now);
  if (lines > LONG_SAVE_LINES)
    progress(
      `Saving ${lines} changed lines into ${p.name}: a save this large can take a minute or more; its receipt follows.`,
    );
  doing((s) => `${s} s: ${p.name} is being saved.`);
  const call = `ao-save-${host.turns + 1}` as CallId;
  const { result, cited, kept } = await folderSaved(t, now, call, over);
  const [made] = t.folder.reports();
  // A partial save's file is written as its turn closes, so the version it wrote is known only after.
  const closed = await t.close([before]);
  const after = t.door.onDisk().version;
  if (after !== before) writeUndos(p, [...readUndos(p), { before, after }]);
  if (made === undefined) throw new Error(`the save of ${p.name} gave no report`);
  const report = after === before ? made : writtenSo(made, insertionsOf(was), insertionsOf(new Uint8Array(readFileSync(p.file))));
  if (after !== before && report.outcome !== "refused") keepTables(p, report.kept ?? [], after);
  // The file's own checks run as the turn closes: changes they refuse are not written, though the save made them.
  if (closed.documents.some((d) => d.applied === "failed_checks")) {
    putBack(p, t, typed);
    marksWritten(p);
    return said(1, notWrittenAtClose(p.name), ...own, ...readAgain(guide));
  }
  const unchecked = closed.unconfirmed ?? [];
  // Laid out beside the receipt and the folder, as the converter is a program of its own; a table of contents is
  // brought to the headings first.
  if (after !== before && !showsContents(t.base))
    void laidPages(p, new Uint8Array(readFileSync(p.file)), env, limit);
  const splits =
    after === before ? [] : await pageChangeSplits(p, was, t.base, lineOfAnchor(p), env, limit);
  const bytes = after === before ? null : new Uint8Array(readFileSync(p.file));
  const wideNow = wideIn(bytes);
  const wide =
    bytes === null
      ? []
      : [
          ...savedWide(was, wideNow, folderLines(p.folder), lineOfAnchor(p)),
          ...savedBroken(was, wideNow, folderLines(p.folder), lineOfAnchor(p)),
          ...offStopNotes(was, bytes, p.folder).map((l) => `- note: ${l}`),
        ];
  const dates =
    result.outcome === "refused"
      ? []
      : unsourcedInWord(
          addedLines(t.base, now),
          { file: p.file, was, seed, base: t.base, self: withAsked(host, asked).author },
          env,
        );
  const wrongDays =
    result.outcome === "refused" ? [] : wrongDayLine(addedLines(t.base, now), t.base.values());
  const units =
    result.outcome === "refused" ? [] : unitSpaceLine(addedLines(t.base, now), t.base, now);
  const texts = textsNow(p);
  const review = bytes === null ? null : reviewCount(bytes);
  const saidLines = [
    withAnchorsRead(
      aoReceipt(
        p.name,
        report,
        lineOfAnchor(p),
        lineIn(t.base),
        review,
        linesNow(texts),
        ownPending(t.base, texts, t.tracked),
      ),
      anchors.said,
    ),
    ...unsourcedSection(dates),
    ...wrongDays,
    ...units,
    ...(report.outcome === "refused" ? [] : staleProperties(t.base, now, report)),
    ...(report.outcome === "refused" ? [] : staleBoxes(t.base, now, report)),
    ...(report.outcome === "refused" ? [] : staleHeaders(t.base, now, report)),
    ...uncheckedLines(unchecked, lineOfAnchor(p)),
    ...drawnLines(closed.documents[0]?.card.drawn, lineOfAnchor(p)),
    ...wide,
    ...splits,
    ...(result.outcome === "refused" ? [] : typedRules(t.base, now)),
    ...(result.outcome === "refused" ? [] : handHeadings(t.base, now)),
    ...(result.outcome === "refused" ? [] : staleEquations(t.base, now)),
    ...(result.outcome === "refused" ? [] : asideTyped(t.base, now, asides, linesNow(texts))),
    ...(mostTaken(t.base, now)
      ? [
          `This save takes out most of the body. A new document in this one's look, with this file left as it is, is made by ao new "<new>.docx" --like "${p.name}".`,
        ]
      : []),
  ].join("\n");
  const changes = report.outcome === "refused" ? 0 : report.changes;
  const receipt = withCites(p.name, saidLines, changes, cited, kept);
  if (result.outcome === "refused") return said(1, receipt, ...own, ...readAgain(guide));
  const held =
    result.outcome === "partial" ? heldIn(result.problems, report, lineIn(t.base)) : new Set<string>();
  const lay = (since?: ReadonlyMap<string, string>) =>
    laidOutAgain(p, held, new Set(t.base.keys()), since);
  // What is typed over a table of contents asks for its lines as the headings have them, with no other change too.
  const listed = after !== before || result.notes.some((n) => n.note === "contents_typed");
  const { laid, line, wrote } =
    !listed || !showsContents(t.base)
      ? { laid: await lay(), line: null, wrote: null }
      : await contentsPass(p, { version: before, bytes: was, base: t.base }, lay, env, limit);
  const counted =
    after === before
      ? { laid: null, line: null }
      : await pageCountPass(p, { version: before, bytes: was }, t.base, lay, env, limit);
  const footed =
    after === before || held.size > 0
      ? { laid: null, line: null }
      : await footPass(p, foot, before, lay, env, limit);
  const layouts = [laid, counted.laid, footed.laid].filter((l) => l !== null);
  const { dropped, gone } = layouts.at(-1) ?? laid;
  const written = [...new Set(layouts.flatMap((l) => l.written))].sort(inFolderOrder);
  const lost = layouts.flatMap((l) => l.lost);
  const pages =
    after === before
      ? null
      : await pagesSaid(p, { before, after: t.door.onDisk().version, base: t.base, seed }, splits, env, limit);
  const unmarked = !hadMarks(p);
  const ends = pages?.ends ?? null;
  const shifted = ends === null ? marksWritten(p) : keepEnds(p, ends);
  const turned = turnedAgain(p.folder, beside.held);
  const end = textsNow(p);
  if (after !== before) noteLeft(p);
  const untrue =
    after === before
      ? null
      : leftUntrue(
          p,
          { version: before, found: () => wordFound(t.base, was) },
          env,
          wordUntrue(p, end, receipt, t.base),
        );
  if (after !== before) {
    const [notes, stood, lines] = [report.outcome === "refused" ? [] : report.notes, faultsIn(p), textsNow(p)];
    keepFaults(
      p,
      [
        ...(untrue?.faults ?? []),
        ...(pages?.faults ?? []),
        ...statesLeft(notes, stood, lines),
        ...pointlessLeft(notes, stood, lines, lineOfAnchor(p)),
        ...drawnLeft(closed.documents[0]?.card, stood, lineOfAnchor(p)),
        ...wideLeft(seed, wideNow, folderLines(p.folder), lineOfAnchor(p)),
        ...brokenLeft(seed, wideNow, folderLines(p.folder), lineOfAnchor(p)),
      ],
      env,
    );
  }
  const ok =
    turned.length === 0 &&
    unchecked.length === 0 &&
    kept.length === 0 &&
    cited.every((c) => c.k === "cited") &&
    !leftOut(report, lineOfAnchor(p)) &&
    (result.outcome === "applied" ? result.finish.accepted : result.problems.length === 0);
  const counts = wrote !== null ? recounted(receipt, review, reviewCount(new Uint8Array(readFileSync(p.file)))) : receipt;
  const files = withFiles(
    withReadAsBefore(
      withHeld(withLinesNow(provenBut(counts, { count: counted.laid !== null, contents: wrote }), texts, end), turned),
      t.base,
      now,
      end,
    ),
    gone,
    filesUnder(p.folder),
  );
  return said(
    ok ? 0 : 1,
    files.receipt,
    ...own,
    ...(bytes === null ? [] : protectedSaid(was, bytes)),
    ...(bytes === null ? [] : signedSaid(was, bytes, withAsked(host, asked).author, AO_AUTHOR)),
    ...(bytes === null ? [] : trackingSaid(was, bytes, withAsked(host, asked).author)),
    ...(after === before ? [] : [...paperSaid(p, paper), ...languageSaid(p, language)]),
    ...(line === null ? [] : [line]),
    ...(counted.line === null ? [] : [counted.line]),
    ...(footed.line === null ? [] : [footed.line]),
    ...(after === before ? [] : contentsByHand(t.base, end)),
    ...lostLines(lost),
    ...(pages?.lines ?? []),
    ...(pages === null || ends !== null ? [] : notLaidOut(p.file, limit)),
    ...(untrue?.lines ?? []),
    ...(unmarked ? marksSaid(p) : []),
    ...readAgain([...new Set([...guide, ...[...written, ...shifted].sort(inFolderOrder)])]),
    ...files.rest,
    ...(dropped.length === 0
      ? []
      : [
          `Removed, as the folder now holds the body in other files: ${dropped.join(", ")}. Write the lines not written above again in the files that hold them now.`,
        ]),
  );
}

/** A save whose changes the file's own checks refused as its turn closed: nothing was written, and nothing laid out. */
const notWrittenAtClose = (name: string): string =>
  `Not saved: nothing was written to ${name}, and your files are as you left them. Once made, this save's changes broke the file's own structure, so the file was kept as it was. Save them in smaller parts to find the lines that do it, and leave those lines as the file has them.`;

/** Removes the folder, unless a file in it holds an edit no save took or is not one ao laid out; --discard: anyway. */
export async function aoClose(
  file: string,
  discard: boolean,
  env: NodeJS.ProcessEnv = process.env,
): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.folder)) return nothingOpen(p);
  if (!folderThere(p)) return closeFolder(p);
  const host = readHost(p);
  if (host === null) return said(2, `ao: ${p.folder} holds no ao state: ao leaves it as it is`);
  if (!discard) {
    const why = cannotOpen(p);
    if (why !== null) return said(2, why);
    return closedUnless(p, await wordEdits(p, host), env);
  }
  return closeFolder(p);
}

/** The files of a Word file's folder that hold edits no save took, and those ao did not lay out. */
export async function wordEdits(p: Paths, host: HostRecord): Promise<string[]> {
  const t = await openTurn(p, host);
  const added = filesUnder(p.folder).filter((path) => !t.base.has(path));
  const edits = [...(await asking(t)), ...added];
  await t.close();
  return edits;
}
