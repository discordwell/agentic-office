// ao open, save and close on a PDF, each one turn of the file's session. Open lays the folder out and prints its
// guide and, when short, fields.md and notes.md; again on an unchanged file it keeps the agent's edits, and on a file
// a person changed it lays the file out anew with the agent's field edits carried over where the person left that
// field as it was. Save writes the changed lines, prints the receipt and lays the folder out again, with each line it
// did not write kept as the agent wrote it; it refuses when the file changed since the layout. With --close it draws
// no pages, and the folder goes once every line is written.
import { existsSync, rmSync } from "node:fs";
import { doing } from "@agentic-office/service/ao";
import { fieldsDiff, notesDiff, type Brought, type Ink } from "@agentic-office/service/ao/pdf";
import { limitOf, undrawn, type Limit } from "../limit.ts";
import { foldersOf } from "../named-file.ts";
import { aoPorts } from "../ports.ts";
import { DiskVersionDoor } from "@agentic-office/host/door";
import { aoHost } from "@agentic-office/host/host";
import { newHost } from "@agentic-office/host/session";
import { cachedConverter } from "@agentic-office/service/render";
import {
  pathsOf,
  readHost,
  readUndos,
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
  withAsked,
  type Asked,
  type Said,
} from "../verbs.ts";
import { notBeside } from "../dates-given.ts";
import { unsourcedDates, unsourcedSection } from "../dates-said.ts";
import { libreOffice } from "../drawer.ts";
import { faultsIn, keepFaults } from "../still-faults.ts";
import { withStrays } from "../astray.ts";
import { withScratchNote } from "../working.ts";
import { openPdfTurn, PdfUnreadable, wholeProjection, type PdfTurn } from "./engine.ts";
import {
  broughtOf,
  isPage,
  folderText,
  laidStamps,
  layoutOf,
  readBase,
  unsavedOf,
  writeLayout,
  type Layout,
  type PdfBase,
} from "./folder.ts";
import { pdfLeft } from "./left-faults.ts";
import { pdfUntrue } from "./left-untrue.ts";
import { carriedOver, drawnLines, keptLines, pdfOpened } from "./lines.ts";
import { drawPages } from "./look.ts";
import { pagesThereLines } from "../picture-shows.ts";
import { pageInk } from "./page-order.ts";
import { pagesNow } from "./pages-now.ts";
import { broughtAfter, pageOrderNow, pagesSaved, pagesTurn, toSend } from "./page-save.ts";
import { pdfReceipt } from "./receipt.ts";
import { noteAuthor } from "../typed.ts";
import { triedAdvice } from "./printed-marks.ts";
import { sendFills, sendNotes, sendStamps } from "./send.ts";
import { wroteAt } from "./sent-lines.ts";
import { standIns, type StandIns } from "./stand-ins.ts";
import { unshownLeft, unshownLines } from "./unshown.ts";
import { saveRunning } from "./running-save.ts";
import { ownLinesBack, saveWords, wordsAsked } from "./words-save.ts";
import { wrongDayLine } from "@agentic-office/service/ao/found";

const said = (exit: Said["exit"], ...lines: string[]): Said => ({ exit, text: lines.join("\n") });
const withAuthor = (h: HostRecord, author: string | null): HostRecord => ({
  ...h,
  author: author ?? h.author,
});

/** A file of at most this many pages is drawn at each open and save, so a look at it is one read. */
const DRAWN = 4;

/**
 * The lines that name the pages drawn into `<file>.pages/` when the file has at most DRAWN of them, and those time ran
 * out for; none otherwise. Its turn is closed: no call waits behind a drawing the limit left behind.
 */
async function drawnBy(t: PdfTurn, p: Paths, pageCount: number, limit: Limit, stand: () => StandIns): Promise<string[]> {
  if (pageCount > DRAWN) return [];
  const lent = stand();
  const d = await drawPages(t, `${p.file}.pages`, pageCount, limit, undefined, undefined, lent);
  if (typeof d === "string") return [];
  return [
    ...drawnLines(d.paths),
    ...lent.said(),
    ...(await unshownLines(p, Array.from({ length: pageCount }, (_, k) => k + 1))),
    ...pagesThereLines(d.before, `${p.file}.pages`),
    ...(d.late.length === 0 ? [] : [undrawn("page", d.late, p.file, limit)]),
  ];
}

/**
 * The file laid out as it is on disk now, from the projection whole, and its pages drawn when few. `from`: where each
 * page was brought from, for the version `from.version` of the file; a file not of that version has none.
 */
async function laidOut(
  p: Paths,
  host: HostRecord,
  env: NodeJS.ProcessEnv,
  limit: Limit,
  from: { readonly version: string | null; readonly pages: readonly (Brought | null)[] },
): Promise<{ readonly layout: Layout; readonly drawn: string[] }> {
  const ports = aoPorts(env, null, limit);
  try {
    const t = openPdfTurn(p, host, ports);
    const version = t.door.onDisk().version;
    const x = await wholeProjection(t);
    await t.close();
    const ink = await pageInk(t, x, limit);
    const drawn = await drawnBy(t, p, x.facts.pageCount, limit, () => standIns(p.file, ports.of("pdf").pdfium, env, limit));
    const brought = from.version === null || from.version === version ? from.pages : [];
    return { layout: layoutOf(p.name, version, x, { ink, from: brought }, host.guide), drawn };
  } finally {
    await ports.close();
  }
}

/** `brought`: where each page of a file ao new just made came from. */
export async function pdfOpen(
  file: string,
  asked: Asked,
  fresh: boolean,
  env: NodeJS.ProcessEnv,
  limit: Limit = limitOf(env),
  brought: readonly (Brought | null)[] | null = null,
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
  const there = existsSync(p.folder);
  const h = withAsked(host ?? newHost(), asked);
  const base = fresh ? null : readBase(p);
  let layout: Layout;
  let drawn: string[];
  try {
    const from =
      brought !== null
        ? { version: null, pages: brought }
        : { version: base?.version ?? null, pages: base === null ? [] : broughtOf(base) };
    ({ layout, drawn } = await laidOut(p, h, env, limit, from));
  } catch (error) {
    // The state the read began is no folder of a file that does not open.
    if (error instanceof PdfUnreadable && !there) rmSync(p.folder, { recursive: true, force: true });
    if (error instanceof PdfUnreadable)
      return said(2, `ao: ${p.name} cannot be opened: ${error.message}`);
    throw error;
  }
  if (base === null) {
    writeLayout(p, layout);
    const first = fresh
      ? `The folder was laid out anew from ${p.name}; edits no save took are gone.`
      : null;
    return pdfOpened(p, layout, drawn, ...(first === null ? [] : [first]));
  }
  const edits = unsavedOf(p, base);
  if (base.version === layout.base.version) {
    writeLayout(p, layout, new Map(edits.flatMap((path) => keptText(p, base, path))));
    const state =
      edits.length === 0
        ? `${p.name} has not changed since the folder was laid out.`
        : `${p.folder}/ holds edits no save took: ${edits.join(", ")}. ${p.name} has not changed since.`;
    return pdfOpened(p, layout, drawn, state);
  }
  const carried = carriedOver(p, base, layout);
  // A page list is of the pages as they were: on a file a person changed it is not carried over.
  const order = edits.includes("page-order.md")
    ? [
        "Your changes to page-order.md were not kept: they were of the pages as they were. Make them again on the new page-order.md.",
      ]
    : [];
  writeLayout(p, layout, carried.keep);
  return pdfOpened(
    p,
    layout,
    drawn,
    `${p.name} changed on disk since the folder was laid out: the folder now holds the file as it is${carried.keep.size === 0 ? "" : ", with your unsaved edits"}.`,
    ...carried.lost,
    ...order,
  );
}

const keptText = (p: Paths, base: PdfBase, path: string): [string, string][] =>
  path === "fields.md" || path === "notes.md" || path === "page-order.md" || (isPage(path) && path in base.files)
    ? [[path, folderText(p, base, path)]]
    : [];

export async function pdfSave(
  file: string,
  author: string | null,
  env: NodeJS.ProcessEnv,
  close = false,
  limit: Limit = limitOf(env),
): Promise<Said> {
  const answer = await saved(file, author, env, close, limit);
  const laid = readBase(pathsOf(file))?.files;
  const all = withScratchNote(file, laid === undefined ? answer : withStrays(file, answer, (f) => f in laid, () => GOES));
  return close ? closedAfter(file, all, env) : all;
}

/** Where the words of a file a PDF's folder does not have go. */
const GOES =
  "Write a note, a comment or a mark on the page in notes.md, a form's answer in fields.md, and a printed word's change in its own line of the page's file";

async function saved(
  file: string,
  author: string | null,
  env: NodeJS.ProcessEnv,
  close: boolean,
  limit: Limit,
): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return said(2, `ao: no file ${p.file}`);
  const host = readHost(p);
  const base = readBase(p);
  if (host === null || base === null)
    return said(2, `ao: no folder for ${p.name}: run ao open first`);
  const [fieldsNow, notesNow] = [folderText(p, base, "fields.md"), folderText(p, base, "notes.md")];
  const fd = fieldsDiff(fieldsNow, base.fields);
  const nd = notesDiff(notesNow, base.notes, laidStamps(base));
  const problems = [...fd.problems, ...nd.problems];
  const asks = fd.fills.length + fd.places.length + nd.notes.length + nd.stamps.length;
  // One converter for the save: a file page-order.md brings in is drawn once, for its page count and its pages.
  const transport = aoHost().converter(env, limit);
  const converter = transport === null ? null : cachedConverter(libreOffice(transport));
  const h = withAuthor(host, author);
  const ports = aoPorts(env, foldersOf(p), limit, converter);
  ownLinesBack(p, base);
  const words = wordsAsked(p, base);
  const undos = readUndos(p);
  try {
    const order = await pageOrderNow(p, base, { converter, engine: ports.of("pdf").pdfium, limit });
    const paging = order !== null && (order.changed || order.problems.length > 0);
    if (asks + problems.length === 0 && !paging && words === null)
      return said(0, `Nothing to save: no line of fields.md or notes.md differs from ${p.name}.`);
    doing((s) => `${s} s: ${p.name} is being saved.`);
    const before = new DiskVersionDoor(p, host.file, null).onDisk().version;
    if (before !== base.version)
      return said(
        1,
        `Not saved: ${p.name} changed on disk since the folder was laid out, and nothing was written. Run ao open on it to bring those changes into the folder; your edits stay.`,
      );
    // The pages' words write the file whole, in a version of its own that the notes of the same save can quote.
    const worded = words === null ? null : await saveWords(p, h, words, ports, env);
    const t = openPdfTurn(p, h, ports);
    const read = await t.s.read({ part: "facts" }, t.call(), t.render);
    if ("outcome" in read)
      throw new Error(`the save could not read ${p.name}: ${read.reason.code}`);
    const fills = await sendFills(t, fd.fills, read.projection.facts.draft);
    const wrote = await sendNotes(t, [...fd.places, ...nd.notes], fills.draft);
    // Stamps go in a call of their own: a file a signature covers refuses them all, and its notes still go.
    const stamps = await sendStamps(t, nd.stamps, wrote.draft);
    await t.s.closeTurn("end_of_turn");
    // A page list writes the file whole, so it goes in a turn of its own on the file the first turn left.
    const paged = toSend(order) ? await pagesTurn(p, h, ports, order) : null;
    const running = paged?.sent.applied == null || order === null ? null : await saveRunning(p, h, order, base.pages?.length ?? 0, ports, env);
    const last = running?.written === true ? openPdfTurn(p, h, ports) : (paged?.t ?? t);
    // The undo record goes with the write, before the read back and the drawing: one for all a save writes.
    const after = last.door.onDisk().version;
    if (after !== before) writeUndos(p, [...undos, { before, after }]);
    const x = await wholeProjection(last);
    await t.close([before]);
    await paged?.t.close([before]);
    if (last !== paged?.t && last !== t) await last.close([before]);
    const { problems: told, notes } = await triedAdvice(
      () => openPdfTurn(p, h, ports),
      problems,
      nd.marks,
      wrote,
      limit,
    );
    const ink = close ? new Map<number, Ink>() : await pageInk(last, x, limit);
    const marked = [fills.applied, notes.applied, stamps.applied].some((a) => a !== null);
    const applied = marked || paged?.sent.applied != null;
    const drawn =
      close || !(applied || worded?.written === true)
        ? []
        : await drawnBy(last, p, x.facts.pageCount, limit, () => standIns(p.file, ports.of("pdf").pdfium, env, limit));
    const pagesOut = paged?.sent.applied == null ? null : order;
    const from = pagesOut === null ? broughtOf(base) : broughtAfter(pagesOut, base.pages ?? []);
    const layout = layoutOf(p.name, after, x, { ink, from }, h.guide);
    const kept = keptLines({ fieldsNow, notesNow, layout, problems: told, fills, notes, stamps });
    // A page list not written stays as the agent wrote it, to fix.
    const orderNow = folderText(p, base, "page-order.md");
    if (order !== null && pagesOut === null && (paged !== null || !toSend(order)))
      kept.texts.set("page-order.md", orderNow);
    // The receipt names each line where the save leaves it, as the new layout moves the lines it did not write.
    const facts = {
      name: p.name,
      fills,
      notes,
      stamps,
      problems: told,
      gone: fd.gone,
      entries: base.fields,
      lineOf: kept.lineOf,
      laid: kept.laid,
      author: noteAuthor(h),
      now: pagesOut === null ? null : pagesNow(pagesOut.list),
      worded: worded?.pages ?? [],
    };
    const receipt = pdfReceipt(facts);
    // The values and the notes' words the save wrote, at the lines the receipt names, against the file's text, values
    // and notes before it.
    const dates = notBeside(unsourcedDates(wroteAt(facts), Object.values(base.files)), p.file, env);
    writeLayout(p, layout, kept.texts);
    const untrue = pdfUntrue(p, base, layout.base, env);
    const stood = faultsIn(p);
    const unshown = unshownLeft(worded?.shown ?? null, stood, pagesOut !== null);
    if (untrue !== null) keepFaults(p, [...untrue.faults, ...pdfLeft(facts, stood), ...unshown], env);
    const refused = fills.refused.length + notes.refused.length + stamps.refused.length;
    const pageWrong = (order?.problems.length ?? 0) + (paged?.sent.refused == null ? 0 : 1);
    const all = refused + told.length + pageWrong === 0 && worded?.all !== false;
    const pageLines = order === null ? [] : pagesSaved(p.name, order, paged?.sent ?? null, base.pages ?? [], running?.lines ?? [], marked || worded?.written === true, env);
    const wordLines = worded?.lines(applied) ?? [];
    return said(
      all ? 0 : 1,
      ...wordLines,
      ...pageLines,
      ...((asks + problems.length === 0 && (worded !== null || pageLines.length > 0)) || receipt.text === "" ? [] : [receipt.text]),
      ...unsourcedSection(dates),
      ...wrongDayLine(wroteAt(facts), Object.values(base.files)),
      ...(untrue?.lines ?? []),
      ...drawn.filter((l) => !wordLines.includes(l)),
      ...keptSaid([...kept.texts.keys()]),
      ...(receipt.left.length === 0 ? [] : ["", ...receipt.left]),
    );
  } finally {
    await ports.close();
  }
}

/** The files a save left as the agent wrote them, to fix: a page list not written is one. */
function keptSaid(paths: readonly string[]): string[] {
  const lines = paths.filter((x) => x !== "page-order.md");
  return [
    ...(lines.length === 0
      ? []
      : [`Kept as you wrote them, at the line numbers named above, to fix: ${lines.join(", ")}.`]),
    ...(lines.length === paths.length
      ? []
      : ["page-order.md is kept as you wrote it."]),
  ];
}

export async function pdfClose(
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
  if (discard || base === null) return closeFolder(p);
  ownLinesBack(p, base);
  return closedUnless(p, unsavedOf(p, base), env);
}
