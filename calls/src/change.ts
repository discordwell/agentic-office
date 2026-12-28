// changeWord: edits by line made in a Word file by the save the command makes, and what each of them changed.
import type { Applied } from "@agentic-office/contracts";
import type { FolderProblem } from "@agentic-office/contracts/folder";
import { headerLinesPlaced, tracksChanges } from "@agentic-office/service/ao";
import type { AnchorId, CallId } from "@agentic-office/types";
import { changesOf } from "./changes.ts";
import { contentsBrought } from "./contents.ts";
import { written, type Written } from "./edits.ts";
import { isSigned, openedFile, type WordFile } from "./file.ts";
import type { Laid, Layout } from "./layout.ts";
import { notesOf, type Report, type Told } from "./notes.ts";
import { isObject, objectsAsked, type Asked as AskedObject } from "./objects/asked.ts";
import { Draft } from "./objects/draft.ts";
import { objectNotes } from "./objects/notes.ts";
import { placesOf } from "./objects/place.ts";
import { writeFirst, writeObjects } from "./objects/write.ts";
import { faultSaid, problemSaid } from "./said.ts";
import { linesOf, openSession, PartNotRead, type Session, type Writing } from "./session.ts";
import type { ChangeOptions, Edit, Note, Refusal, Refused, WordChange, WordChanged } from "./types.ts";
import { untrackedNotes } from "./untracked.ts";

const CALL = "change" as CallId;

/** A call's edits, each with its place among those given. */
export type Numbered = readonly (readonly [number, unknown])[];
interface Opened {
  readonly s: Session;
  readonly before: Layout;
}
interface Made {
  readonly file: Uint8Array;
  readonly changes: readonly WordChange[];
  /** The edits that changed something. */
  readonly made: ReadonlySet<number>;
  readonly notes: readonly Told[];
}
type Outcome =
  | { readonly ok: true; readonly made: Made }
  /** `beside`: the edits of the lines that one is of (edits.ts). */
  | (Refused & { readonly beside?: Written["beside"] });

export async function changeWord(file: Uint8Array, edits: readonly Edit[], options: ChangeOptions): Promise<WordChanged | Refused> {
  const unread = callUnread(edits, options);
  if (unread !== null) return { ok: false, refused: [unread] };
  const { author, allOrNothing = true, onlyAsked = true, now = new Date() } = options;
  const given = openedFile(file);
  if (!given.ok) return { ok: false, refused: [given.refused] };
  const { doc } = given.file;
  const writing: Writing = { author, tracked: options.tracked ?? tracksChanges(doc), now, onlyAsked };
  // A session a save was tried in is not used again: a refused save may have written a part of its lines.
  let at: Opened | null = null;
  const tried = async (some: Numbered): Promise<Outcome> => {
    if (at === null) {
      at = { s: await openSession(given.file, writing), before: await linesOf(given.file, author) };
    }
    const { s, before }: Opened = at;
    const texts = some.filter(([, e]) => !isObject(e));
    const asked = written(s.store.files(), before, texts);
    const objects = objectsAsked(before, some.filter(([, e]) => isObject(e)), texts, asked);
    const refused = [...asked.refused, ...objects.refused];
    if (refused.length > 0) return { ok: false, refused };
    at = null;
    return saved(file, { s, before }, { texts, written: asked, objects: objects.asked }, writing);
  };
  const refused: Refusal[] = [];
  const told = (): Refusal[] => [...refused].sort((a, b) => (a.edit ?? -1) - (b.edit ?? -1));
  // The edits that can be made are made without the others, from the file as it was given: no edit is half done, and
  // none is held back with one that is refused.
  let left: Numbered = [...edits.entries()];
  while (left.length > 0) {
    const outcome = await tried(left);
    if (outcome.ok) {
      const { file: bytes, changes, made, notes } = outcome.made;
      const broken = isSigned(doc) && bytes !== file ? [SIGNATURE_BROKEN] : [];
      return { ok: true, format: "word", file: bytes, changes, notes: [...noted(left, made, notes), ...broken], refused: told() };
    }
    refused.push(...(await blamed(outcome, left, tried)));
    if (allOrNothing) return { ok: false, refused: told() };
    const not = new Set(refused.map((r) => r.edit));
    left = left.filter(([k]) => !not.has(k));
  }
  return { ok: true, format: "word", file, changes: [], notes: [], refused: told() };
}

const SIGNATURE_BROKEN: Note = {
  code: "signature_broken",
  line: null,
  said: "The file was signed, and its signature does not hold for the file with these changes.",
};

/** A character that no XML, and so no Word file, can hold. */
const UNHELD = /[^\t\n\r\u{20}-\u{D7FF}\u{E000}-\u{FFFD}\u{10000}-\u{10FFFF}]/u;
const unheldSaid = (what: string, text: string): string =>
  `${what} holds a character that no Word file can (U+${(UNHELD.exec(text)?.[0].codePointAt(0) ?? 0).toString(16).toUpperCase().padStart(4, "0")}).`;

/** What a call as a whole asks that cannot be read: a program may be in no typed language. */
function callUnread(edits: unknown, options: unknown): Refusal | null {
  const refuse = (code: string, said: string): Refusal => ({ edit: null, code, said });
  if (!Array.isArray(edits)) return refuse("edits_unread", "`edits` is a list of edits.");
  const { author, now, tracked } = (options ?? {}) as Readonly<Record<string, unknown>>;
  if (typeof author !== "string" || (author.trim() === "" && tracked !== false))
    return refuse("author_missing", "`author` is the name that the tracked changes carry.");
  if (UNHELD.test(author)) return refuse("author_unread", unheldSaid("`author`", author));
  if (now !== undefined && !(now instanceof Date && !Number.isNaN(now.getTime())))
    return refuse("date_unread", "`now` is a Date.");
  const at = edits.findIndex((e: unknown) => UNHELD.test(textOf(e)));
  return at < 0 ? null : { edit: at, code: "text_unread", said: unheldSaid("The text", textOf(edits[at])) };
}
const textOf = (edit: unknown): string => {
  const text = typeof edit === "object" && edit !== null && "text" in edit ? edit.text : "";
  return typeof text === "string" ? text : "";
};

/**
 * What a save refused, by edit. Where several edits are of one line, it is the last of the fewest first ones of them
 * that fail without the others, and so of all the edits where a check of the whole file fails, which names none.
 */
async function blamed(outcome: Extract<Outcome, { ok: false }>, edits: Numbered, tried: (some: Numbered) => Promise<Outcome>): Promise<readonly Refusal[]> {
  const lastOf = async (some: Numbered, refused: readonly Refusal[]): Promise<readonly [number | null, readonly Refusal[]]> => {
    let [passes, fails, said] = [0, some.length, refused];
    while (fails - passes > 1) {
      const half = (passes + fails) >> 1;
      const r = await tried(some.slice(0, half));
      if (r.ok) passes = half;
      else [fails, said] = [half, r.refused];
    }
    return [some[fails - 1]?.[0] ?? null, said];
  };
  const named = outcome.refused.filter((r) => r.edit !== null);
  if (named.length === 0) {
    const [edit] = await lastOf(edits, []);
    return [{ edit, code: "check_failed", said: faultSaid(null) }];
  }
  const out = new Map<number | null, Refusal>();
  // A check of what the save would write can fail for one edit and name the lines of others.
  const failed = new Set(named.filter((r) => r.code === "core_fault").map((r) => r.edit));
  for (const r of named) {
    const line = failed.has(r.edit) && failed.size > 1 ? failed : new Set(outcome.beside?.(r.edit ?? -1));
    if (line === failed && r !== named.find((x) => failed.has(x.edit))) continue;
    const some = edits.filter(([k]) => line.has(k));
    const alone = some.length < 2 ? null : await tried(some);
    const [edit, said] = alone === null || alone.ok ? [r.edit, [r]] : await lastOf(some, alone.refused);
    const why = said.find((x) => x.edit === edit) ?? said[0] ?? r;
    if (!out.has(edit)) out.set(edit, { ...why, edit });
  }
  return [...out.values()];
}

/** The notes for the caller. An edit that left its line as it was has one, with why where the save says it. */
function noted(edits: Numbered, made: ReadonlySet<number>, notes: readonly Told[]): Note[] {
  const idle = new Set(edits.map(([k]) => k).filter((k) => !made.has(k)));
  const why = Map.groupBy(notes, (n) => (n.edit !== undefined && idle.has(n.edit) ? n.edit : null));
  return [
    ...(why.get(null) ?? []).map(({ code, line, said }) => ({ code, line, said })),
    ...[...idle].map((k): Note => {
      const said = why.get(k) ?? [];
      const reason = said.length === 0 ? "The file has already what it asks for, or ao does not write it." : said.map((n) => n.said).join(" ");
      return { code: "nothing_to_change", line: said[0]?.line ?? null, said: `Edit ${k} changed nothing. ${reason}` };
    }),
  ];
}

/** A call's edits read: those of text as the folder's files with them made, and the typed ones. */
interface Asked {
  readonly texts: Numbered;
  readonly written: Written;
  readonly objects: readonly AskedObject[];
}
interface TextsSaved {
  readonly ok: true;
  readonly receipts: readonly Applied[];
  readonly report: Report;
}
const NO_TEXTS: TextsSaved = { ok: true, receipts: [], report: { changes: 0, lines: [], notes: [] } };

/** The text edits saved on the session's draft, or why they are not. */
async function textsSaved({ s, before }: Opened, asked: Written): Promise<TextsSaved | Extract<Outcome, { ok: false }>> {
  for (const l of asked.moved) s.went.add(l.line);
  const result = await s.folder.save({ outcome: "edited" }, CALL);
  const [report] = s.folder.reports();
  if (report === undefined) throw new Error("the save gave no report");
  if (result.outcome === "applied" && report.outcome === "applied") return { ok: true, receipts: result.receipts, report };
  return { ok: false, refused: refusedBy("problems" in result ? result.problems : [], asked, before), beside: asked.beside };
}

/** The edits saved in the session, with what follows from them, and what they changed; or why nothing of them stands. */
async function saved(file: Uint8Array, { s, before }: Opened, { texts, written: asked, objects }: Asked, writing: Writing): Promise<Outcome> {
  const base = new Map(s.store.files().map((f) => [f.path, f.text] as const));
  s.store.over = new Map([...asked.files, ...headerLinesPlaced(base, asked.files)]);
  const typed = new Draft(s, before, CALL);
  const unmade = await writeFirst(typed, before, objects);
  if (unmade.length > 0) return { ok: false, refused: unmade };
  const save = texts.length === 0 ? NO_TEXTS : await textsSaved({ s, before }, asked);
  if (!save.ok) return save;
  const { report } = save;
  const unwritten = await writeObjects(s, typed, before, objects, placesOf(before, texts, asked, report.lines, save.receipts), writing);
  if (unwritten.length > 0) return { ok: false, refused: unwritten };
  if (!(await closed(s))) return { ok: false, refused: [] };
  const bytes = s.bytes();
  const wrote = s.store.over;
  if (report.changes === 0 && typed.receipts.length === 0)
    return { ok: true, made: { file, changes: [], made: new Set(), notes: notesOf({ report, base, wrote, before, written: asked, lineNow: before.lineOf }) } };
  const map = await s.anchors();
  const now = openedFile(bytes);
  if (!now.ok) return { ok: false, refused: [now.refused] };
  const contents = writing.onlyAsked ? null : await contentsBrought(file, now.file, map, writing);
  const last = contents?.bytes ?? bytes;
  const again = contents === null ? now : openedFile(last);
  if (!again.ok) return { ok: false, refused: [again.refused] };
  const after = await linesOf(again.file, writing.author);
  const entries = new Map((contents?.map ?? map).entries.map((e) => [e.anchor, e] as const));
  const lineNow = (a: AnchorId): Laid | undefined => {
    const e = entries.get(a);
    return e === undefined ? undefined : after.lineAt(e.scope, e.path);
  };
  const { changes, made, was } = changesOf({
    before,
    after,
    entries,
    lineNow,
    receipts: [...save.receipts, ...typed.receipts],
    contents: (contents?.wrote ?? []).flatMap((e) => after.lineAt(e.scope, e.path) ?? []),
    said: report.lines,
    written: asked,
    typed,
    tracked: writing.tracked,
    author: writing.author,
  });
  const notes = [
    ...notesOf({ report, base, wrote, before, written: asked, lineNow }),
    ...untrackedNotes(report.lines, before, after, lineNow),
    ...objectNotes(objects, typed.by, before, after, lineNow, was, writing.tracked),
  ];
  return { ok: true, made: { file: last, changes, made, notes: [...notes, ...(writing.onlyAsked ? contentsLeft(before, changes) : [])] } };
}

/** Whether a line is a heading, or holds a caption's number. */
const LISTED = /^(?:\[[^\]]*\] )?#{1,9} |⟦field SEQ/u;
const CONTENTS = /⟦(?:field TOC|table of contents)/u;

/** A table of contents that stays as it was beside a heading that changed. */
function contentsLeft(before: Layout, changes: readonly WordChange[]): Note[] {
  const line = before.lines.find((l) => CONTENTS.test(l.text));
  if (line === undefined || !changes.some((c) => LISTED.test(c.was ?? "") || LISTED.test(c.now ?? ""))) return [];
  const said =
    "A heading or a caption changed, and the table of contents was left as it is: F9 in Word brings it up to date, and so does `onlyAsked: false`.";
  return [{ code: "contents_left", line: null, said }];
}

/** Closes the turn, which writes what a save left open; whether the file passed the checks of it. */
async function closed(s: Session): Promise<boolean> {
  try {
    const { documents } = await s.doc.closeTurn("end_of_turn");
    return documents.every((d) => d.applied !== "failed_checks");
  } catch (e) {
    if (e instanceof PartNotRead) return false;
    throw e;
  }
}

/** What the save refused, each by the edit it comes from. A deletion's problem names the line as it was laid out. */
function refusedBy(problems: readonly FolderProblem[], asked: Written, before: Layout): Refusal[] {
  const laid = new Map(before.lines.map((l) => [`${l.file}:${l.at + 1}`, l] as const));
  const out = new Map<string, Refusal>();
  for (const p of problems) {
    const old = p.at === null ? undefined : laid.get(`${p.at.file}:${p.at.line}`);
    const byOld = old === undefined ? undefined : asked.named.get(old);
    const byNew = p.at === null ? undefined : asked.editAt(p.at);
    const edit = (p.wrote === null ? (byOld ?? byNew) : (byNew ?? byOld)) ?? null;
    // A line that was moved is named by the edit that takes it out, and its problem is of the one that puts it in.
    const about = /^\{([0-9a-z]{6})\}/u.exec(p.said)?.[1];
    const lines = before.lines.filter((l) => asked.named.get(l) === edit || (l.line === about && asked.moved.has(l)));
    const said = problemSaid(p, lines, before.lines);
    out.set(`${edit} ${said}`, { edit, code: p.code === "core" ? (p.reason?.code ?? p.code) : p.code, said });
  }
  return [...out.values()];
}

