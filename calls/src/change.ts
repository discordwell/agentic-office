// changeWord: edits by line made in a Word file by the save the command makes, and what each of them changed.
import type { FolderProblem } from "@agentic-office/contracts/folder";
import { headerLinesPlaced, tracksChanges } from "@agentic-office/service/ao";
import { giveWay } from "@agentic-office/contracts/turns";
import { bindAnchors, viewOf } from "@agentic-office/service/core";
import type { AnchorId, AnchorMap, CallId } from "@agentic-office/types";
import { callUnread } from "./asked.ts";
import { changesOf, orderOf, toldChanges, type SaidChange, type Saved } from "./changes.ts";
import { among } from "./compare/beside.ts";
import { pairsOf } from "./compare/compare.ts";
import { struckBetween, struckTold } from "./compare/struck.ts";
import { toldMoves } from "./compare/moves.ts";
import { numbersBetween, type Numbers } from "./compare/numbers.ts";
import { chartWordsLeft } from "./chart-words.ts";
import { contentsBrought, contentsLeft, linesBrought, refreshNotes } from "./contents.ts";
import { PartNotRead } from "./door.ts";
import { written, type Written } from "./edits.ts";
import { openedFile, type WordFile } from "./file.ts";
import { signatureNotes } from "./kept.ts";
import { placed, type Laid, type Layout } from "./layout.ts";
import { notesOf, type Noted, type Told } from "./notes.ts";
import { isObject, objectsAsked, type Asked as AskedObject } from "./objects/asked.ts";
import { Draft, notWritten } from "./objects/draft.ts";
import { chartsOn } from "./objects/charts.ts";
import { objectNotes } from "./objects/notes.ts";
import { placesOf } from "./objects/place.ts";
import { writeFirst, writeObjects } from "./objects/write.ts";
import { faultSaid, problemSaid } from "./said.ts";
import { broughtBy, chartLines, Lines, linesBy, losesCells, unsaid, type Said } from "./stands.ts";
import { linesOf, openSession, type Session, type Writing } from "./session.ts";
import { thingsIn, thingsWritten, type Thing } from "./things.ts";
import type { ChangeOptions, Edit, Note, Refusal, Refused, Renamed, WordChange, WordChanged } from "./types.ts";
import { untrackedNotes } from "./untracked.ts";
import { words } from "./words.ts";

const CALL = "change" as CallId;

/** A call's edits, each with its place among those given. */
export type Numbered = readonly (readonly [number, unknown])[];
interface Opened {
  readonly s: Session;
  readonly before: Layout;
}
interface Made {
  readonly file: Uint8Array;
  readonly changes: readonly SaidChange[];
  readonly notes: readonly Told[];
  /** The changes with each line that was taken out in one place and put in at another told as one that moved. */
  readonly moves: (changes: readonly SaidChange[]) => readonly SaidChange[];
  /** The edits of things that changed something, though a change of the line names another. */
  readonly did: ReadonlySet<number>;
  /** The lines that are one in both files, by their names. */
  readonly stays: readonly (readonly [string, string])[];
}
type Outcome =
  | { readonly ok: true; readonly made: Made }
  /** `beside`: the edits of the lines that one is of (edits.ts). */
  | (Refused & { readonly beside?: Written["beside"] });

/** Whose changes those of a call without a name are until they are accepted, which is before the file is given back. */
const UNNAMED = "(no name)";
const isRemark = (e: unknown): boolean => typeof e === "object" && e !== null && ("comment" in e || "answer" in e);

/** `like`: what a new file has of the one it was made like. */
export async function changeWord(file: Uint8Array, edits: readonly Edit[], options: ChangeOptions, like?: Writing["like"]): Promise<WordChanged | Refused> {
  const unread = callUnread(edits, options);
  if (unread !== null) return { ok: false, refused: [unread] };
  const { allOrNothing = true, onlyAsked = true, now = new Date() } = options;
  const unnamed = options.author.trim() === "" ? edits.findIndex(isRemark) : -1;
  if (unnamed >= 0) return { ok: false, refused: [{ edit: unnamed, code: "author_missing", said: "`author` is the name that the comment carries." }] };
  const author = options.author.trim() === "" ? UNNAMED : options.author;
  const given = await openedFile(file);
  if (!given.ok) return { ok: false, refused: [given.refused] };
  const { doc } = given.file;
  const writing: Writing = { author, tracked: options.tracked ?? tracksChanges(doc), now, onlyAsked, ...(like === undefined ? {} : { like }) };
  // A session a save was tried in is not used again: a refused save may have written a part of its lines.
  let at: Opened | null = null;
  const tried = async (some: Numbered): Promise<Outcome> => {
    if (at === null) {
      at = { s: await openSession(given.file, writing), before: await linesOf(given.file, author) };
    }
    const { s, before }: Opened = at;
    const { things, left, refused } = thingsIn(some.filter(([, e]) => !isObject(e)), before, author);
    const asked = written(s.store.files(), before, left, writing);
    const objects = objectsAsked(before, some.filter(([, e]) => isObject(e)), left, asked);
    const not = [...refused, ...asked.refused, ...objects.refused];
    if (not.length > 0) return { ok: false, refused: not };
    at = null;
    const outcome = await saved(file, { s, before }, { edits: some, texts: left, written: asked, objects: objects.asked, things }, writing);
    // The drafts of a save stay in memory until the event loop turns, which a caller of many changes may never let it.
    await new Promise((turn) => setImmediate(turn));
    return outcome;
  };
  const refused: Refusal[] = [];
  const told = (): Refusal[] => [...refused].sort((a, b) => (a.edit ?? -1) - (b.edit ?? -1));
  // The edits that can be made are made without the others, from the file as it was given: no edit is half done, and
  // none is held back with one that is refused.
  let left: Numbered = [...edits.entries()];
  while (left.length > 0) {
    const outcome = await tried(left);
    if (outcome.ok) {
      const { file: bytes, changes, notes, moves, did, stays } = outcome.made;
      const broken = bytes !== file ? signatureNotes(doc) : [];
      const said = noted(left.filter(([k]) => !did.has(k)), changes, notes);
      const all = toldChanges(moves(changes));
      return { ok: true, format: "word", file: bytes, changes: all, renamed: renamed(stays, all), notes: [...said, ...broken], refused: told() };
    }
    refused.push(...(await blamed(outcome, left, tried)));
    if (allOrNothing) return { ok: false, refused: told() };
    const not = new Set(refused.map((r) => r.edit));
    left = left.filter(([k]) => !not.has(k));
  }
  return { ok: true, format: "word", file, changes: [], renamed: [], notes: [], refused: told() };
}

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
    const [edit, all] = await lastOf(edits, outcome.refused);
    // A move that no save can write as it stands is one of the lines it passes, and what stops those is on them.
    const why = all.find((r) => r.code === "moved");
    return [why === undefined ? { edit, code: "check_failed", said: faultSaid(null) } : { ...why, edit, said: `${why.said} It stands between the line to move and its new place.` }];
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
function noted(edits: Numbered, changes: readonly SaidChange[], notes: readonly Told[]): Note[] {
  const idle = new Set(edits.map(([k]) => k).filter((k) => !changes.some((c) => c.edit === k || c.edits?.includes(k) === true)));
  const why = Map.groupBy(notes, (n) => (n.edit !== undefined && idle.has(n.edit) ? n.edit : null));
  return [
    ...(why.get(null) ?? []).map(({ edit: _, ...note }) => note),
    ...[...idle].map((k): Note => {
      const said = why.get(k) ?? [];
      const reason = said.length === 0 ? "The file has already what it asks for, or ao does not write it." : said.map((n) => n.said).join(" ");
      return { code: "nothing_to_change", line: said[0]?.line ?? null, said: `Edit ${k} changed nothing. ${reason}` };
    }),
  ];
}

/** A call's edits read. */
interface Asked {
  readonly edits: Numbered;
  /** Those of lines, as the folder's files with them made. */
  readonly texts: Numbered;
  readonly written: Written;
  /** Those of what stands beside the words, as pictures and pages. */
  readonly objects: readonly AskedObject[];
  /** Those of what the lines hold. */
  readonly things: readonly Thing[];
}

/** What the lines' edits wrote in the session, before the turn is closed. */
interface LinesSaved {
  readonly report: Noted["report"];
  readonly receipts: Saved["receipts"];
  readonly base: Noted["base"];
}
async function linesSaved({ s, before }: Opened, asked: Written): Promise<LinesSaved | Extract<Outcome, { ok: false }>> {
  for (const l of asked.moved.keys()) s.went.add(l.line);
  const base = new Map(s.store.files().map((f) => [f.path, f.text] as const));
  s.store.over = new Map([...asked.files, ...headerLinesPlaced(base, asked.files)]);
  const result = await s.folder.save({ outcome: "edited" }, CALL);
  const [report] = s.folder.reports();
  if (report === undefined) throw new Error("the save gave no report");
  if (result.outcome !== "applied" || report.outcome !== "applied")
    return { ok: false, refused: refusedBy("problems" in result ? result.problems : [], asked, before), beside: asked.beside };
  return { report, receipts: result.receipts, base };
}

/** Where the blocks of the session, as `map` names them, are in the file given back. `whole`: the map names each of its blocks. */
function placesNow(map: AnchorMap, after: Layout, whole: boolean): Pick<Saved, "lineNow" | "isOwn"> {
  if (whole) {
    const view = viewOf(after.doc);
    const { at } = bindAnchors(view, map);
    return {
      lineNow: (a) => {
        const on = at.get(a);
        return on === undefined ? undefined : after.lineOn(on.story, on.block);
      },
      isOwn: (a, line) => {
        const on = at.get(a);
        return on !== undefined && view.stories[on.story]?.blocks[on.block]?.path.length === line.path.length;
      },
    };
  }
  const entries = new Map(map.entries.map((e) => [e.anchor, e] as const));
  return {
    lineNow: (a) => {
      const e = entries.get(a);
      return e === undefined ? undefined : after.lineAt(e.scope, e.path);
    },
    isOwn: (a, line) => entries.get(a)?.path.length === line.path.length,
  };
}

/**
 * The edits saved in the session, with what follows from them, and what they changed; or why nothing of them stands. New
 * styles go first, as a line may name one, then the lines, what stands beside them, and what they hold.
 */
async function saved(file: Uint8Array, { s, before }: Opened, { edits, texts, written: all, objects, things }: Asked, writing: Writing): Promise<Outcome> {
  const typed = new Draft(s, before, CALL);
  const unmade = await writeFirst(typed, before, objects);
  if (unmade.length > 0) return { ok: false, refused: unmade };
  const asked = texts.length === 0 ? null : all;
  const lines = asked === null ? null : await linesSaved({ s, before }, asked);
  if (lines !== null && "ok" in lines) return lines;
  const unwritten = await writeObjects(s, typed, before, objects, placesOf(before, edits, all, lines?.report.lines ?? [], lines?.receipts ?? []), all, writing);
  if (unwritten.length > 0) return { ok: false, refused: unwritten };
  if (typed.receipts.length > 0 && things.length > 0) await s.folder.relaid();
  const done = await thingsWritten(s, things, before, asked, writing.tracked);
  if (!done.ok) return done;
  if (!(await closed(s))) return { ok: false, refused: [] };
  const bytes = s.bytes();
  const wrote = s.store.over;
  const noted = (lineNow: Noted["lineNow"]): Told[] =>
    lines === null || asked === null ? [] : notesOf({ ...lines, wrote, before, written: asked, lineNow });
  const receipts = [...(lines?.receipts ?? []), ...typed.receipts, ...done.receipts];
  const refresh = objects.find((a) => a.k === "refresh");
  if (refresh === undefined && (lines?.report.changes ?? 0) === 0 && typed.receipts.length + done.receipts.length === 0)
    return { ok: true, made: { file, changes: [], moves: () => [], notes: noted(before.lineOf), did: done.did, stays: [] } };
  const map = await s.anchors();
  const now = await openedFile(bytes);
  if (!now.ok) return { ok: false, refused: [now.refused] };
  const brought = refresh === undefined && writing.onlyAsked ? null : await contentsBrought(file, now.file, map, writing, refresh?.pages ?? null);
  if (brought?.updated === null && refresh !== undefined)
    return { ok: false, refused: [{ edit: refresh.edit, ...(brought.reason === null ? { code: "check_failed", said: faultSaid(null) } : notWritten(brought.reason, before)) }] };
  const contents = brought?.updated === null ? null : brought;
  const last = contents?.bytes ?? bytes;
  const again = contents === null ? now : await openedFile(last);
  if (!again.ok) return { ok: false, refused: [again.refused] };
  const after = await linesOf(again.file, writing.author);
  const { lineNow, isOwn } = placesNow(contents?.map ?? map, after, contents === null);
  await giveWay();
  const { changes, made, was } = changesOf({
    before,
    after,
    lineNow,
    isOwn,
    receipts,
    contents: contents === null || !contents.updated ? [] : linesBrought(contents, after),
    refresh: refresh?.edit,
    said: lines?.report.lines ?? [],
    written: asked,
    typed: { ...typed, by: new Map([...typed.by, ...done.by]) },
    asked: done.asked,
    lines: done.lines,
    widths: done.widths,
    tracked: writing.tracked,
    author: writing.author,
  });
  const lost = lostWords(edits, changes, after, (name) => lineNow(name as AnchorId));
  if (lost.length > 0) return { ok: false, refused: lost };
  await giveWay();
  const notes = [
    ...noted(lineNow),
    ...done.notes.map(({ code, anchor, said }): Told => ({ code, line: lineNow(anchor)?.line ?? null, said })),
    ...untrackedNotes(lines?.report.lines ?? [], before, after, lineNow),
    ...chartWordsLeft(before.doc, after.doc, [...chartsOn(after)].flatMap(([l, of]) => of.map((c) => ({ line: l.line, part: c.part, beside: [{ line: l.line, text: c.picture.alt }] })))),
    ...objectNotes(objects, typed.by, before, after, lineNow, was, writing.tracked),
    ...(refresh === undefined || contents === null ? contentsLeft(before, after) : refreshNotes(contents, refresh.pages, after)),
  ];
  const stays = stayed(before, after, lineNow);
  // The save of the lines tells the numbers that follow what it did, and no save what a column or an item did to them.
  const { turned, note } = done.recounts ? numbersBetween(before, after, pairsOf(before, after, stays), changes) : NO_NUMBERS;
  const renumbered = [...turned].flatMap(([l, what]): SaidChange[] => {
    const old = was.get(l);
    return old === undefined || changes.some((c) => c.line === l.line) ? [] : [{ kind: "format", ...placed(l, old), was: old.text, now: l.text, what, revisions: [], followed: true }];
  });
  const moved = (some: readonly SaidChange[]): readonly SaidChange[] =>
    ["added", "removed"].every((kind) => some.some((c) => c.kind === kind))
      ? toldMoves(some, pairsOf(before, after, stays))
      : some;
  // What becomes of a struck line is decided by an edit, and by nothing else that a save does.
  const moves = (some: readonly SaidChange[]): readonly SaidChange[] => {
    if (asked === null || asked.decided.length === 0) return moved(some);
    const nowOf = new Map([...was].map(([now, old]) => [old, now] as const));
    return struckTold(moved(some), struckBetween(before, after, { was, nowOf }), orderOf(before, after, nowOf), { nowOf }, true);
  };
  return { ok: true, made: { file: last, changes: among(changes, renumbered, after), moves, notes: note === null || notes.some((n) => n.code === note.code) ? notes : [...notes, note], did: new Set([...done.did, ...made]), stays } };
}

/** The words of the edits that do not stand in the file made where each put them. */
function lostWords(edits: Numbered, changes: readonly SaidChange[], after: Layout, lineNow: (name: string) => Laid | undefined): Refusal[] {
  const editsOf = (c: SaidChange): readonly number[] => c.edits ?? (c.edit === undefined ? [] : [c.edit]);
  const did = new Set(changes.flatMap(editsOf));
  // A line whose first words stand in brackets can be read as having them for its look.
  const reads = (text: string): readonly string[] => [words(text), text].map((t) => t.replaceAll("\n", " "));
  const told = linesBy(changes, editsOf, (c) => (c.now === null ? [] : reads(c.now)));
  // A new column is told with the rows it goes through, whichever edit is theirs.
  const all = new Lines(changes.flatMap((c) => (c.now === null ? [] : reads(c.now))));
  return unsaid(
    edits.flatMap(([edit, x]) => {
      const e = x as Readonly<Record<string, unknown>>;
      // A field and a place show what they are given in their own way: a day in its pattern, a choice by its word.
      if (!did.has(edit) || "field" in e || "place" in e || losesCells(e, edits)) return [];
      const own = "columnAfter" in e ? all : typeof e.line === "string" ? new Lines(reads(lineNow(e.line)?.text ?? "")) : null;
      return [{ edit, said: broughtBy(e, wordsShown), there: "chart" in e ? [chartLines([...chartsOn(after).values()].flat().map((c) => c.chart))] : [...told(edit), ...(own === null ? [] : [own])] }];
    }),
  );
}

/** The words of a line that an edit gives, without the signs and numbers that the file works out anew. */
const wordsShown = (text: string): Said => ({ of: "", words: words(text.replace(/⟦(?!control)[^⟧]*⟧/gu, " ").replace(/^(\s*)\w{1,4}[.)] /u, "$1")) });

const NO_NUMBERS: Numbers = { turned: new Map(), note: null };

/** The lines that the save's own session knows to be one in both files, by their names. */
const stayed = (before: Layout, after: Layout, lineNow: (a: AnchorId) => Laid | undefined): (readonly [string, string])[] => {
  const there = new Set(after.lines);
  return before.lines.flatMap((l) => {
    const now = lineNow(l.line);
    return now === undefined || !there.has(now) || now.kind !== l.kind ? [] : [[l.line, now.line] as const];
  });
};

/** Those of the lines that stay, and of the ones a change names in both files, that are called otherwise now. */
function renamed(stays: Made["stays"], changes: readonly WordChange[]): Renamed[] {
  const to = new Map([...stays, ...changes.flatMap((c) => (c.line === null || c.oldLine === null || c.now === null ? [] : [[c.oldLine, c.line] as const]))]);
  return [...to].flatMap(([from, now]) => (from === now ? [] : [{ from, to: now }]));
}

/** Closes the turn, which writes what a save left open; whether the file passed the checks of it. */
async function closed(s: Session): Promise<boolean> {
  try {
    return (await s.doc.closeTurn("end_of_turn")).outcome !== "failed_checks";
  } catch (e) {
    if (e instanceof PartNotRead) return false;
    throw e;
  }
}

/** What the save refused, each by the edit it comes from. A deletion's problem names the line as it was laid out. */
function refusedBy(problems: readonly FolderProblem[], asked: Written, before: Layout): Refusal[] {
  const laid = new Map(before.lines.map((l) => [`${l.file}:${l.fileLine + 1}`, l] as const));
  const out = new Map<string, Refusal>();
  for (const p of problems) {
    const old = p.at === null ? undefined : laid.get(`${p.at.file}:${p.at.line}`);
    const byOld = old === undefined ? undefined : asked.named.get(old);
    const byNew = p.at === null ? undefined : asked.editAt(p.at);
    const edit = (p.wrote === null ? (byOld ?? byNew) : (byNew ?? byOld)) ?? null;
    const said = problemSaid(p, [...asked.named].flatMap(([l, by]) => (by === edit ? [l] : [])), before.lines);
    out.set(`${edit} ${said}`, { edit, code: p.code === "core" ? (p.reason?.code ?? p.code) : p.code, said });
  }
  return [...out.values()];
}

