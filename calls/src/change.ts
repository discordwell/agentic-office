// change: edits by line made in a Word file by the save the command makes, and what each of them changed.
import type { FolderProblem } from "@agentic-office/contracts/folder";
import { headerLinesPlaced, tracksChanges } from "@agentic-office/service/ao";
import type { AnchorId, CallId } from "@agentic-office/types";
import { changesOf } from "./changes.ts";
import { contentsBrought } from "./contents.ts";
import { written, type Written } from "./edits.ts";
import { isSigned, openedFile } from "./file.ts";
import { layoutOf, type Laid, type Layout } from "./layout.ts";
import { notesOf } from "./notes.ts";
import { faultSaid, problemSaid } from "./said.ts";
import { openSession, PartNotRead, READING, type Session, type Writing } from "./session.ts";
import type { Change, Changed, ChangeOptions, Edit, Note, Refusal, Refused } from "./types.ts";

const CALL = "change" as CallId;

/** A call's edits, each with its place among those given. */
export type Numbered = readonly (readonly [number, unknown])[];
interface Opened {
  readonly s: Session;
  readonly before: Layout;
}
type Outcome = { readonly ok: true; readonly made: Omit<Changed, "ok" | "refused"> } | Refused;

export async function change(file: Uint8Array, edits: readonly Edit[], options: ChangeOptions): Promise<Changed | Refused> {
  const { author, allOrNothing = true, onlyAsked = true, now = new Date() } = options;
  const given = openedFile(file);
  if (!given.ok) return { ok: false, refused: [given.refused] };
  const writing: Writing = { author, tracked: options.tracked ?? tracksChanges(given.doc), now, onlyAsked };
  // A session a save was tried in is not used again: a refused save may have written a part of its lines.
  let at: Opened | null = null;
  const tried = async (some: Numbered): Promise<Outcome> => {
    if (at === null) {
      const s = await openSession(file, writing);
      at = { s, before: layoutOf(s, given.doc, await s.anchors()) };
    }
    const { s, before }: Opened = at;
    const asked = written(s.store.files(), before, some);
    if (asked.refused.length > 0) return { ok: false, refused: asked.refused };
    at = null;
    return saved(file, { s, before }, asked, writing);
  };
  const refused: Refusal[] = [];
  const told = (): Refusal[] => [...refused].sort((a, b) => (a.edit ?? -1) - (b.edit ?? -1));
  // The edits that can be made are made without the others, from the file as it was given: no edit is half done, and
  // none is held back with one that is refused.
  let left: Numbered = [...edits.entries()];
  while (left.length > 0) {
    const outcome = await tried(left);
    if (outcome.ok) {
      const { file: bytes, changes, notes } = outcome.made;
      const broken = isSigned(given.doc) && bytes !== file ? [SIGNATURE_BROKEN] : [];
      return { ok: true, file: bytes, changes, notes: [...notes, ...unmade(left, changes), ...broken], refused: told() };
    }
    refused.push(...(await blamed(outcome.refused, left, tried)));
    if (allOrNothing) return { ok: false, refused: told() };
    const not = new Set(refused.map((r) => r.edit));
    left = left.filter(([k]) => !not.has(k));
  }
  return { ok: true, file, changes: [], notes: [], refused: told() };
}

const SIGNATURE_BROKEN: Note = {
  code: "signature_broken",
  line: null,
  said: "The file was signed, and its signature does not hold for the file with these changes.",
};

/** What a save refused, by edit. A check of the whole file names none: it is the last of the fewest first ones that fail. */
async function blamed(
  refused: readonly Refusal[],
  edits: Numbered,
  tried: (some: Numbered) => Promise<Outcome>,
): Promise<readonly Refusal[]> {
  const named = refused.filter((r) => r.edit !== null);
  if (named.length > 0) return named;
  let [passes, fails] = [0, edits.length];
  while (fails - passes > 1) {
    const half = (passes + fails) >> 1;
    if ((await tried(edits.slice(0, half))).ok) passes = half;
    else fails = half;
  }
  return [{ edit: edits[fails - 1]?.[0] ?? null, code: "check_failed", said: faultSaid(null) }];
}

/** The edits that left their line as it was. */
const unmade = (edits: Numbered, changes: readonly Change[]): Note[] =>
  edits.flatMap(([k]) =>
    changes.some((c) => c.edit === k)
      ? []
      : [{ code: "nothing_to_change", line: null, said: `Edit ${k} asks for what the file has already, so it changed nothing.` }],
  );

/** The edits saved in the session, with what follows from them, and what they changed; or why nothing of them stands. */
async function saved(file: Uint8Array, { s, before }: Opened, asked: Written, writing: Writing): Promise<Outcome> {
  const base = new Map(s.store.files().map((f) => [f.path, f.text] as const));
  s.store.over = new Map([...asked.files, ...headerLinesPlaced(base, asked.files)]);
  const result = await s.folder.save({ outcome: "edited" }, CALL);
  const [report] = s.folder.reports();
  if (report === undefined) throw new Error("the save gave no report");
  if (result.outcome !== "applied" || report.outcome !== "applied")
    return { ok: false, refused: refusedBy("problems" in result ? result.problems : [], asked, before) };
  if (!(await closed(s))) return { ok: false, refused: [] };
  const bytes = s.bytes();
  if (report.changes === 0) return { ok: true, made: { file, changes: [], notes: [] } };
  const map = await s.anchors();
  const contents = writing.onlyAsked ? null : await contentsBrought(file, bytes, map, writing);
  const last = contents?.bytes ?? bytes;
  const again = openedFile(last);
  if (!again.ok) return { ok: false, refused: [again.refused] };
  const fresh = await openSession(last, READING);
  const after = layoutOf(fresh, again.doc, await fresh.anchors());
  const entries = new Map((contents?.map ?? map).entries.map((e) => [e.anchor, e] as const));
  const lineNow = (a: AnchorId): Laid | undefined => {
    const e = entries.get(a);
    return e === undefined ? undefined : after.lineAt(e.scope, e.path);
  };
  const changes = changesOf({
    before,
    after,
    entries,
    lineNow,
    receipts: result.receipts,
    contents: (contents?.wrote ?? []).flatMap((e) => after.lineAt(e.scope, e.path) ?? []),
    said: report.lines,
    written: asked,
  });
  const notes = notesOf({ report, base, wrote: s.store.over, lineNow });
  return { ok: true, made: { file: last, changes, notes: [...notes, ...(writing.onlyAsked ? contentsLeft(before, changes) : [])] } };
}

/** Whether a line is a heading, or holds a caption's number. */
const LISTED = /^(?:\[[^\]]*\] )?#{1,9} |⟦field SEQ/u;
const CONTENTS = /⟦(?:field TOC|table of contents)/u;

/** A table of contents that stays as it was beside a heading that changed. */
function contentsLeft(before: Layout, changes: readonly Change[]): Note[] {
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
    const said = problemSaid(p, [...asked.named].flatMap(([l, by]) => (by === edit ? [l] : [])));
    out.set(`${edit} ${said}`, { edit, code: p.code === "core" ? (p.reason?.code ?? p.code) : p.code, said });
  }
  return [...out.values()];
}

