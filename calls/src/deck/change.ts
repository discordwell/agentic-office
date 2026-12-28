// change, of a deck: edits by line, or by what a program has as data, made by the passes a save makes (engine/deck
// pass.ts), and what each of them changed.
import type { At } from "@agentic-office/deck/change";
import type { DeckBase } from "@agentic-office/deck/folder";
import { laidAsFiled, type FiledLayout } from "@agentic-office/deck/laid-out";
import { PASSES, savePass, type Before, type PassDone } from "@agentic-office/deck/pass";
import { callUnread } from "../asked.ts";
import { PartNotRead } from "../door.ts";
import { isSigned } from "../file.ts";
import { faultSaid } from "../said.ts";
import type { ChangeOptions, Edit, Note, Refusal, Refused } from "../types.ts";
import { changesOf, differenceOf, notesFor } from "../deck-pairs/compare.ts";
import { written, type Numbered, type Written } from "./edits.ts";
import { linesOf, type Laid } from "./lines.ts";
import { openedDeck } from "../deck-pairs/open.ts";
import { placeOf, type MemoryPlace } from "./place.ts";
import { sideIn, type Side } from "../deck-pairs/places.ts";
import { problemSaid } from "./said.ts";
import type { DeckChange, DeckChanged, DeckEdit } from "./types.ts";

interface Given {
  readonly file: Uint8Array;
  readonly layout: FiledLayout;
  readonly lines: readonly Laid[];
  readonly options: ChangeOptions;
}
type Outcome =
  | { readonly ok: true; readonly file: Uint8Array; readonly asked: Written; readonly notes: readonly Note[] }
  | { readonly ok: false; readonly refused: readonly Refusal[] };

export async function changeDeck(file: Uint8Array, edits: readonly Edit[], options: ChangeOptions): Promise<DeckChanged | Refused> {
  const unread = callUnread(edits, options);
  if (unread !== null) return { ok: false, refused: [unread] };
  // A caller may write into its bytes while the call runs.
  const own = new Uint8Array(file);
  const opened = openedDeck(own);
  if (!opened.ok) return { ok: false, refused: [opened.refused] };
  const layout = await laidAsFiled(placeOf(own).open());
  const given: Given = { file: own, layout, lines: linesOf(layout), options };
  const bySlide = Map.groupBy(given.lines, (l) => l.slide);
  const before: Side = { file: opened.file, lines: (slide) => bySlide.get(slide + 1) ?? [] };
  const refused: Refusal[] = [];
  // The edits that can be made are made without the others, from the file as it was given.
  let left: Numbered = [...(edits as readonly DeckEdit[]).entries()];
  while (left.length > 0) {
    const outcome = await tried(given, left);
    if (outcome.ok) {
      const { notes, asked } = outcome;
      if (outcome.file === own) return { ok: true, format: "deck", file, changes: [], notes: [...notes, ...idle(left, [])], refused };
      const after = openedDeck(outcome.file);
      if (!after.ok) return { ok: false, refused: [{ edit: null, code: "check_failed", said: faultSaid(after.refused.said) }] };
      const did = differenceOf(before, sideIn(after.file));
      const changes = changesOf(did, { edits: left, written: asked });
      const broken = isSigned(opened.file.side.doc) ? [SIGNATURE_BROKEN] : [];
      return { ok: true, format: "deck", file: outcome.file, changes, notes: [...notes, ...idle(left, changes), ...notesFor(did), ...broken], refused };
    }
    refused.push(...outcome.refused);
    if (options.allOrNothing !== false) return { ok: false, refused };
    const not = new Set(refused.map((r) => r.edit));
    if (not.has(null)) break;
    left = left.filter(([k]) => !not.has(k));
  }
  return { ok: true, format: "deck", file, changes: [], notes: [], refused };
}

const SIGNATURE_BROKEN: Note = {
  code: "signature_broken",
  line: null,
  said: "The file was signed, and its signature does not hold for the file with these changes.",
};

/** A note for each edit that changed nothing. */
const idle = (edits: Numbered, changes: readonly DeckChange[]): Note[] =>
  edits
    .filter(([k]) => !changes.some((c) => c.edit === k))
    .map(([k]) => ({ code: "nothing_to_change", line: null, said: `Edit ${k} changed nothing: the file has already what it asks for.` }));

/** The edits made in passes from the file as it was given, or why not all of them can be. */
async function tried({ file, layout, lines, options }: Given, edits: Numbered): Promise<Outcome> {
  const asked = written(layout.base, lines, edits);
  if (asked.refused.length > 0) return { ok: false, refused: asked.refused };
  const place = placeOf(file, { author: options.author, pictures: asked.pictures, onlyAsked: options.onlyAsked !== false, ...(options.now === undefined ? {} : { now: options.now }) });
  // The side store of this place names the units of the file as the one the lines were read from did: by the file alone.
  let base: DeckBase = layout.base;
  let files = asked.files;
  let prev: Before | null = null;
  const notes: Note[] = [];
  let editOf = (at: At): number | null => (at.line === null ? null : (asked.from.get(at.file)?.[at.line - 1] ?? null));
  for (let n = 0; n < PASSES; n++) {
    const pass: PassDone | null = await passed(place, base, files, prev);
    if (pass === null) return { ok: false, refused: [{ edit: null, code: "check_failed", said: faultSaid(null) }] };
    const refused = refusedBy(pass, editOf, asked);
    if (refused.length > 0) return { ok: false, refused };
    // What a line was read as, where that is not what it says.
    notes.push(...pass.noted.flatMap(({ at, note }) => (editOf(at) === null ? [] : [{ code: "read_otherwise", line: null, said: `Edit ${editOf(at)}: ${problemSaid(note).said}` }])));
    const { again } = pass;
    if (again === null) break;
    const now = pass.read.layout;
    const typed = new Map([...asked.from].flatMap(([f, from]) => (asked.files.get(f) ?? "").split("\n").flatMap((t, k) => (from[k] === undefined ? [] : [[bare(t), from[k]] as const]))));
    files = new Map([...now.files].flatMap(([f, x]) => (pass.files.has(f) ? [] : [[f, x.text] as const])).concat([...pass.files].flatMap(([f, t]) => (t === null ? [] : [[f, t] as const]))));
    const texts = files;
    // A later pass's line is the edit's whose words it holds.
    editOf = (at) => typed.get(bare((texts.get(at.file) ?? "").split("\n")[(at.line ?? 0) - 1] ?? "")) ?? null;
    base = now.base;
    prev = { again, cut: pass.cut };
  }
  const bytes = place.written();
  return { ok: true, file: bytes ?? file, asked, notes };
}

const bare = (line: string): string => line.replace(/\{[a-z0-9]+\} ?/gu, "").trim();

async function passed(place: MemoryPlace, base: DeckBase, files: ReadonlyMap<string, string>, prev: Before | null): Promise<PassDone | null> {
  try {
    return await savePass(place, base, files, prev);
  } catch (e) {
    if (e instanceof PartNotRead) return null;
    throw e;
  }
}

/** What a pass did not write, each by the edit it comes from. */
function refusedBy(pass: PassDone, editOf: (at: At) => number | null, asked: Written): Refusal[] {
  const { failed } = pass.read.turned;
  if (failed.length > 0) return [{ edit: null, code: "check_failed", said: faultSaid(failed.join("; ")) }];
  const out = new Map<string, Refusal>();
  const add = (at: At, why: string): void => {
    const edit = editOf(at) ?? asked.sheetEdit(at.file) ?? null;
    const said = problemSaid(why);
    out.set(`${edit} ${said.said}`, { edit, ...said });
  };
  for (const q of pass.problems) add(q.at, q.why);
  for (const { change, why } of pass.done.refused) add(change.at, why);
  return [...out.values()];
}
