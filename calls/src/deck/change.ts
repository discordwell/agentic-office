// change, of a deck: edits by line, or by what a program has as data, made by the passes a save makes (engine/deck
// pass.ts), and what each of them changed.
import type { OpenDocument } from "@agentic-office/contracts";
import type { At } from "@agentic-office/deck/change";
import type { DeckBase } from "@agentic-office/deck/folder";
import { PASSES, savePass, type Before, type PassDone } from "@agentic-office/deck/pass";
import { callUnread } from "../asked.ts";
import { blamed } from "../blamed.ts";
import type { NamedChart } from "../chart-trim.ts";
import { chartWordsLeft, type ShownChart } from "../chart-words.ts";
import { PartNotRead } from "../door.ts";
import { signatureNotes } from "../kept.ts";
import { faultSaid } from "../said.ts";
import type { ChangeOptions, Edit, Note, Refusal, Refused } from "../types.ts";
import { inItsLanguage, madeAfterwards } from "./afterwards.ts";
import { changesOf, type Asked } from "./compare.ts";
import { written, type Numbered, type Written } from "./edits.ts";
import { openedDeck, type DeckFile, type LaidDeck } from "./open.ts";
import { placeOf, type MemoryPlace } from "./place.ts";
import { problemSaid } from "./said.ts";
import type { DeckChanged, DeckEdit } from "./types.ts";

interface Given extends LaidDeck {
  readonly file: DeckFile;
  readonly options: ChangeOptions;
}
type Outcome =
  /** `made`: null where nothing changed. */
  | { readonly ok: true; readonly made: DeckFile | null; readonly asked: Asked; readonly notes: readonly Note[] }
  | { readonly ok: false; readonly refused: readonly Refusal[] };

export async function changeDeck(file: Uint8Array, edits: readonly Edit[], options: ChangeOptions): Promise<DeckChanged | Refused> {
  const unread = callUnread(edits, options, true);
  if (unread !== null) return { ok: false, refused: [unread] };
  const opened = openedDeck(file);
  if (!opened.ok) return { ok: false, refused: [opened.refused] };
  const given: Given = { ...(await opened.file.laid()), file: opened.file, options };
  const refused: Refusal[] = [];
  const refusals = async (some: Numbered): Promise<readonly Refusal[]> => {
    const outcome = await tried(given, some);
    return outcome.ok ? [] : outcome.refused;
  };
  // The edits that can be made are made without the others, from the file as it was given.
  let left: Numbered = [...(edits as readonly DeckEdit[]).entries()];
  while (left.length > 0) {
    const outcome = await tried(given, left);
    if (outcome.ok) {
      const { notes, asked, made } = outcome;
      if (made === null) return { ok: true, format: "deck", file, changes: [], moved: [], notes: [...notes, ...idle(left)], refused };
      const now = { ...(await made.laid()), file: made };
      const { changes, moved, notes: followed, made: by, lost } = changesOf(given, now, asked);
      const still = left.filter(([k]) => !by.has(k) && (changes.length === 0 || !asked.did.has(k)));
      const none = lost(left.filter((e) => !still.includes(e)));
      if (none.length > 0) {
        refused.push(...none);
        if (options.allOrNothing !== false) return { ok: false, refused };
        left = left.filter(([k]) => !none.some((r) => r.edit === k));
        continue;
      }
      const broken = signatureNotes(given.layout.filed.doc);
      const words = chartWordsLeft(given.layout.filed.doc, now.layout.filed.doc, shownCharts(now));
      return { ok: true, format: "deck", file: made.open.bytes, changes, moved, notes: [...notes, ...idle(still), ...followed, ...words, ...broken], refused };
    }
    refused.push(...(await blamed(left, outcome.refused, refusals)));
    if (options.allOrNothing !== false) return { ok: false, refused };
    const not = new Set(refused.map((r) => r.edit));
    left = left.filter(([k]) => !not.has(k));
  }
  return { ok: true, format: "deck", file, changes: [], moved: [], notes: [], refused };
}

/** The charts of a deck, each with its alternative text and the title of that. */
const shownCharts = ({ lines, layout }: LaidDeck): ShownChart[] =>
  lines.flatMap((l) => {
    const part = l.chart === undefined ? undefined : layout.filed.pieces.get(l.line)?.kept?.parts[0];
    return part === undefined ? [] : [{ line: l.line, part, beside: lines.flatMap((x) => (x.kind === "alt" && x.under === l.line ? [{ line: x.line, text: x.text.replace(/^[^:]*: ?/u, "") }] : [])) }];
  });

/** The charts of a deck's file by the names that edits give them; null for one that does not open. */
export async function chartsInDeck(file: Uint8Array): Promise<{ readonly doc: OpenDocument; readonly charts: readonly NamedChart[] } | null> {
  const opened = openedDeck(file);
  if (!opened.ok) return null;
  const laid = await opened.file.laid();
  return { doc: laid.layout.filed.doc, charts: shownCharts(laid).map(({ line, part }) => ({ id: line, line, part })) };
}

/** A note for each edit that changed nothing. */
const idle = (edits: Numbered): Note[] =>
  edits.map(([k]) => ({ code: "nothing_to_change", line: null, said: `Edit ${k} changed nothing: the file has already what it asks for.` }));

/** The edits made in passes from the file as it was given, or why not all of them can be. */
async function tried({ file, layout, lines, masters, options }: Given, edits: Numbered): Promise<Outcome> {
  const asked = written(layout.base, { lines, masters }, edits);
  if (asked.refused.length > 0) return { ok: false, refused: asked.refused };
  const place = placeOf(file.open, { author: options.author, pictures: asked.pictures, onlyAsked: options.onlyAsked !== false, ...(options.now === undefined ? {} : { now: options.now }) });
  // The side store of this place names the units of the file as the one the lines were read from did: by the file alone.
  let base: DeckBase = layout.base;
  let files = asked.files;
  let prev: Before | null = null;
  const notes: Note[] = [];
  let editOf = (at: At): number | null => (at.line === null ? null : (asked.from.get(at.file)?.[at.line - 1]?.at(-1) ?? null));
  // A slide that waits for a later pass has another file there, by the slides made before it: each by the first it had.
  let firstOf = new Map<string, string>();
  for (let n = 0; n < PASSES; n++) {
    const pass: PassDone | null = await passed(place, base, files, prev);
    if (pass === null) return { ok: false, refused: [{ edit: null, code: "check_failed", said: faultSaid(null) }] };
    const was = new Map([...pass.moved].map(([from, to]) => [to, from] as const));
    const refused = refusedBy(pass, (file) => was.get(file) ?? file, editOf, (file) => firstOf.get(file) ?? file, asked);
    if (refused.length > 0) return { ok: false, refused };
    // What a line was read as, where that is not what it says.
    notes.push(...pass.noted.flatMap(({ at, note }) => (editOf(at) === null ? [] : [{ code: "read_otherwise", line: null, said: `Edit ${editOf(at)}: ${problemSaid(note).said}` }])));
    const { again } = pass;
    if (again === null) break;
    const now = pass.read.layout;
    const typed = [...asked.from].flatMap(([f, from]) => (asked.files.get(f) ?? "").split("\n").flatMap((t, k) => (from[k]?.at(-1) === undefined ? [] : [{ file: f, text: bare(t), edit: from[k]?.at(-1) ?? 0 }])));
    files = new Map([...now.files].flatMap(([f, x]) => (pass.files.has(f) ? [] : [[f, x.text] as const])).concat([...pass.files].flatMap(([f, t]) => (t === null ? [] : [[f, t] as const]))));
    const texts = files;
    const [before, first] = [firstOf, new Map<string, string>()];
    for (const [from, to] of pass.moved) first.set(to, before.get(from) ?? from);
    firstOf = first;
    // A later pass's line is the edit's whose words it holds: of several that wrote the same, the one of that slide.
    editOf = (at) => {
      const same = typed.filter((l) => l.text === bare((texts.get(at.file) ?? "").split("\n")[(at.line ?? 0) - 1] ?? ""));
      return (same.findLast((l) => l.file === (first.get(at.file) ?? at.file)) ?? same.at(-1))?.edit ?? null;
    };
    base = now.base;
    prev = { again, cut: pass.cut };
  }
  const remarked = madeAfterwards(place.written() ?? file.open.bytes, asked, options);
  if (!remarked.ok) return remarked;
  const { remarks } = remarked;
  if (remarked.bytes === file.open.bytes) return { ok: true, made: null, asked: { ...asked, remarks }, notes };
  const bytes = inItsLanguage(file, remarked.bytes);
  const made = openedDeck(bytes, { like: file });
  if (!made.ok) return { ok: false, refused: [{ edit: null, code: "check_failed", said: faultSaid(made.refused.said) }] };
  return { ok: true, made: made.file, asked: { ...asked, remarks }, notes };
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

/**
 * What a pass did not write, each by the edit it comes from. `was`: a file by the name that the pass was given it by; `first`:
 * by the one it had before all passes.
 */
function refusedBy(pass: PassDone, was: (file: string) => string, editOf: (at: At) => number | null, first: (file: string) => string, asked: Written): Refusal[] {
  const { failed } = pass.read.turned;
  if (failed.length > 0) return [{ edit: null, code: "check_failed", said: faultSaid(failed.join("; ")) }];
  const out = new Map<string, Refusal>();
  const add = (at: At, why: string): void => {
    // A reason that names no line of a slide that one edit wrote on is that edit's.
    const file = first(was(at.file));
    const all = new Set(asked.from.get(file)?.flat());
    const edit = editOf({ ...at, file: was(at.file) }) ?? asked.sheetEdit(file) ?? (all.size === 1 ? ([...all][0] ?? null) : null);
    const said = problemSaid(why);
    out.set(`${edit} ${said.said}`, { edit, ...said });
  };
  for (const q of pass.problems) add(q.at, q.why);
  for (const { change, why } of pass.done.refused) add(change.at, why);
  return [...out.values()];
}
