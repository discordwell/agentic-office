// What the agent changed in a PDF's folder: each field line whose value differs from its layout, as a fill, or for
// a place a page prints for an answer as the note item written in it; each note line changed, gone or new, as a
// note item. A line the save cannot read is a problem with its whole reason and what to write instead; the rest
// still goes. A field line that is gone changes nothing.
import type { PdfAnnotateItem, PdfFillValue } from "@agentic-office/contracts";
import type { NoteInk } from "@agentic-office/types";
import { wireValue, type FieldEntry } from "./fields.ts";
import { newNote } from "./new-note.ts";
import { noteMiss } from "./note-miss.ts";
import {
  inkWords,
  printedMarkOf,
  printedMarkWhy,
  type NoteEntry,
  type PrintedMark,
} from "./notes.ts";
import { stampsDiff, type LaidStamps } from "./stamps.ts";

export type FolderFile = "fields.md" | "notes.md";

/** A line the save did not write: where, what it names, and why with what to write instead. */
export interface Problem {
  readonly file: FolderFile;
  /** null: a line that is gone. */
  readonly line: number | null;
  readonly name: string;
  readonly why: string;
}

export interface Fill {
  readonly entry: FieldEntry;
  readonly line: number;
  readonly value: PdfFillValue;
  /** The value as the line holds it. */
  readonly text: string;
}

export interface NoteChange {
  /** null: a removal, whose line is gone. */
  readonly line: number | null;
  readonly item: PdfAnnotateItem;
  /** What a receipt names it by. */
  readonly name: string;
  /** The folder's line, kept in the next layout when the save does not write it. */
  readonly text: string | null;
  /** The file its line is in: notes.md, or fields.md for a value written in a printed place. */
  readonly file: FolderFile;
  /** The anchor of the printed place it is written in; null for a note of notes.md. */
  readonly place: string | null;
  /** A removed note's author, which the receipt names. */
  readonly author?: string;
}

const ANCHORED = /^\{([^}\s]*)\}/u;
/** `remove {anchor}` removes that note, another's too; `remove notes by "Name"` every note signed with that name. */
const REMOVE = /^remove \{([^}\s]+)\}$/u;
const REMOVE_BY = /^remove notes by "([^"]+)"$/u;
const skipped = (line: string): boolean => line.trim() === "" || line.startsWith("#");
const short = (s: string): string => (s.length <= 48 ? s : `${s.slice(0, 47).trimEnd()}…`);
/** A note change whose line is in notes.md. */
const IN_NOTES = { file: "notes.md", place: null } as const;

/**
 * A place's new value: written into the place, in place of the answer written into the page there, or as a change of
 * the note of ours typed in it; taken out when the value is emptied or the square unticked, by the place's anchor for
 * an answer in the page. A ticked square is a cross, its text "X".
 */
function placeChange(
  e: FieldEntry,
  k: number,
  now: string,
  line: string,
): NoteChange | string | null {
  const v = wireValue(e.kind, now);
  if (!v.ok) return `"${now}" is not a box's word: ${v.instead}`;
  const note = e.place?.note ?? null;
  const expect = e.place?.text ?? "";
  const text = v.value === true ? "X" : typeof v.value === "string" ? v.value : null;
  const base = { line: k, name: e.name, text: line, file: "fields.md" as const, place: e.anchor };
  if (text === null) {
    if (note !== null) return { ...base, item: { remove: note, expect } };
    return expect === "" ? null : { ...base, item: { remove: e.anchor, expect } };
  }
  if (note === null) return { ...base, item: { note: text, field: e.anchor, printed: true } };
  return { ...base, item: { change: note, note: text, expect } };
}

/**
 * The value typed after a line's prefix. A second colon right against the prefix's own, "Date of birth:: 4 May 1971",
 * is the label's typed twice, no part of the value; one set after a space, ": : 4", is the value's.
 */
const typedAfter = (rest: string): string => rest.replace(/^:(?=\s|$)/u, "").trim();

export function fieldsDiff(
  text: string,
  entries: readonly FieldEntry[],
): {
  readonly fills: Fill[];
  readonly places: NoteChange[];
  readonly problems: Problem[];
  readonly gone: number;
} {
  const byAnchor = new Map(entries.map((e) => [e.anchor, e] as const));
  const seen = new Map<string, number>();
  const fills: Fill[] = [];
  const places: NoteChange[] = [];
  const problems: Problem[] = [];
  const problem = (line: number, name: string, why: string): void => {
    problems.push({ file: "fields.md", line, name, why });
  };
  for (const [i, line] of text.split("\n").entries()) {
    const k = i + 1;
    if (skipped(line)) continue;
    const anchor = ANCHORED.exec(line)?.[1];
    const e = anchor === undefined ? undefined : byAnchor.get(anchor);
    if (e === undefined) {
      problem(
        k,
        short(line),
        anchor === undefined
          ? "a line of fields.md starts with its field's {anchor}: a note goes in notes.md, as `on {anchor}: text`"
          : `no field has the anchor {${anchor}}: keep each line's anchor as the layout gave it`,
      );
      continue;
    }
    const twice = seen.get(e.anchor);
    seen.set(e.anchor, twice ?? k);
    if (twice !== undefined) {
      problem(k, e.name, `line ${twice} holds this field too: keep one line a field`);
      continue;
    }
    if (!line.startsWith(e.prefix)) {
      problem(
        k,
        e.name,
        `the words before its value changed: keep \`${e.prefix}\` and change only what follows it`,
      );
      continue;
    }
    const now = typedAfter(line.slice(e.prefix.length));
    // A folder laid out by an ao that wrote a line break as " / " holds an untouched value so.
    if (now === e.value.trim() || now === e.value.replaceAll("\\n", " / ").trim()) continue;
    if (e.why !== null) {
      problem(k, e.name, `${e.why}, so it cannot be filled: leave it as it was, and tell the user`);
      continue;
    }
    if (e.place !== undefined) {
      const c = placeChange(e, k, now, line);
      if (typeof c === "string") problem(k, e.name, c);
      else if (c !== null) places.push(c);
      continue;
    }
    const v = wireValue(e.kind, now);
    if (v.ok) fills.push({ entry: e, line: k, value: v.value, text: now });
    else problem(k, e.name, `"${now}" is not a box's word: ${v.instead}`);
  }
  return { fills, places, problems, gone: entries.filter((e) => !seen.has(e.anchor)).length };
}

function changed(
  e: NoteEntry,
  k: number,
  now: string,
  problems: Problem[],
  ink: NoteInk | null,
): NoteChange | null {
  const problem = (why: string): null => {
    problems.push({ file: "notes.md", line: k, name: `{${e.anchor}}`, why });
    return null;
  };
  if (!e.mine)
    return problem("it is another's, read only: add a note of yours as a new line instead");
  if (now === "") return problem("a note needs text: delete its line to remove it");
  return {
    line: k,
    item: { change: e.anchor, note: now, expect: e.text, ...(ink === null ? {} : { ink }) },
    name: `{${e.anchor}}`,
    text: null,
    ...IN_NOTES,
  };
}

/**
 * A line of a note of ours whose ink word after its kind names another ink: its text and that ink; null where its
 * prefix is otherwise changed, or names no ink.
 */
function reinked(e: NoteEntry, line: string): { text: string; ink: NoteInk } | null {
  if (e.ink === undefined) return null;
  const head = e.prefix.slice(0, e.ink.at);
  const tail = e.prefix.slice(e.ink.at + inkWords(e.ink.ink).length);
  if (!line.startsWith(head)) return null;
  const m = / in (red|blue|green|purple|orange)(?=[ ,:])/uy.exec(line.slice(head.length));
  const rest = line.slice(head.length + (m?.[0].length ?? 0));
  if (m === null || !rest.startsWith(tail)) return null;
  return { text: rest.slice(tail.length).trim(), ink: m[1] as NoteInk };
}

/** Why another's note whose line is gone stays, and the line that removes it. */
function keptWhy(e: NoteEntry): string {
  const who = e.author === undefined ? "another" : e.author;
  const all = e.author === undefined ? "" : `, or \`remove notes by "${e.author}"\` for every note signed so`;
  return `it is ${who}'s note, removed only when a line asks: write \`remove {${e.anchor}}\`${all}; else it stays`;
}

/** `: they are signed "Ann Lee" and "R. Ode"`, the names a `remove notes by` line may take; "" for none. */
function signers(entries: readonly NoteEntry[]): string {
  const names = [...new Set(entries.flatMap((e) => e.author ?? []))].map((n) => `"${n}"`);
  if (names.length === 0) return "";
  return `: they are signed ${names.length === 1 ? "" : `${names.slice(0, -1).join(", ")} and `}${names.at(-1) ?? ""}`;
}

/**
 * The notes `remove` lines ask taken out, each by the line that asks: `remove {anchor}` for one, `remove notes by
 * "Name"` for every note signed with that name. A line that names no note is a problem.
 */
function removals(
  text: string,
  entries: readonly NoteEntry[],
  problem: (line: number | null, name: string, why: string) => void,
): Map<string, number> {
  const out = new Map<string, number>();
  for (const [i, raw] of text.split("\n").entries()) {
    const line = raw.trim();
    const one = REMOVE.exec(line)?.[1];
    const by = REMOVE_BY.exec(line)?.[1];
    const hits = entries.filter((e) => e.anchor === one || (by !== undefined && e.author === by));
    if (one === undefined && by === undefined) continue;
    if (hits.length === 0)
      problem(
        i + 1,
        short(line),
        one !== undefined ? `no note has the anchor {${one}}` : `no note is signed "${by ?? ""}"${signers(entries)}`,
      );
    for (const e of hits) if (!out.has(e.anchor)) out.set(e.anchor, i + 1);
  }
  return out;
}

/**
 * notes.md against its layout: the notes, and the stamp lines after them (stamps.ts), which a save sends apart. A line
 * asking for a printed highlight or underline is a problem, and in `marks` with the two lines it stands for, whose
 * advice a save words again once it has tried them (cli's pdf/printed-marks.ts).
 */
export function notesDiff(
  text: string,
  entries: readonly NoteEntry[],
  laid: LaidStamps,
): {
  readonly notes: NoteChange[];
  readonly stamps: NoteChange[];
  readonly problems: Problem[];
  readonly marks: { readonly line: number; readonly mark: PrintedMark }[];
} {
  const stampLines: { line: number; text: string }[] = [];
  const byAnchor = new Map(entries.map((e) => [e.anchor, e] as const));
  const seen = new Set<string>();
  const notes: NoteChange[] = [];
  const problems: Problem[] = [];
  const marks: { line: number; mark: PrintedMark }[] = [];
  const problem = (line: number | null, name: string, why: string): void => {
    problems.push({ file: "notes.md", line, name, why });
  };
  const asked = removals(text, entries, problem);
  for (const [i, line] of text.split("\n").entries()) {
    const k = i + 1;
    if (skipped(line) || REMOVE.test(line.trim()) || REMOVE_BY.test(line.trim())) continue;
    const anchor = ANCHORED.exec(line)?.[1];
    if (anchor === undefined && line.trim().startsWith("stamp ")) {
      stampLines.push({ line: k, text: line });
      continue;
    }
    if (anchor === undefined) {
      const item = newNote(line.trim());
      const mark = item === null ? printedMarkOf(line.trim()) : null;
      if (mark !== null) marks.push({ line: k, mark });
      if (item === null)
        problem(
          k,
          short(line),
          (mark === null ? noteMiss(line.trim()) : printedMarkWhy(mark, { how: "both" })) ??
            'a new note is a line `on {anchor}: text`, `on page 3 "words": text`, `on page 3 level with "words": text` or `on page 3, 40% down: text`, any one after `printed ` for text on the page or `icon `, and quoted words after `highlight ` or `underline ` too, each with an ink after it if you like (`icon in blue `: red, blue, green, purple, orange); a reply is `reply on {anchor}: text`',
        );
      else notes.push({ line: k, item, name: "new note", text: line, ...IN_NOTES });
      continue;
    }
    const e = byAnchor.get(anchor);
    if (e === undefined || seen.has(anchor)) {
      problem(
        k,
        short(line),
        e === undefined ? `no note has the anchor {${anchor}}` : "another line holds this note too",
      );
      continue;
    }
    seen.add(anchor);
    if (asked.has(e.anchor)) continue;
    const re = reinked(e, line);
    if (!line.startsWith(e.prefix) && re === null) {
      const ink =
        e.ink === undefined
          ? ""
          : ", but for an ink after its kind (red, blue, green, purple, orange)";
      // A note keeps its place: one moved is a new line, its old line deleted, which the last words say.
      const move = e.mine ? "; to move it, delete its line and write a new note at the other words" : "";
      problem(k, `{${anchor}}`, `the words before its text changed: keep \`${e.prefix}\`${ink}${move}`);
      continue;
    }
    const now = re?.text ?? line.slice(e.prefix.length).trim();
    const ink = re !== null && re.ink !== e.ink?.ink ? re.ink : null;
    if (now === e.text.trim() && ink === null) continue;
    const c = changed(e, k, now, problems, ink);
    if (c !== null) notes.push(c);
  }
  const going = new Set(
    entries.filter((x) => asked.has(x.anchor) || (x.mine && !seen.has(x.anchor))).map((x) => x.anchor),
  );
  for (const e of entries.filter((x) => going.has(x.anchor) || !seen.has(x.anchor))) {
    const line = asked.get(e.anchor) ?? null;
    if (!going.has(e.anchor)) {
      problem(null, `{${e.anchor}}`, keptWhy(e));
      continue;
    }
    // Another's note goes with its replies, or a reply would answer no note.
    const left = entries.filter((r) => r.replyTo === e.anchor && !going.has(r.anchor));
    if (!e.mine && left.length > 0) {
      const named = left.map((r) => `{${r.anchor}}`).join(", ");
      const first = left[0]?.anchor ?? "";
      const why = `its replies ${named} would answer no note: remove them too, \`remove {${first}}\`, or keep it`;
      problem(line, `{${e.anchor}}`, why);
      continue;
    }
    notes.push({
      line,
      item: { remove: e.anchor, expect: e.text },
      name: `{${e.anchor}}`,
      text: null,
      ...IN_NOTES,
      ...(e.author === undefined ? {} : { author: e.author }),
    });
  }
  const s = stampsDiff(stampLines, laid);
  return { notes, stamps: s.stamps, problems: [...problems, ...s.problems], marks };
}
