// A save's read: each document's folder read through the store, a read-only file whose hash differs from the base's
// put back from the base (a second fence, behind a host's hook), every file parsed, and diffFolder over the lines. A
// file the agent added is not read, but notes.md where the folder has none and a save can add a note: its lines are
// the new notes (diff/new-notes.ts).
import type {
  FolderFile,
  FolderLine,
  FolderNote,
  FolderProblem,
} from "@agentic-office/contracts/folder";
import {
  askedOnly,
  diffFolder,
  normalizedText,
  readFolderFile,
  STYLES_FILE,
  typedOver,
  typedPages,
  untouched,
  type FolderDiff,
  type Places,
  type TableKeep,
  type Untouched,
} from "../docx/diff/index.ts";
import { giveWay, inTurns } from "@agentic-office/contracts/turns";
import { readSteps } from "../docx/diff/read.ts";
import { HEADER_FOOTER_FILE, NOTES_FILE } from "../docx/parse/file.ts";
import { baseView, readOfFile } from "../docx/diff/base.ts";
import { pastContents } from "../docx/diff/contents-lines.ts";
import { pastObjects } from "../docx/diff/object-lines.ts";
import { captionLabels, typedCaptions } from "../docx/diff/typed-captions.ts";
import { linesApart } from "../docx/parse/joined.ts";
import { itemsOnLine } from "../docx/render/properties.ts";
import { folderFile } from "./file.ts";
import type { DocFolder, DocSave, SessionState } from "./types.ts";

export interface ReadDoc extends DocSave {
  readonly problems: readonly FolderProblem[];
  /** The changes with the looks of styles.md written through the lines of a save that holds these back. */
  readonly without: FolderDiff["without"];
  /** Each file's lines as the save read them, each note mark the number its note has in the base. */
  readonly lines: ReadonlyMap<string, readonly FolderLine[]>;
  /** Which changes and problems go together. */
  readonly places: Places;
  /** The engine's keeps, which go with the changes they follow and are none of them. */
  readonly keeps: readonly TableKeep[];
  /** The notes.md lines of new notes, and the references of notes deleted there (diff/new-notes.ts). */
  readonly newNotes: FolderDiff["newNotes"];
  /** The note marks a line shows that the save read as others (diff/note-names.ts). */
  readonly marksOn: FolderDiff["marksOn"];
  /** The new lines an outline numbered (diff/outline.ts). */
  readonly outlined: FolderDiff["outlined"];
  /** The new lines numbered by hand between a list's items (diff/lettered.ts). */
  readonly lettered: FolderDiff["lettered"];
  /** The new headings whose typed number is their list's (diff/heading-number.ts). */
  readonly headed: FolderDiff["headed"];
  /** The blocks of the lines with no anchor that are read as them (diff/typed-again.ts, repair.ts). */
  readonly given: FolderDiff["given"];
  /** The places nobody touched a line of, where a save changes nothing (session/unasked.ts). */
  readonly untouched: Untouched;
}

/**
 * Every folder as the save reads it, with the line breaks put back that were lost beside a ↳ line, where the read then
 * finds no problem; else each folder as its files stand, so that a refusal's line numbers are theirs.
 */
export async function readFolders(st: SessionState): Promise<ReadDoc[]> {
  const read = async (apart: boolean): Promise<ReadDoc[]> => {
    const docs: ReadDoc[] = [];
    for (const d of st.docs) docs.push(await readFolder(st, d, apart));
    return docs;
  };
  const docs = await read(true);
  const put = docs.some((d) => d.notes.some((n) => n.note === "line_apart"));
  return put && docs.some((d) => d.problems.length > 0) ? read(false) : docs;
}

/** A file's text with its lost line breaks put back, or as it is where none was; each put back noted. */
function broken(f: FolderFile, text: string, noted: FolderNote[]): string {
  if (text === f.text) return text;
  const r = linesApart(normalizedText(f.text), normalizedText(text));
  for (const line of r.at) noted.push({ note: "line_apart", at: { file: f.path, line } });
  return r.at.length === 0 ? text : r.text;
}

/** A file's lines with those of a table of contents and those beside an object where a save reads them. */
const placedBy = readOfFile<{ readonly list: ReturnType<typeof pastContents>; readonly read: ReturnType<typeof pastObjects> }>();

async function readFolder(st: SessionState, d: DocFolder, apart: boolean): Promise<ReadDoc> {
  const stored = new Map((await st.store.read(d.file)).map((f) => [f.path, f] as const));
  const agent = new Map<string, string>();
  const lines = new Map<string, readonly FolderLine[]>();
  const parsed: FolderProblem[] = [];
  const noted: FolderNote[] = [];
  const restore: FolderFile[] = [];
  const labels = captionLabels(d.base.files);
  // The view of the base reads every file of it, so each is read before, in steps.
  for (const f of d.base.files) await inTurns(readSteps(f, f.text));
  const view = baseView(d.base);
  const lists = JSON.stringify((d.base.spans ?? []).flatMap((s) => (s.rebuilt === true ? [s.anchors] : [])));
  for (const f of d.base.files) {
    const now = stored.get(f.path);
    const wrote = now?.text ?? f.text;
    const text = apart && f.editable ? broken(f, wrote, noted) : wrote;
    agent.set(f.path, text);
    // A writable file, styles.md when a save can space a style, is read on its own (docx/diff/styles.ts).
    const fenced = !f.editable && f.writable !== true;
    if (fenced && now !== undefined && now.sha256 !== f.sha256) restore.push(f);
    await giveWay();
    const r = await inTurns(readSteps(f, text));
    // A typed page field reads as the field the save writes, its stored result in it (diff/copies.ts).
    const paged =
      f.path === HEADER_FOOTER_FILE && f.editable
        ? typedPages(r.lines, readFolderFile(f, f.text).lines, d.base.pageCount ?? 1)
        : f.editable && text !== f.text
          ? typedCaptions(
              typedOver(r.lines, readFolderFile(f, f.text).lines, st.switches.expressible),
              readFolderFile(f, f.text).lines,
              labels,
            )
          : r.lines;
    if (!f.editable) {
      lines.set(f.path, paged);
      continue;
    }
    const { list, read } = placedBy(view, f.path, paged, [lists, r.problems], () => {
      const list = pastContents(d.base.spans, () => readFolderFile(f, f.text).lines, paged, r.problems);
      return { list, read: pastObjects(d.base, list.lines) };
    });
    lines.set(f.path, read.lines);
    for (const at of list.typed) noted.push({ note: "contents_typed", at });
    for (const at of read.past) noted.push({ note: "past_object", at });
    parsed.push(...list.problems);
    noted.push(...r.notes);
  }
  if (restore.length > 0) await st.store.write(d.file, restore);
  const made = stored.get(NOTES_FILE);
  const notes = st.switches.notes === "edit" && st.switches.expressible.has("insert_note");
  if (made !== undefined && notes && !lines.has(NOTES_FILE)) {
    const r = readFolderFile(folderFile(NOTES_FILE, "", null), made.text);
    lines.set(NOTES_FILE, r.lines);
    agent.set(NOTES_FILE, made.text);
    parsed.push(...r.problems);
  }
  const tracked = d.header.mode === "tracked";
  const styles = agent.get(STYLES_FILE);
  await giveWay();
  const diff = await inTurns(
    diffFolder(d.base, lines, st.switches, parsed, styles === undefined ? undefined : itemsOnLine(styles), tracked, d.kept, d.keptNow),
  );
  await giveWay();
  const still = untouched(d.base, agent);
  const asked = askedOnly(d.base, agent, still, diff.newNotes.dropped.size > 0);
  return {
    doc: d,
    agent,
    lines: diff.lines,
    marksOn: diff.marksOn,
    changes: asked(diff.changes),
    without: (held) => asked(diff.without(held)),
    notes: [...noted, ...diff.notes],
    problems: [...parsed, ...diff.problems],
    places: diff.places,
    keeps: diff.keeps,
    newNotes: diff.newNotes,
    outlined: diff.outlined,
    lettered: diff.lettered,
    headed: diff.headed,
    given: diff.given,
    untouched: still,
  };
}
