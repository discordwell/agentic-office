// A save's read: each document's folder read through the store, a read-only file whose hash differs from the base's
// put back from the base (a second fence, behind a host's hook), every file parsed, and diffFolder over the lines. A
// file the agent added is not read.
import type {
  FolderFile,
  FolderLine,
  FolderNote,
  FolderProblem,
} from "@agentic-office/contracts/folder";
import {
  diffFolder,
  readFolderFile,
  STYLES_FILE,
  typedPages,
  type Places,
  type TableKeep,
} from "../docx/diff/index.ts";
import { HEADER_FOOTER_FILE } from "../docx/parse/file.ts";
import type { DocFolder, DocSave, SessionState } from "./types.ts";

export interface ReadDoc extends DocSave {
  readonly problems: readonly FolderProblem[];
  /** Each file's lines as the save read them. */
  readonly lines: ReadonlyMap<string, readonly FolderLine[]>;
  /** Which changes and problems go together. */
  readonly places: Places;
  /** The engine's keeps, which go with the changes they follow and are none of them. */
  readonly keeps: readonly TableKeep[];
}

export async function readFolder(st: SessionState, d: DocFolder): Promise<ReadDoc> {
  const read = new Map((await st.store.read(d.file)).map((f) => [f.path, f] as const));
  const agent = new Map<string, string>();
  const lines = new Map<string, readonly FolderLine[]>();
  const parsed: FolderProblem[] = [];
  const noted: FolderNote[] = [];
  const restore: FolderFile[] = [];
  for (const f of d.base.files) {
    const now = read.get(f.path);
    const text = now?.text ?? f.text;
    agent.set(f.path, text);
    // A writable file, styles.md when a save can space a style, is read on its own (docx/diff/styles.ts).
    const fenced = !f.editable && f.writable !== true;
    if (fenced && now !== undefined && now.sha256 !== f.sha256) restore.push(f);
    const r = readFolderFile(f, text);
    // A typed page field reads as the field the save writes, its stored result in it (diff/copies.ts).
    const paged =
      f.path === HEADER_FOOTER_FILE && f.editable
        ? typedPages(r.lines, readFolderFile(f, f.text).lines, d.base.pageCount ?? 1)
        : r.lines;
    lines.set(f.path, paged);
    if (f.editable) {
      parsed.push(...r.problems);
      noted.push(...r.notes);
    }
  }
  if (restore.length > 0) await st.store.write(d.file, restore);
  const tracked = d.header.mode === "tracked";
  const diff = diffFolder(
    d.base,
    lines,
    st.switches,
    parsed,
    agent.get(STYLES_FILE),
    tracked,
    d.kept,
    d.keptNow,
  );
  return {
    doc: d,
    agent,
    lines,
    changes: diff.changes,
    notes: [...noted, ...diff.notes],
    problems: [...parsed, ...diff.problems],
    places: diff.places,
    keeps: diff.keeps,
  };
}
