// diffFolder: the agent's folder against the base the host rendered, as the changes the save writes, the problems
// that refuse it, and the repairs with one right reading. Pure: the session reads the files, parses them, and
// passes their lines.
import type { InlineToken } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import type {
  FolderBase,
  FolderChange,
  FolderLine,
  FolderNote,
  FolderProblem,
  FolderSwitches,
} from "@agentic-office/contracts/folder";

import { baseView, type BaseView } from "./base.ts";
import { diffAttach } from "./attach.ts";
import { keepCaptions } from "./captions.ts";
import { Collect } from "./collect.ts";
import { repairAnchors } from "./repair.ts";
import { Places } from "./places.ts";
import { readPlacements } from "./placements.ts";
import { ownAsked, ownMade } from "./own-made.ts";
import { readLists } from "./lists.ts";
import { checkSpine } from "./moves.ts";
import { checkAnchors, seqOf } from "./seq.ts";
import { lastLineMoves } from "./last.ts";
import { holdSources } from "./sources.ts";
import { readLooks } from "./looks.ts";
import { diffStyles, STYLES_FILE } from "./styles.ts";
import { passNotes } from "./notes.ts";
import { readNoteRefs, readNotes, unreferenced, type NotesRead } from "./new-notes.ts";
import { readOutlines, type Outlined } from "./outline.ts";
import { quoteKinds, typeQuotes } from "./quotes.ts";
import { NOTES_FILE } from "../parse/file.ts";
import type { TableKeep } from "./table-keep.ts";
import { walkSeq } from "./walk.ts";

export { likeness, RESTORE_AT, AMBIGUOUS_WITHIN } from "./repair.ts";
export { blockContent, blockText, lineText, rowText } from "./line.ts";
export { counted } from "./seq.ts";
export { FACTS, tagOf } from "./block.ts";
export { LIKE, withoutFaces } from "./faces.ts";
export { readLook } from "./looks.ts";
export { normalizedText, readFolderFile } from "./read.ts";
export { isBody } from "./base.ts";
export { STYLES_FILE } from "./styles.ts";
export { keptStyles } from "./styles-kept.ts";
export { Places, WHOLE } from "./places.ts";
export type { TableKeep } from "./table-keep.ts";
export { numberedLine, typedForm, withoutTypedLabel } from "./lists.ts";
export { typedPages } from "./copies.ts";
export { outlined } from "./outline.ts";

export interface FolderDiff {
  readonly changes: readonly FolderChange[];
  readonly problems: readonly FolderProblem[];
  readonly notes: readonly FolderNote[];
  /** Which changes and problems go together. */
  readonly places: Places;
  /** The engine's keeps of the tables the changes change, which are no change of the agent's (table-keep.ts). */
  readonly keeps: readonly TableKeep[];
  /** The notes.md lines of new notes, as "file:line", and the references of notes deleted there (new-notes.ts). */
  readonly newNotes: Pick<NotesRead, "lines" | "dropped">;
  /** The new lines an outline numbered, as "file:line", with their level and the number typed (outline.ts). */
  readonly outlined: ReadonlyMap<string, { readonly level: number; readonly label: string }>;
}

/**
 * A read-only file whose lines differ is put back from the base, and noted. `open`: files
 * read on their own, which the fence passes over.
 */
function fence(
  view: BaseView,
  now: ReadonlyMap<string, readonly FolderLine[]>,
  out: Collect,
  open: ReadonlySet<string>,
): void {
  for (const [path, was] of view.readOnly) {
    if (open.has(path)) continue;
    const lines = now.get(path);
    if (lines === undefined) continue;
    const strip = (l: FolderLine): string => JSON.stringify({ ...l, at: null });
    const k = was.findIndex((l, i) => lines[i] === undefined || strip(l) !== strip(lines[i]));
    if (k >= 0 || lines.length !== was.length)
      out.notes.push({
        note: "read_only_restored",
        at: { file: path, line: (k < 0 ? was.length : k) + 1 },
      });
  }
}

/** The atoms the agent's editable lines hold as often as the base's: one gone from its place went to another. */
function heldAtoms(view: BaseView, now: ReadonlyMap<string, readonly FolderLine[]>): Set<string> {
  const count = (lines: readonly FolderLine[]): Map<string, number> => {
    const n = new Map<string, number>();
    const add = (tokens: readonly InlineToken[]): void => {
      for (const t of tokens)
        if (t.t === "atom") n.set(t.token, (n.get(t.token) ?? 0) + 1);
        else if (t.t === "link") add(t.children);
    };
    for (const l of lines)
      if (l.kind === "block") add(l.text);
      else if (l.kind === "row") l.cells.flat().forEach(add);
    return n;
  };
  const files = [...view.files.values()].flat().map((f) => f.path);
  const base = count([...view.entries.values()].map((e) => e.line));
  const agent = count(files.flatMap((f) => now.get(f) ?? []));
  return new Set([...base].flatMap(([a, k]) => ((agent.get(a) ?? 0) >= k ? [a] : [])));
}

/**
 * `parsed`: the parser's problems with the editable files, which the save reports beside these. A line one names gives
 * no change, and its block is not taken for deleted, since the line is still there. `styles`: styles.md as the
 * agent left it, whose style lines space their styles (diff/styles.ts) when the base gives it as writable.
 */
export function diffFolder(
  base: FolderBase,
  now: ReadonlyMap<string, readonly FolderLine[]>,
  sw: FolderSwitches,
  parsed: readonly FolderProblem[] = [],
  styles?: string,
  tracked = false,
  keptBefore: ReadonlySet<AnchorId> = new Set(),
  keptNow: ReadonlySet<AnchorId> = new Set(),
): FolderDiff {
  const view = { ...baseView(base), tracked, keptBefore, keptNow };
  const out = new Collect(base.files.map((f) => f.path));
  const spaced = base.files.some((f) => f.path === STYLES_FILE && f.writable === true);
  fence(view, now, out, new Set(spaced ? [STYLES_FILE] : []));
  const first = out.problems.length;
  const notes = readNotes(view, now, sw.notes === "edit" && sw.expressible.has("insert_note"));
  const used = new Set<string>();
  const outlinedLines: Outlined = new Map();
  const elsewhere = heldAtoms(view, now);
  const quotes = sw.voice === "ao" ? quoteKinds(base) : null;
  const places = new Places();
  const owning = ownAsked(view, now);
  for (const group of view.groups.keys()) {
    // notes.md, editable where a note's words may change, passes on only what a note line can write (notes.ts).
    const into = group === NOTES_FILE ? new Collect(base.files.map((f) => f.path)) : out;
    const seq = seqOf(view, group, now, parsed);
    checkAnchors(view, seq, into);
    readPlacements(view, seq, into, owning);
    if (sw.expressible.has("set_list")) readOutlines(seq, outlinedLines, into);
    readLists(seq, into);
    readLooks(seq);
    checkSpine(view, seq, into);
    lastLineMoves(view, seq, into);
    const deleted = repairAnchors(view, seq, into);
    places.add(view, seq, parsed);
    if (quotes !== null) typeQuotes(view, seq, quotes, into);
    readNoteRefs(seq, notes, used, into);
    walkSeq(view, seq, deleted, sw, elsewhere, into);
    diffAttach(view, seq, sw.expressible, into);
    if (sw.voice === "ao") keepCaptions(view, seq, into);
    if (into !== out) passNotes(view, into, now, out, notes.dropped);
  }
  unreferenced(notes, used, out);
  ownMade(view, out);
  holdSources(view, now, out);
  if (spaced) {
    const d = diffStyles(base, styles, restyled(out.result().changes));
    out.problems.splice(first, 0, ...d.problems);
    out.notes.push(...(d.notes ?? []));
    for (const c of d.changes) out.change(out.key(c.at), c);
  }
  for (const [p, a] of out.pinned) places.pinned.set(p, a);
  for (const ats of out.joined) places.join(ats);
  for (const [a, at] of out.follows) places.follow(a, at);
  return {
    ...out.result(),
    places,
    keeps: out.keeps,
    newNotes: { lines: notes.lines, dropped: notes.dropped },
    outlined: outlinedLines,
  };
}

/** The blocks the body's changes delete, restyle or put in a list or out of one. */
function restyled(changes: readonly FolderChange[]): Set<string> {
  return new Set(
    changes.flatMap((c) =>
      c.c === "deleted"
        ? c.anchors
        : c.c === "format"
          ? c.ops.flatMap((op) =>
              (op.op === "set_style" || op.op === "set_list") && "anchor" in op ? [op.anchor] : [],
            )
          : [],
    ),
  );
}
