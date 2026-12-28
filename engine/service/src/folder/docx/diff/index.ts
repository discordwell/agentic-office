// diffFolder: the agent's folder against the base the host rendered, as the changes the save writes, the problems
// that refuse it, and the repairs with one right reading. Pure: the session reads the files, parses them, and
// passes their lines.
import type { InlineToken } from "@agentic-office/contracts";
import type { Steps } from "@agentic-office/contracts/turns";
import type { AnchorId } from "@agentic-office/types";
import type {
  FolderBase,
  FolderChange,
  FolderLine,
  FolderNote,
  FolderProblem,
  FolderSwitches,
  LineAt,
} from "@agentic-office/contracts/folder";

import { baseView, type BaseView } from "./base.ts";
import { altLines } from "./alt-lines.ts";
import { boxLines } from "./box-lines.ts";
import { diffAttach } from "./attach.ts";
import { readEvery } from "./attach-every.ts";
import { nestedLinesBack } from "./nested-again.ts";
import { objectLinesBack } from "./object-alone.ts";
import { undoneLines } from "./undone-lines.ts";
import { keepCaptions } from "./captions.ts";
import { tieCarried } from "./carried.ts";
import { Collect } from "./collect.ts";
import { heldAtoms } from "./held-atoms.ts";
import { withEmptied } from "./deletions.ts";
import { repairAnchors } from "./repair.ts";
import { remakeMerged } from "./row-spans.ts";
import { Places } from "./places.ts";
import { readPlacements } from "./placements.ts";
import { ownAsked, ownMade, ownShown } from "./own-made.ts";
import { readHandNumbered } from "./hand-numbered.ts";
import { readLettered } from "./lettered.ts";
import { listForms, readKinds } from "./relist.ts";
import { HeadingLinks } from "./heading-links.ts";
import { checkedLinks } from "./link-check.ts";
import { readHeadingNumbers, type Headed } from "./heading-number.ts";
import { readLists } from "./lists.ts";
import { checkSpine } from "./moves.ts";
import { rowsApart } from "./rows-leave.ts";
import { tableLinesBack } from "./table-lines-back.ts";
import { checkAnchors, seqOf, type Entry, type Seq } from "./seq.ts";
import { holdSources } from "./sources.ts";
import { readStyles } from "./given.ts";
import { movedLooks, readLooks } from "./looks.ts";
import { STYLES_FILE, stylesText } from "./styles.ts";
import { passNotes } from "./notes.ts";
import { markPassages } from "./passages.ts";
import { readNoteRefs, readNotes, unreferenced, type NotesRead } from "./new-notes.ts";
import { refFacts, withNewRefs } from "./new-refs.ts";
import { inTyped, nameNotes, type NoteNames } from "./note-names.ts";
import { readOutlines, type Outlined } from "./outline.ts";
import { quoteKinds, typeQuotes } from "./quotes.ts";
import { HEADER_FOOTER_FILE, NOTES_FILE } from "../parse/file.ts";
import type { TableKeep } from "./table-keep.ts";
import { typedAgain } from "./typed-again.ts";
import { closeBreaks } from "./typed-breaks.ts";
import { walkSeq } from "./walk.ts";

export { likeness, RESTORE_AT, AMBIGUOUS_WITHIN } from "./repair.ts";
export { blockContent, blockText, lineText, rowText, sameLine } from "./line.ts";
export { sameText } from "./units.ts";
export { headerAsked, tableTag } from "./table-tag.ts";
export { FACTS, keyOf, tagOf } from "./block.ts";
export { withoutWords } from "./kinds.ts";
export { LIKE, withoutFaces } from "./faces.ts";
export { readLook } from "./looks.ts";
export { normalizedText, readFolderFile } from "./read.ts";
export { isBody } from "./base.ts";
export { STYLES_FILE } from "./styles.ts";
export { keptStyles } from "./styles-kept.ts";
export { Places, WHOLE } from "./places.ts";
export type { TableKeep } from "./table-keep.ts";
export { kindOfLabel, numberedLine, typedForm, unspaced, withoutTypedLabel } from "./lists.ts";
export { typedPages } from "./copies.ts";
export { askedOnly, untouched, type Untouched } from "./untouched.ts";
export { typedOver } from "./typed-over.ts";
export { outlined } from "./outline.ts";

export interface FolderDiff {
  readonly changes: readonly FolderChange[];
  /** The changes with the looks of styles.md written through the lines of a save that holds these back (given.ts). */
  readonly without: (held: ReadonlySet<string>) => readonly FolderChange[];
  readonly problems: readonly FolderProblem[];
  readonly notes: readonly FolderNote[];
  /** Which changes and problems go together. */
  readonly places: Places;
  /** The engine's keeps of the tables the changes change, which are no change of the agent's (table-keep.ts). */
  readonly keeps: readonly TableKeep[];
  /** The notes.md lines of new notes, as "file:line", and the references of notes deleted there (new-notes.ts). */
  readonly newNotes: Pick<NotesRead, "lines" | "dropped">;
  /** The agent's lines as the save reads their notes, and the marks each shows otherwise (note-names.ts). */
  readonly lines: NoteNames["lines"];
  readonly marksOn: NoteNames["on"];
  /** The new lines an outline numbered, as "file:line", with their level and the number typed (outline.ts). */
  readonly outlined: ReadonlyMap<string, { readonly level: number; readonly label: string }>;
  /**
   * The lines numbered by hand as they are saved, by "file:line": between a list's items, "47A." (lettered.ts), or
   * among paragraphs the document numbers so (hand-numbered.ts).
   */
  readonly lettered: ReadonlyMap<string, readonly InlineToken[]>;
  /** The new headings whose typed number is read as their list's, by "file:line" (heading-number.ts). */
  readonly headed: Headed;
  /** The blocks of the lines typed with no anchor that are read as them, moved ones too, by "file:line". */
  readonly given: ReadonlyMap<string, AnchorId>;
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

/**
 * `parsed`: the parser's problems with the editable files, which the save reports beside these. A line one names gives
 * no change, and its block is not taken for deleted, since the line is still there. `styles`: styles.md as the
 * agent left it, whose style lines space their styles (diff/styles.ts) when the base gives it as writable.
 */
export function* diffFolder(
  base: FolderBase,
  typed: ReadonlyMap<string, readonly FolderLine[]>,
  sw: FolderSwitches,
  parsed: readonly FolderProblem[] = [],
  styles?: string,
  tracked = false,
  keptBefore: ReadonlySet<AnchorId> = new Set(),
  keptNow: ReadonlySet<AnchorId> = new Set(),
): Steps<FolderDiff> {
  const moved = movedLooks(base, styles);
  const view = {
    ...baseView(base),
    tracked,
    keptBefore,
    keptNow,
    movedLooks: moved,
    links: sw.expressible.has("set_link"),
    ...(sw.went === undefined ? {} : { went: sw.went }),
  };
  yield;
  const editable = sw.notes === "edit" && sw.expressible.has("insert_note");
  const undone = undoneLines(view, readEvery(view, nestedLinesBack(view, objectLinesBack(view, typed))));
  const names = nameNotes(view, undone.lines, parsed, editable);
  yield;
  const out = new Collect(base.files.map((f) => f.path));
  const lists = sw.expressible.has("set_list");
  const headings = new HeadingLinks(view, names.lines);
  const typedLinks = view.links ? checkedLinks(view, names.lines, headings, out) : names.lines;
  const closed = closeBreaks(view, lists ? listForms(view, typedLinks, out.notes) : typedLinks);
  yield;
  const marks = sw.voice === "ao" && sw.expressible.has("format_runs");
  const read = marks ? markPassages(view, closed, styles ?? stylesText(base), out.notes) : closed;
  const owning = ownAsked(view, read);
  const { now, shown } = ownShown(view, read, owning);
  yield;
  out.notes.push(...names.restored);
  const spaced = base.files.some((f) => f.path === STYLES_FILE && f.writable === true);
  fence(view, now, out, new Set(spaced ? [STYLES_FILE] : []));
  const first = out.problems.length;
  out.problems.push(...undone.problems);
  out.joined.push(...undone.joined);
  yield;
  const notes = readNotes(view, now, editable, names);
  const used = new Map<string, LineAt>();
  const outlinedLines: Outlined = new Map();
  const lettered = new Map<string, readonly InlineToken[]>();
  const headed: Headed = new Map();
  const atoms = heldAtoms(view, now);
  const quotes = sw.voice === "ao" ? quoteKinds(base, sw.onlyAsked) : null;
  const places = new Places();
  const seqs: Seq[] = [];
  for (const group of view.groups.keys()) {
    // notes.md, editable where a note's words may change, passes on only what a note line can write (notes.ts).
    const into = group === NOTES_FILE ? new Collect(base.files.map((f) => f.path)) : out;
    const seq = seqOf(view, group, now, [...parsed, ...undone.problems], undone.spared);
    seqs.push(seq);
    yield;
    checkAnchors(view, seq, into);
    if (group === "body") typedAgain(view, seq, into);
    tableLinesBack(view, seq, into);
    readPlacements(view, seq, into, owning);
    if (lists) readHandNumbered(seq, lettered);
    if (lists) readHeadingNumbers(seq, "words", headed);
    if (lists) readOutlines(seq, outlinedLines, into);
    if (lists) readHeadingNumbers(seq, "figures", headed);
    yield;
    readLists(seq, into, sw.onlyAsked);
    yield;
    if (lists) readLettered(seq, lettered);
    readLooks(seq);
    if (sw.expressible.has("set_box")) boxLines(seq, into);
    if (sw.expressible.has("set_alt")) altLines(seq, into);
    yield;
    checkSpine(view, seq, into);
    remakeMerged(view, seq);
    rowsApart(view, seq, into);
    const unread = seq.entries.filter((e) => e.base === null);
    const missing = repairAnchors(view, seq, into);
    // The rows whose anchors the line above gave back may be of a table whose line the agent left out too.
    const back = tableLinesBack(view, seq, into);
    readLooks({ ...seq, entries: [...back, ...unread.filter((e) => e.base !== null)] });
    yield;
    const gone = missing.filter((b) => !back.some((e) => e.base === b));
    const deleted = withEmptied(view, seq, gone);
    if (lists) readKinds(seq, into);
    places.add(view, seq, now, parsed);
    if (quotes !== null) typeQuotes(view, seq, quotes, into);
    readNoteRefs(seq, notes, used, into);
    yield;
    walkSeq(view, seq, deleted, sw, atoms, into);
    yield;
    diffAttach(view, seq, sw.expressible, into, now);
    yield;
    if (sw.voice === "ao" && sw.onlyAsked !== true) keepCaptions(view, seq, into);
    if (into !== out) passNotes(view, into, now, out, notes);
  }
  unreferenced(notes, used, out);
  // A new note's notes.md lines save with the line that holds its [^N], or wait with it; a line whose note's line no
  // save can read waits with that.
  for (const [token, note] of notes.fresh) {
    const on = used.get(token);
    if (on !== undefined) for (const at of note.at) places.ride(at, on);
  }
  for (const [at, on] of notes.waits) places.join([at, on]);
  yield;
  ownMade(view, out, shown);
  holdSources(view, now, seqs, out);
  yield;
  headings.put(out, places);
  const looks = spaced ? readStyles(base, styles, out, places) : null;
  out.problems.splice(first, 0, ...(looks?.diff.problems ?? []));
  out.notes.push(...(looks?.diff.notes ?? []));
  const problems = inTyped(out.problems, names.on);
  out.problems.forEach((p, k) => {
    const a = out.pinned.get(p);
    if (a !== undefined) places.pinned.set(problems[k] ?? p, a);
  });
  tieCarried(view, seqs, parsed, out);
  for (const at of out.alone) places.apart(at);
  for (const ats of out.joined) places.join(ats);
  for (const [a, at] of out.follows) places.follow(a, at);
  const { notes: told, changes } = out.result();
  yield;
  const facts = sw.expressible.has("set_ref") ? yield* refFacts(view, now) : null;
  yield;
  const without = (held: ReadonlySet<string>): readonly FolderChange[] => {
    const left = looks?.without(held) ?? changes;
    return facts === null ? left : withNewRefs(left, facts);
  };
  return {
    changes: without(new Set()),
    without,
    problems,
    notes: told,
    lines: now,
    marksOn: names.on,
    places,
    keeps: out.keeps,
    newNotes: { lines: notes.lines, dropped: notes.dropped },
    outlined: outlinedLines,
    lettered,
    headed,
    given: new Map(seqs.flatMap((seq) => seq.entries.flatMap(givenBack))),
  };
}

const NOTHING: [string, AnchorId][] = [];
const givenBack = ({ line, base, from, refused }: Entry): [string, AnchorId][] => {
  const b = base ?? from;
  return line.anchor !== "new" || b === undefined || refused
    ? NOTHING
    : [[`${line.at.file}:${line.at.line}`, b.anchor]];
};
