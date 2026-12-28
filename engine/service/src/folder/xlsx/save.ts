// A save of a workbook's folder: every changed line written, in the file on disk or in one a program holds. The renames
// and copies the rest is read against go first, each step's file laid out anew with the folder's lines kept; then every
// other line in one turn; then the sorts, as every other line names its cells as the folder showed them.
import type { Problem, SheetEdit, StateGiven } from "../../ao/xlsx/index.ts";
import { collectEdits } from "./collect.ts";
import { copiesCut, copiesFirst, filesCopied, inOrder, NOTHING, notTried, together, type Before } from "./copies-first.ts";
import { NONE_CUT, type Cut } from "./cut-edits.ts";
import { linesUnread } from "./going.ts";
import { filesKept, renamesFirst } from "./renames-first.ts";
import type { Sent } from "./send.ts";
import type { Now } from "./sheet-files.ts";
import { sortsLast, type Last } from "./sorts-last.ts";
import { turned, type Laid, type Turn, type Turned } from "./turn.ts";

/** The folder's files changed since it was laid out. */
export interface Files {
  readonly changed: readonly string[];
  readonly text: Now;
}

export interface Saving<L extends Laid> extends Omit<Turn<L>, "wrote"> {
  readonly files: Files;
  /** Edits that no line of the files asks, their cells named as `now` has them. */
  readonly beside?: readonly SheetEdit[];
  /** Every line names the rows and columns that `now` has, also where the save puts others in (lateLooks). */
  readonly asGiven?: boolean;
  /** The files to go on with once a step is made: `kept` is what they hold in the numbers and names of `after`. */
  stepped(after: L, kept: ReadonlyMap<string, string>): Files;
}

export interface Saved<L extends Laid> {
  /** The file and the files changed as the last turn read them: as given, or after the steps made first. */
  readonly now: L;
  readonly files: Files;
  /** The file before the sorts, and as the save leaves it. */
  readonly after: L;
  readonly end: L;
  readonly sent: Sent;
  /** The lines no edit was read from, and those that wait for them. */
  readonly problems: readonly Problem[];
  readonly notes: readonly string[];
  readonly cut: Cut;
  /** The states its cells are given, by the lines of the sheets' lists. */
  readonly states: readonly StateGiven[];
  /** Null where a step made first ended the save. */
  readonly last: Last<L> | null;
}

export async function saveBook<L extends Laid>(saving: Saving<L>): Promise<Saved<L>> {
  let { now, files } = saving;
  let before = null as Before | null;
  const turnOf = (): Turn<L> => ({ ...saving, now, wrote: files.text });
  for (;;) {
    const { changed, text } = files;
    const renames = before === null ? renamesFirst(now.layout, changed, text) : [];
    const copies = renames.length > 0 ? [] : copiesFirst(now.layout, changed, text, before);
    if (renames.length + copies.length === 0) break;
    const t: Turned<L> = await turned(turnOf(), [...renames, ...copies]);
    if (renames.length > 0 && t.sent.refused.length + t.cut.edits.length > 0)
      return { now, files, after: t.after, end: t.after, sent: t.sent, problems: t.waiting, notes: [], cut: t.cut, states: [], last: null };
    const kept =
      renames.length > 0
        ? filesKept(renames, changed, text)
        : filesCopied({ was: now.layout, now: t.after.layout }, t.sent, changed, text);
    before = {
      sent: together(before, copies.length === 0 ? t.sent : inOrder(t.sent)),
      problems: [...(before?.problems ?? []), ...t.waiting, ...copiesCut(t.cut)],
    };
    now = t.after;
    files = saving.stepped(now, kept);
  }
  const { changed, text } = files;
  const collected = collectEdits(now.layout, changed, text, saving.beside, saving.onlyAsked, saving.asGiven);
  const { edits, sorts, notes, states } = collected;
  const problems = notTried(collected.problems, before);
  // With no line left to write the layout alone answers, with no turn.
  if (edits.length + sorts.length === 0)
    return { now, files, after: now, end: now, sent: together(before, NOTHING), problems, notes, cut: NONE_CUT, states: [], last: null };
  const turn = turnOf();
  const t: Turned<L> =
    edits.length === 0
      ? { sent: NOTHING, waiting: [], cut: NONE_CUT, after: now }
      : await turned(turn, edits, collected.problems);
  const read = [...problems, ...t.waiting, ...linesUnread(edits, t.sent, now.layout, text)];
  const last = await sortsLast(turn, t, sorts, read);
  return {
    now,
    files,
    after: t.after,
    end: last.after,
    sent: together(before, together(t, last.sent)),
    problems: [...read, ...last.problems],
    notes,
    cut: t.cut,
    states,
    last,
  };
}
