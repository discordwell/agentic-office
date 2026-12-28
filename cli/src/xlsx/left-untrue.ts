// What the saves of a piece of work left untrue in a workbook: the words that quote a cell's figure or day, in a text
// cell, a note, a chart's title or a page's footer, once the cell shows another; and the labels and formulas that look
// for a word its lists no longer hold. The workbook as the work found it is the version ao keeps for its undo.
import { keptBytes, versionAt } from "@agentic-office/host/door";
import type { Paths } from "@agentic-office/host/state";
import { bookPlaces, soughtUntrue, untrueIn, type Book } from "@agentic-office/service/ao";
import { marksOf, marksText } from "@agentic-office/service/core/sheet-write";
import type { VersionId } from "@agentic-office/types";
import { leftUntrue, today, type LeftUntrue } from "../left-untrue.ts";
import { modelOf, type WorkbookLayout } from "@agentic-office/service/folder/xlsx";

type Opened = Pick<WorkbookLayout, "doc" | "model">;
type Sought = ReturnType<typeof soughtUntrue>;

export const bookOf = ({ doc, model }: Opened): Book => ({
  model,
  marks: (sheet) => {
    const marks = marksOf(doc, sheet);
    // Its left, middle and right parts as one line, in which a figure is looked for.
    return marks === null ? null : marksText(marks.replace(/&amp;[LCR]/gu, " "));
  },
});

/** Versions of a workbook kept beside the one the work found, each from before a save that gave a thing a new name. */
const RENAMED = 3;

/**
 * `was`: the workbook as `version` holds it, which the save went from; `now`: as it left it. `names`: the new names its
 * drop-downs do not offer yet. A thing the work itself put in can get another name by a later save of it, which the file
 * as found does not show: the version such a save went from is compared with from then on, as long as an undo keeps it.
 */
export function bookUntrue(
  p: Paths,
  was: Opened,
  version: VersionId,
  now: Opened,
  env: NodeJS.ProcessEnv,
): (LeftUntrue & Pick<Sought, "names">) | null {
  if (versionAt(p.file) === version) return null;
  let sought: Sought[] = [];
  let renamed = false;
  const opened = (id: string): Opened | null => {
    const bytes = id === version ? null : keptBytes(p, id as VersionId);
    const read = bytes === null ? null : modelOf(bytes);
    return id === version ? was : typeof read === "string" ? null : read;
  };
  const next = (found: string): string => {
    const [first = version, ...others] = found.split(" ");
    return renamed ? [first, ...[...others, version].slice(-RENAMED)].join(" ") : found;
  };
  const left = leftUntrue(p, { version, found: () => version, next }, env, (found) => {
    const [first = version, ...others] = found.split(" ");
    const from = opened(first) ?? was;
    const since = others.flatMap((id) => opened(id) ?? []);
    sought = [from, ...since].map((x) => soughtUntrue(x.model, now.model));
    const keys = new Set(sought.flatMap((x) => x.untrue.map((u) => u.key)));
    const own = from === was || since.includes(was) ? null : soughtUntrue(was.model, now.model);
    renamed = own?.untrue.some((u) => !keys.has(u.key)) === true;
    if (own !== null) sought.push(own);
    const told = new Set(sought.flatMap((x) => [...x.told]));
    const untrue = new Map(sought.flatMap((x) => x.untrue).map((u) => [u.key, u]));
    return [...untrue.values(), ...untrueIn({ ...bookPlaces(bookOf(from), bookOf(now)), told }, () => [], today())];
  });
  return { ...left, names: sought.flatMap((x) => x.names) };
}
