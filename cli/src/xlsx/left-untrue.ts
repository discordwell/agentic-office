// What the saves of a piece of work left untrue in a workbook: the words that quote a cell's figure or day, in a text
// cell, a note, a chart's title or a page's footer, once the cell shows another. The workbook as the work found it is
// the version ao keeps for its undo.
import { keptBytes, versionAt } from "@agentic-office/host/door";
import type { Paths } from "@agentic-office/host/state";
import { bookPlaces, untrueIn, type Book } from "@agentic-office/service/ao";
import { marksOf, marksText } from "@agentic-office/service/core/sheet-write";
import type { VersionId } from "@agentic-office/types";
import { leftUntrue, today, type LeftUntrue } from "../left-untrue.ts";
import { modelOf, type WorkbookLayout } from "./layout.ts";

type Opened = Pick<WorkbookLayout, "doc" | "model">;

const bookOf = ({ doc, model }: Opened): Book => ({
  model,
  marks: (sheet) => {
    const marks = marksOf(doc, sheet);
    // Its left, middle and right parts are three things.
    return marks === null ? null : marksText(marks.replace(/&amp;[LCR]/gu, " $&"));
  },
});

/** `was`: the workbook as `version` holds it, which the save went from; `now`: as it left it. */
export function bookUntrue(
  p: Paths,
  was: Opened,
  version: VersionId,
  now: Opened,
  env: NodeJS.ProcessEnv,
): LeftUntrue | null {
  if (versionAt(p.file) === version) return null;
  return leftUntrue(p, { version, found: () => version }, env, (found) => {
    const bytes = found === version ? null : keptBytes(p, found as VersionId);
    const opened = bytes === null ? was : modelOf(bytes);
    const { before, after } = bookPlaces(bookOf(typeof opened === "string" ? was : opened), bookOf(now));
    return untrueIn(before, after, () => [], today());
  });
}
