// A sheet the save deletes takes all it holds with it, so its file, its lines of format.md and its charts say nothing
// to write: taken out with the sheet or left as they were, they are read as if the folder had never laid them out. Where
// the save could not delete the sheet, lines typed for it are named as not read, and stay.
import type { ChartsLayout, LooksLayout, Problem, SheetEdit } from "@agentic-office/service/ao/xlsx";
import { sheetPath, type WorkbookLayout } from "./layout.ts";
import type { Sent } from "./send.ts";

/** The sheets book.md's reading deletes, but for a name the save gives another sheet. */
export function goingSheets(edits: readonly SheetEdit[]): Set<string> {
  const items = edits.flatMap((e) => (e.kind === "tab" ? [e.item] : []));
  const given = new Set(items.flatMap((i) => [i.add ?? i.to ?? ""]));
  return new Set(items.flatMap((i) => (i.delete === undefined || given.has(i.delete) ? [] : [i.delete])));
}

/** format.md's or charts.md's text with each line under the heading of a sheet of `going` left blank. */
export function withoutSheets(text: string, going: ReadonlySet<string>): string {
  if (going.size === 0) return text;
  let out = false;
  return text
    .split("\n")
    .map((l) => {
      const head = /^## (.+)$/u.exec(l.trim())?.[1]?.trim();
      if (head !== undefined) out = going.has(head);
      return out ? "" : l;
    })
    .join("\n");
}

const staying =
  (going: ReadonlySet<string>) =>
  (l: { readonly sheet: string }): boolean =>
    !going.has(l.sheet);

const linesLeft = <L extends { readonly sheet: string }>(
  lines: ReadonlyMap<string, L>,
  going: ReadonlySet<string>,
): Map<string, L> => new Map([...lines].filter(([, l]) => staying(going)(l)));

export const looksWithout = (base: LooksLayout, going: ReadonlySet<string>): LooksLayout => ({
  ...base,
  lines: linesLeft(base.lines, going),
  rules: base.rules.filter(staying(going)),
  many: base.many.filter(staying(going)),
});

export const chartsWithout = (base: ChartsLayout, going: ReadonlySet<string>): ChartsLayout => ({
  ...base,
  lines: linesLeft(base.lines, going),
});

/** The lines under a sheet's heading in format.md or charts.md. */
function under(text: string, sheet: string): string[] {
  let on = false;
  return text.split("\n").filter((l) => {
    const head = /^## (.+)$/u.exec(l.trim())?.[1]?.trim();
    if (head !== undefined) on = head === sheet;
    return on && head === undefined;
  });
}

/** Whether the agent typed a line for the sheet that the folder did not lay out. */
function typedFor(name: string, now: WorkbookLayout, wrote: (path: string) => string | null): boolean {
  return [sheetPath(name), "format.md", "charts.md"].some((path) => {
    const its = (text: string): string[] => (path.startsWith("sheets/") ? text.split("\n") : under(text, name));
    const laid = new Set(its(now.files.get(path)?.text ?? "").map((l) => l.trim()));
    return its(wrote(path) ?? "").some((l) => !laid.has(l.trim()) && !l.startsWith("#"));
  });
}

/** The sheets `edits` were to delete that `sent` did not, whose lines typed in the same save were not read. */
export const linesUnread = (
  edits: readonly SheetEdit[],
  sent: Sent,
  now: WorkbookLayout,
  wrote: (path: string) => string | null,
): Problem[] => {
  const made = goingSheets(sent.applied.flatMap((a) => a.edits));
  return [...goingSheets(edits)]
    .filter((name) => !made.has(name) && typedFor(name, now, wrote))
    .map((name) => ({
      file: sheetPath(name),
      line: null,
      text: "the lines you changed for it",
      why: `none is written, those in format.md and charts.md neither, as book.md takes the sheet out, and the sheet is not deleted: they are kept as you wrote them. To write them, put the line of ${name} back in book.md and save again`,
      waits: true,
      going: true,
    }));
};
