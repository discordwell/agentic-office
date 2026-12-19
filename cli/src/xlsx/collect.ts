// Every edit a save of a workbook's folder writes: each changed file against its layout. A new file under sheets/
// fills the sheet book.md adds with its name; a removed sheet file is no delete.
import {
  bookEdits,
  chartsEdits,
  lateLooks,
  looksEdits,
  plusFormulas,
  roundedOf,
  sheetEdits,
  usedOf,
  waitingEdits,
  type Collected,
  type Problem,
  type SheetEdit,
  type SheetLayout,
  type Waiting,
} from "@agentic-office/service/ao/xlsx";
import { isScratch } from "../working.ts";
import type { WorkbookLayout } from "./layout.ts";

const empty = (name: string): SheetLayout => ({
  name,
  text: "",
  entries: new Map(),
  blocks: [],
  facts: [],
});

export function collectEdits(
  layout: WorkbookLayout,
  changed: readonly string[],
  now: (path: string) => string | null,
): Required<Collected> {
  const edits: SheetEdit[] = [];
  const problems: Problem[] = [];
  const notes: string[] = [];
  const take = (r: Collected): void => {
    edits.push(...r.edits);
    problems.push(...r.problems);
    notes.push(...(r.notes ?? []));
  };
  const waits: Waiting[] = [];
  const used = new Map(layout.model.sheets.map((s) => [s.name, usedOf(s)] as const));
  for (const path of changed) {
    if (isScratch(path)) continue;
    const text = now(path);
    const sheet = layout.sheets.get(path);
    if (text === null) {
      const why = path.startsWith("sheets/")
        ? "a sheet's file was removed, which deletes nothing: remove the sheet's line in book.md to delete it"
        : "it was removed, and a save lays it out again";
      problems.push({ file: path, line: null, text: path, why });
    } else if (path === "book.md") {
      const b = bookEdits(layout.book, used, text);
      take(b);
      waits.push(...b.waits);
    }
    else if (path === "format.md") take(looksEdits(layout.looks, text, layout.model));
    else if (path === "charts.md") take(chartsEdits(layout.charts, text));
    else if (sheet !== undefined)
      take(sheetEdits(path, sheet.name, sheet, text, roundedOf(layout.model, sheet.name)));
    else if (/^sheets\/[^/]+\.md$/u.test(path))
      take(sheetEdits(path, path.slice(7, -3), empty(path.slice(7, -3)), text, () => null));
    else
      problems.push({
        file: path,
        line: null,
        text: path,
        why:
          path === "names.md"
            ? "names.md is read only, as ao writes no defined name: write the range itself in a formula, as Sheet!$B$2:$B$40"
            : "a save reads book.md, format.md, charts.md and sheets/<name>.md only",
      });
  }
  const ready = waitingEdits(edits, waits, problems);
  const added = new Set(
    ready.flatMap((e) => (e.kind === "tab" ? [e.item.add ?? e.item.to ?? ""] : [])),
  );
  const known = new Set([...layout.sheets.values()].map((s) => s.name));
  const orphans = new Set(
    ready.flatMap((e) =>
      e.kind !== "tab" && !known.has(e.sheet) && !added.has(e.sheet) ? [e.sheet] : [],
    ),
  );
  for (const name of orphans)
    problems.push({
      file: `sheets/${name}.md`,
      line: null,
      text: name,
      why: `no sheet ${name}: add its line \`${name}\` to book.md to make it`,
    });
  const kept = ready.filter((e) => e.kind === "tab" || !orphans.has(e.sheet));
  return {
    edits: lateLooks(plusFormulas(layout.model, kept, problems, notes), layout.model),
    problems,
    notes,
  };
}
