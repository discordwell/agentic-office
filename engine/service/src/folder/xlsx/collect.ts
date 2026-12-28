// Every edit a save of a workbook's folder writes: each changed file against its layout. A new file under sheets/
// fills the sheet book.md adds with its name; a removed sheet file is no delete. A sheet book.md renames is the same
// sheet under either name: a new file under its new name, its old file removed, is read against its old file's
// layout, and a line of format.md or charts.md under its new name is its own. `beside`: edits that no line asks.
// With `onlyAsked` no look is given and no table widened that no edit asks for; `asGiven`: as lateLooks says.
import {
  aboveYields,
  countLooks,
  emptyLayout,
  fromFirstRow,
  bookEdits,
  chartsEdits,
  lateLooks,
  lateRules,
  lateViews,
  looksEdits,
  plusFormulas,
  roundedOf,
  sheetEdits,
  stateLooks,
  tablesWidened,
  usedOf,
  waitingEdits,
  type Collected,
  type Problem,
  type SheetEdit,
  type SortLine,
  type StateGiven,
  type Waiting,
} from "../../ao/xlsx/index.ts";
import { bookRead } from "./file-sheets.ts";
import { chartsWithout, goingSheets, looksWithout, withoutSheets } from "./going.ts";
import { sheetPath, type WorkbookLayout } from "./layout.ts";
import { sheetFiles } from "./sheet-files.ts";

/** The sheets a book.md reading renames, by new name: each one's name in the layout. */
const renamesOf = (edits: readonly SheetEdit[]): Map<string, string> =>
  new Map(
    edits.flatMap((e) =>
      e.kind === "tab" && e.item.rename !== undefined && e.item.to !== undefined
        ? [[e.item.to, e.item.rename] as const]
        : [],
    ),
  );

/** An edit that names a sheet by the name book.md gives it, named as the layout names it, as the save's calls do. */
function asLaidOut(e: SheetEdit, renamed: ReadonlyMap<string, string>): SheetEdit {
  if (e.kind === "tab") return e;
  const was = renamed.get(e.sheet);
  return was === undefined ? e : { ...e, sheet: was };
}

/**
 * format.md or charts.md with the heading of each sheet book.md renames under the name the layout holds, where the
 * file no longer holds that name's heading: the lines under the new name are then the sheet's own, not new ones.
 */
function underLaidOut(text: string, renamed: ReadonlyMap<string, string>): string {
  if (renamed.size === 0) return text;
  const head = (l: string): string | null => /^## (.+)$/u.exec(l.trim())?.[1]?.trim() ?? null;
  const lines = text.split("\n");
  const held = new Set(lines.map(head));
  return lines
    .map((l) => {
      const was = renamed.get(head(l) ?? "");
      return was === undefined || held.has(was) ? l : `## ${was}`;
    })
    .join("\n");
}

export function collectEdits(
  layout: WorkbookLayout,
  changed: readonly string[],
  now: (path: string) => string | null,
  beside: readonly SheetEdit[] = [],
  onlyAsked = false,
  asGiven = false,
): Required<Collected> & { readonly states: readonly StateGiven[] } {
  const edits: SheetEdit[] = [];
  const problems: Problem[] = [];
  const notes: string[] = [];
  const sorts: SortLine[] = [];
  // One by one: a call given a whole sheet's edits as arguments overflows the stack.
  const take = (r: Collected): void => {
    for (const e of r.edits) edits.push(e);
    for (const p of r.problems) problems.push(p);
    for (const n of r.notes ?? []) notes.push(n);
    sorts.push(...(r.sorts ?? []));
  };
  const waits: Waiting[] = [];
  const used = new Map(layout.model.sheets.map((s) => [s.name, usedOf(s)] as const));
  const read = bookRead(layout, changed, now);
  const book =
    read.text === null ? null : bookEdits(layout.book, used, read.text, sheetFiles(layout, now));
  if (book !== null) {
    take({ edits: book.edits.map(read.asked), problems: book.problems.map(read.asked) });
    waits.push(...book.waits.filter((w) => !read.given(w.line)));
  }
  // The file whose name gives no sheet is refused for that alone, and its cells are not read.
  const unmade = new Set(problems.map((p) => p.file));
  const going = goingSheets(book?.edits ?? []);
  const gone = new Set([...going].map(sheetPath));
  const known = new Set(layout.model.sheets.map((s) => s.name));
  const renamed = new Map([...renamesOf(book?.edits ?? [])].filter(([to]) => !known.has(to)));
  // A renamed sheet's file under its new name, moved or copied there: the old file's layout, by its new path.
  const moved = new Map(
    [...renamed].flatMap(([to, was]) => {
      const old = sheetPath(was);
      const base = layout.sheets.get(old);
      const path = sheetPath(to);
      const its = now(old) === null || !changed.includes(old);
      return base !== undefined && its && now(path) !== null
        ? [[path, { old, base }] as const]
        : [];
    }),
  );
  const movedFrom = new Set([...moved.values()].map((m) => m.old));
  // A sheet's file moved over that of the sheet whose name book.md cannot give it: the other sheet keeps its cells.
  const files = sheetFiles(layout, now);
  for (const c of book?.clashes ?? []) {
    if (!files.over(c.was.name, c.has.name)) continue;
    const [old, over] = [sheetPath(c.was.name), sheetPath(c.has.name)];
    movedFrom.add(old).add(over);
    problems.push({
      file: over,
      line: null,
      text: over,
      why: `it now holds the lines of ${c.was.name}, moved over those of ${c.has.name}, whose cells stay as they are: write each sheet's lines under its own name`,
    });
  }
  for (const path of changed) {
    if (movedFrom.has(path) || gone.has(path)) continue;
    if (path.startsWith("sheets/") && unmade.has(path)) continue;
    const clash = read.notRead(path);
    if (clash !== null) {
      problems.push({ file: path, line: null, text: path.slice(7, -3), why: clash });
      continue;
    }
    const text = now(path);
    const sheet = layout.sheets.get(path);
    const move = moved.get(path);
    if (text === null) {
      const why = path.startsWith("sheets/")
        ? "a sheet's file was removed, which deletes nothing: remove the sheet's line in book.md to delete it"
        : "it was removed, and a save lays it out again";
      problems.push({ file: path, line: null, text: path, why });
    } else if (path === "book.md") continue;
    else if (path === "format.md")
      take(looksEdits(looksWithout(layout.looks, going), withoutSheets(underLaidOut(text, renamed), going), layout.model));
    else if (path === "charts.md")
      take(chartsEdits(chartsWithout(layout.charts, going), withoutSheets(underLaidOut(text, renamed), going)));
    else if (move !== undefined) {
      const name = move.base.name;
      take(sheetEdits(path, name, move.base, text, roundedOf(layout.model, name)));
      if (!read.byFile.has(path))
        notes.push(
          `${path}: read as the file of the sheet book.md renames from ${name}, against the lines ${move.old} held`,
        );
    } else if (sheet !== undefined)
      take(sheetEdits(path, sheet.name, sheet, text, roundedOf(layout.model, sheet.name)));
    else if (/^sheets\/[^/]+\.md$/u.test(path))
      take(sheetEdits(path, read.nameOf(path), emptyLayout(read.nameOf(path)), text, () => null));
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
  const ready = waitingEdits([...edits, ...beside].map((e) => asLaidOut(e, renamed)), waits, problems);
  const added = new Set(
    ready.flatMap((e) => (e.kind === "tab" ? [e.item.add ?? e.item.to ?? ""] : [])),
  );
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
  const kept = fromFirstRow(layout.model, ready.filter((e) => e.kind === "tab" || !orphans.has(e.sheet)), problems, notes);
  const late = lateLooks(plusFormulas(layout.model, aboveYields(kept), problems, notes), layout.model, asGiven);
  const states = onlyAsked ? { looks: [], given: [] } : stateLooks(layout.model, layout.sheets.values(), kept);
  const all = onlyAsked ? late : countLooks([...late, ...states.looks, ...tablesWidened(layout.model, kept)], layout.model);
  return {
    edits: lateViews(lateRules(all, layout.model), layout.model),
    states: states.given,
    problems,
    notes,
    sorts,
  };
}
