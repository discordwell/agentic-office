// A save whose book.md gives a sheet a new name and its old name to another sheet (sheet-names.ts) goes in two steps:
// the renames on their own, then the rest, read against the workbook as they leave it, where each name is one sheet's.
// Between the two the folder is laid out from the renamed file with the agent's files kept: a renamed sheet's own file
// goes under its new name where the agent left it under the old one, and its section of format.md and charts.md too.
import { namesHandedOn, type SheetEdit } from "@agentic-office/service/ao/xlsx";
import { sheetPath, type WorkbookLayout } from "./layout.ts";
import { headed, sheetFiles, type Now } from "./sheet-files.ts";

/** The renames a save makes before it reads the rest. */
export function renamesFirst(
  layout: WorkbookLayout,
  changed: readonly string[],
  now: Now,
): SheetEdit[] {
  const text = changed.includes("book.md") ? now("book.md") : null;
  return text === null ? [] : namesHandedOn(layout.book, text, sheetFiles(layout, now));
}

/** `## Tarn` as `## Mere` for each sheet renamed, where the file has no section under the new name yet. */
function sectionsRenamed(text: string, names: ReadonlyMap<string, string>): string {
  const lines = text.split("\n");
  const held = new Set(lines.map((l) => l.trim()));
  return lines
    .map((l) => {
      const to = l.startsWith("## ") ? names.get(l.slice(3).trim()) : undefined;
      return to === undefined || held.has(`## ${to}`) ? l : `## ${to}`;
    })
    .join("\n");
}

/** The agent's files, by the path each has once `renames` are made: what the folder laid out again keeps of them. */
export function filesKept(
  renames: readonly SheetEdit[],
  changed: readonly string[],
  now: Now,
): Map<string, string> {
  const names = new Map(
    renames.flatMap((e) =>
      e.kind === "tab" && e.item.rename !== undefined && e.item.to !== undefined
        ? [[e.item.rename, e.item.to] as const]
        : [],
    ),
  );
  const newPath = new Map([...names].map(([was, to]) => [sheetPath(was), { was, to: sheetPath(to) }]));
  const kept = new Map<string, string>();
  for (const path of changed) {
    const text = now(path);
    if (text === null) continue;
    const m = newPath.get(path);
    if (path === "format.md" || path === "charts.md") kept.set(path, sectionsRenamed(text, names));
    else if (m !== undefined && headed(text, m.was) && now(m.to) === null) kept.set(m.to, text);
    else kept.set(path, text);
  }
  return kept;
}
