// What formulas typed into a sheet come to once it is saved.
import { folderSaved, type FolderSaved, type Plain } from "./folder.ts";
import { made } from "./sheets.ts";

/** A formula and what it comes to: null where it is left for Excel, "" for no text. */
export type Case = readonly [formula: string, comesTo: Plain];

/** The formulas typed in column AE, over these lines of the first sheet: the save, and what each comes to. */
export async function worked(lines: readonly string[], formulas: readonly string[], file: Uint8Array = made({ Sheet1: [] })): Promise<FolderSaved & { readonly values: Plain[] }> {
  const path = `sheets/${/^\d+\. ([^·\n]+?)(?: ·|$)/mu.exec((await folderSaved(file, {})).text("book.md"))?.[1] ?? "Sheet1"}.md`;
  const r = await folderSaved(file, { [path]: (l) => [...l, ...lines, ...formulas.map((f, k) => `AE${k + 1}: =${f}`)] });
  return { ...r, values: formulas.map((_, k) => r.result(`AE${k + 1}`)) };
}
/** The cases, each with what it comes to here: equal to `cases` where all are right. */
export async function workedCases(lines: readonly string[], cases: readonly Case[], file?: Uint8Array): Promise<Case[]> {
  const { values } = await worked(lines, cases.map(([f]) => f), file);
  return cases.map(([f], k) => [f, values[k] ?? null]);
}
