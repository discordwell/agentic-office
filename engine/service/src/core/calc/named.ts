// The defined name a formula reads: the one of its own sheet before the workbook's, as Excel finds it.
import type { SheetKey } from "@agentic-office/types";
import type { DefinedName, WorkbookModel } from "../sml/index.ts";

export function nameOf(model: WorkbookModel, name: string, sheet: SheetKey): DefinedName | undefined {
  const key = name.toLowerCase();
  const all = model.names.filter((n) => n.name.toLowerCase() === key);
  return all.find((n) => n.scope === sheet) ?? all.find((n) => n.scope === null);
}
