// A workbook whose file name and kind disagree. The kind stands beside the parts, in [Content_Types].xml: a workbook, one
// with macros, or a template of either. Excel opens none whose name says another, as openpyxl's guide has it: a save there
// writes the kind that the file was read as, whatever the name it is saved under. No Excel was asked here.
import { extname } from "node:path";
import type { FileNames } from "@agentic-office/service/ao";
import type { BookRead, Finding } from "@agentic-office/service/ao/check";
import { packageParts } from "@agentic-office/service/core";

interface Kind {
  readonly macros: boolean;
  readonly template: boolean;
}

/** The kinds that a name may say; of a template's name nothing is said, as a check reads none. */
const OF_NAME: Readonly<Record<string, Kind>> = { ".xlsx": { macros: false, template: false }, ".xlsm": { macros: true, template: false } };

const TYPE = /(?:sheet|template)\.(?:macroEnabled\.)?main\+xml$/u;
function kindOf({ doc }: BookRead): Kind | null {
  const type = packageParts(doc).map((p) => p.contentType ?? "").find((t) => TYPE.test(t));
  return type === undefined ? null : { macros: type.includes("macroEnabled"), template: type.includes("template.") };
}
const holdsMacros = (b: BookRead | null): boolean => b?.model.kept.some((k) => k.kind === "vba") === true;

/** Whether the name says another kind than the file, where both are known. */
function differ(name: string, book: BookRead): { readonly said: Kind; readonly is: Kind } | null {
  const [said, is] = [OF_NAME[extname(name).toLowerCase()], kindOf(book)];
  return said === undefined || is === null || (said.macros === is.macros && said.template === is.template) ? null : { said, is };
}

function mend(was: BookRead | null, now: BookRead, { said, is }: { readonly said: Kind; readonly is: Kind }): string {
  if (is.template) return "Save it as a workbook (openpyxl: workbook.template = False before the save)";
  if (is.macros) return `${holdsMacros(now) ? "Name it .xlsm, or save it without its macros" : "Save it as a workbook without macros"} (openpyxl: load_workbook without keep_vba)`;
  return said.macros && holdsMacros(was) ? "Make it again from the file as it was with the macros kept (openpyxl: load_workbook(…, keep_vba=True))" : "Name it .xlsx, as it holds no macros";
}

export function otherKind(was: BookRead | null, now: BookRead, names: FileNames | undefined): Finding[] {
  const found = names === undefined ? null : differ(names.now, now);
  if (names === undefined || found === null || (was !== null && differ(names.was, was) !== null)) return [];
  const { is } = found;
  const kind = is.template ? `a template${is.macros ? " with macros" : ""}` : `a workbook ${is.macros ? "with" : "without"} macros`;
  return [{ key: "refused name", at: "the workbook", seen: `Excel does not open this file as it is: its name ends in ${extname(names.now)}, and the file says that it is ${kind}`, fix: mend(was, now, found), rank: 0 }];
}
