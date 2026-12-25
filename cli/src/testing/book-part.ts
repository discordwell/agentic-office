// An office file with one part's text changed, for what the workbook writer has no field for. Test code only.
import {
  DEFAULT_LIMITS,
  openPackage,
  packageParts,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core/opc";

/** The file with the part named `name` ("xl/styles.xml") as `edit` makes its text. */
export function editedPart(bytes: Uint8Array, name: string, edit: (text: string) => string): Uint8Array {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const part = packageParts(opened.doc).find((p) => p.name === `/${name}`)?.name;
  const read = part === undefined ? undefined : partXml(opened.doc, part);
  if (part === undefined || read?.ok !== true) throw new Error(`no ${name}`);
  const made = replaceParts(opened.doc, [{ part, text: edit(read.xml.text) }]);
  if (!made.ok) throw new Error(made.refusal.detail);
  return savePackage(made.doc);
}

/** The file with the first `from` of the part named `name` written as `to`. */
export const withPart = (bytes: Uint8Array, name: string, from: string, to: string): Uint8Array =>
  editedPart(bytes, name, (text) => {
    if (!text.includes(from)) throw new Error(`no "${from}" in ${name}`);
    return text.replace(from, to);
  });
