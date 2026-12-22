// A workbook or a deck with one part's text changed, for what the workbook writer has no field for. Test code only.
import {
  DEFAULT_LIMITS,
  openPackage,
  packageParts,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core/opc";

/** The file with the first `from` of the part named `name` ("xl/styles.xml") written as `to`. */
export function withPart(bytes: Uint8Array, name: string, from: string, to: string): Uint8Array {
  const opened = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet", "presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const part = packageParts(opened.doc).find((p) => p.name === `/${name}`)?.name;
  const read = part === undefined ? undefined : partXml(opened.doc, part);
  if (part === undefined || read?.ok !== true || !read.xml.text.includes(from)) throw new Error(`no "${from}" in ${name}`);
  const made = replaceParts(opened.doc, [{ part, text: read.xml.text.replace(from, to) }]);
  if (!made.ok) throw new Error(made.refusal.detail);
  return savePackage(made.doc);
}
