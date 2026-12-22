// The parts of an Office file that a parser with namespaces does not read, .vml and .rels among them, as the program that
// opens the file reads them: one such part and it offers a repair or does not open the file at all.
import { readFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, packageParts, partBytes, tokenizeXml } from "@agentic-office/service/core";

export type Package = Extract<ReturnType<typeof openPackage>, { ok: true }>["doc"];

export function packageOf(file: string): Package {
  const r = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]);
  if (!r.ok) throw new Error(r.refusal.detail);
  return r.doc;
}

/** The text of a part, "/xl/workbook.xml", whatever its kind. */
export function textOf(doc: Package, part: string): string {
  const b = partBytes(doc, part);
  if (b?.ok !== true) throw new Error(`no ${part}`);
  return new TextDecoder().decode(b.bytes);
}

export function unread(file: string): string[] {
  const doc = packageOf(file);
  return packageParts(doc).flatMap(({ name }) => {
    const r = /\.(?:xml|rels|vml)$/iu.test(name) ? tokenizeXml(textOf(doc, name)) : null;
    return r === null || r.ok ? [] : [`${name}: ${r.fault.detail}`];
  });
}
