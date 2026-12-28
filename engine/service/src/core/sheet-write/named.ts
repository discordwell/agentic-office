// The names of a workbook written into its part (ECMA-376 Part 1, 18.2.5 definedName): one given, given other cells or
// another formula, or taken out. A name of one sheet alone is left as it is.
import type { OpenDocument } from "@agentic-office/contracts";
import { partXml, type PartEdit } from "../opc/index.ts";
import type { WorkbookModel } from "../sml/index.ts";
import { attributesOf, childElements, elementRange, escapeText, localName, spliceXml, tagName, type XmlSplice } from "../xml/index.ts";

export interface NameSet {
  readonly name: string;
  /** With no "="; null takes the name out. */
  readonly formula: string | null;
}

/** The elements of a workbook part that stand before the list of its names. */
const BEFORE: ReadonlySet<string> = new Set(["fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups", "externalReferences", "AlternateContent", "revisionPtr"]);

export function namesSet(doc: OpenDocument, model: WorkbookModel, sets: readonly NameSet[]): PartEdit[] {
  const read = partXml(doc, model.part);
  if (read?.ok !== true || sets.length === 0) return [];
  const t = read.xml.tokens;
  const p = tagName(t, t.root).slice(0, -"workbook".length);
  const all = childElements(t, t.root);
  const list = all.find((k) => localName(tagName(t, k)) === "definedNames");
  const held = list === undefined ? [] : childElements(t, list);
  const attr = (k: number, name: string): string | undefined => attributesOf(t, k).find((a) => a.name === name)?.raw;
  const splices: XmlSplice[] = [];
  const fresh: string[] = [];
  let left = held.length;
  for (const { name, formula } of sets) {
    const own = held.find((k) => attr(k, "localSheetId") === undefined && attr(k, "name")?.toLowerCase() === name.toLowerCase());
    const text = formula === null ? "" : `<${p}definedName name="${escapeText(name).replaceAll('"', "&quot;")}">${escapeText(formula)}</${p}definedName>`;
    if (own !== undefined) splices.push({ ...elementRange(t, own), text });
    else fresh.push(text);
    if (own !== undefined && formula === null) left--;
  }
  if (list !== undefined && left + fresh.length === 0) return [{ part: model.part, text: spliceXml(t.source, [{ ...elementRange(t, list), text: "" }]) }];
  if (fresh.length > 0) {
    const last = all.findLast((k) => BEFORE.has(localName(tagName(t, k))));
    const at = list === undefined ? (last === undefined ? 0 : elementRange(t, last).to) : elementRange(t, list).to - `</${p}definedNames>`.length;
    splices.push({ from: at, to: at, text: list === undefined ? `<${p}definedNames>${fresh.join("")}</${p}definedNames>` : fresh.join("") });
  }
  return [{ part: model.part, text: spliceXml(t.source, splices) }];
}
