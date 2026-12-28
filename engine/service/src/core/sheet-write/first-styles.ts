// The lists of a workbook's styles that it lacks, as some programs leave them out: fonts, fills, borders and cell
// formats as a new workbook has them. A look and a day's format are written into these.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { packagePart, partXml, registryEdits, relationshipsOf, XML_DECLARATION, type PartEdit } from "../opc/index.ts";
import { STYLE_LISTS } from "../starters/xlsx.ts";
import { childElements, elementRange, localName, tagName } from "../xml/index.ts";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
const TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";
/** Every list of a style sheet, in the order the format has them. */
const ORDER = ["numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs", "tableStyles", "colors", "extLst"];
const NEEDED: ReadonlySet<string> = new Set(["fonts", "fills", "borders", "cellXfs"]);
const listNamed = (name: string): string => STYLE_LISTS.find((l) => new RegExp(`^<${name}[ >]`, "u").test(l)) ?? "";

/** The edits that give the workbook whose main part is `main` every list that a look needs; none where it has them. */
export function firstStyles(doc: OpenDocument, main: PartName): PartEdit[] {
  const has = relationshipsOf(doc, main).find((r) => r.type.endsWith("/styles"))?.part ?? null;
  if (has === null) {
    const name = "/xl/styles.xml" as PartName;
    if (packagePart(doc, name) !== undefined) return [];
    return [{ part: name, text: `${XML_DECLARATION}<styleSheet xmlns="${MAIN}">${STYLE_LISTS.join("")}</styleSheet>` }, ...registryEdits(doc, [{ source: main, fresh: [{ name, rel: REL, type: TYPE }] }]).edits];
  }
  const read = partXml(doc, has);
  if (read?.ok !== true) return [];
  const t = read.xml.tokens;
  const own = new Map(childElements(t, t.root).map((k) => [localName(tagName(t, k)), k]));
  if ([...NEEDED].every((n) => own.has(n))) return [];
  const root = tagName(t, t.root);
  const p = root.slice(0, -"styleSheet".length);
  const lists = ORDER.map((name) => {
    const k = own.get(name);
    if (k === undefined) return listNamed(name).replaceAll(/<(\/?)(\w)/gu, `<$1${p}$2`);
    const { from, to } = elementRange(t, k);
    return t.source.slice(from, to);
  });
  const range = elementRange(t, t.root);
  const head = t.source.slice(range.from, t.source.indexOf(">", range.from) + 1).replace(/\s*\/?>$/u, ">");
  return [{ part: has, text: `${t.source.slice(0, range.from)}${head}${lists.join("")}</${root}>` }];
}
