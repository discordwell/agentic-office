// A new Excel table on a worksheet (ECMA-376 Part 1): a table part with its header row's names as its columns, an
// autoFilter over its range (the filter buttons) and a table style; the sheet's <tableParts> names it through a
// relationship. Written through the decks' package writer (deck-write/parts.ts), which gives the part its content
// type.
import type { PartName } from "@agentic-office/types";
import { relType, type PartPlan } from "../deck-write/parts.ts";
import { nextPartName, XML_DECLARATION } from "../opc/edits.ts";
import { childNamed, childrenNamed, listSplices } from "../refs/sheet-xml.ts";
import { SML } from "../sml/strict.ts";
import { escapeAttribute } from "../xml/escape.ts";
import { cellPrefix } from "./rows.ts";

const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const TABLE_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";
const q = (s: string): string => `"${escapeAttribute(s, '"')}"`;

export interface TableSpec {
  readonly id: number;
  readonly name: string;
  readonly style: string;
  /** "A1:K235". */
  readonly ref: string;
  /** The header row's texts, left to right: the table's column names. */
  readonly columns: readonly string[];
  /** What its filter buttons hold from the start: the filter columns and the sort, as markup. */
  readonly filter?: { readonly columns: string; readonly sort: string };
}

export function tableXml(t: TableSpec): string {
  const cols = t.columns.map((c, i) => `<tableColumn id="${i + 1}" name=${q(c)}/>`).join("");
  const held = t.filter?.columns ?? "";
  const filter = held === "" ? `<autoFilter ref="${t.ref}"/>` : `<autoFilter ref="${t.ref}">${held}</autoFilter>`;
  return `${XML_DECLARATION}<table xmlns="${SML}" id="${t.id}" name=${q(t.name)} displayName=${q(t.name)} ref="${t.ref}" totalsRowShown="0">${filter}${t.filter?.sort ?? ""}<tableColumns count="${t.columns.length}">${cols}</tableColumns><tableStyleInfo name=${q(t.style)} showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`;
}

/** The table's part added, and the relationship the sheet's <tableParts> is to name it by (nameTables). */
export function addTable(
  plan: PartPlan,
  sheet: PartName,
  spec: TableSpec,
  used: string[],
): { readonly part: PartName; readonly rid: string } {
  const part = nextPartName(plan.doc, "/xl/tables/", "table", "xml", used);
  used.push(part);
  plan.add(part, tableXml(spec), TABLE_TYPE);
  return { part, rid: plan.relate(sheet, relType("table"), { part }) };
}

/** The sheet's one <tableParts> with every table the batch adds to it: CT_Worksheet takes no second one. */
export function nameTables(plan: PartPlan, part: PartName, rids: readonly string[]): void {
  const t = plan.tokens(part);
  const p = cellPrefix(t);
  const list = childNamed(t, t.root, "tableParts");
  const had = list === undefined ? 0 : childrenNamed(t, list, "tablePart").length;
  const items = rids.map((rid) => `<${p}tablePart xmlns:r="${R}" r:id="${rid}"/>`).join("");
  for (const s of listSplices(t, "tableParts", items, ["extLst"], had + rids.length)) plan.splice(part, s);
}
