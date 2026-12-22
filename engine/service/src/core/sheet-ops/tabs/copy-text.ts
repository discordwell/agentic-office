// What a copied sheet's parts say of themselves, made the copy's own: a table's name and number, which no other table
// of the workbook has, and that name in the sheet's formulas; the ids a comment's thread or a rule's extension is told
// by; and, on the sheet, the mark of the tab shown, a macro's name for it and the printer's settings it does not take.
import type { OpenDocument } from "@agentic-office/contracts";
import { parseA1, type PartName } from "@agentic-office/types";
import { printWith, refText, tokenizeFormula, type RefToken } from "../../formula/index.ts";
import { crc32 } from "../../opc/index.ts";
import {
  attrAt,
  attrRemoval,
  attrSplice,
  childNamed,
  childrenNamed,
  textOf,
  textSplice,
  tokensOf,
} from "../../refs/sheet-xml.ts";
import type { SheetModel, WorkbookModel } from "../../sml/index.ts";
import {
  attributesOf,
  isElement,
  localName,
  spliceXml,
  tagName,
  type XmlSplice,
  type XmlTokens,
} from "../../xml/index.ts";

/** The elements of a sheet's, a table's and a chart's parts that hold a formula. */
const FORMULAS = new Set([
  "f",
  "formula",
  "formula1",
  "formula2",
  "calculatedColumnFormula",
  "totalsRowFormula",
]);

/** Each formula an XML part holds, with where its text stands. */
export function formulasIn(t: XmlTokens): { from: number; to: number; text: string }[] {
  const out: { from: number; to: number; text: string }[] = [];
  for (let i = t.root; i <= (t.pair[t.root] ?? t.root); i++) {
    if (!isElement(t, i) || !FORMULAS.has(localName(tagName(t, i)))) continue;
    const body = textOf(t, i);
    if (body !== null && body.text !== "") out.push(body);
  }
  return out;
}

export const refsOf = (formula: string): readonly RefToken[] => {
  const t = tokenizeFormula(formula);
  return t.ok ? t.tokens.list.filter((k) => k.kind === "ref") : [];
};

/** The name each table of the sheet takes in the copy, by its own in lower case: "Loans_2", or the next one free. */
export function tableNames(model: WorkbookModel, sheet: SheetModel): Map<string, string> {
  const taken = new Set([
    ...model.sheets.flatMap((s) => s.tables.map((t) => t.name.toLowerCase())),
    ...model.names.map((n) => n.name.toLowerCase()),
  ]);
  const out = new Map<string, string>();
  for (const { name } of sheet.tables) {
    const stem = name.replace(/_\d+$/u, "");
    let k = 2;
    while (taken.has(`${stem}_${k}`.toLowerCase()) || parseA1(`${stem}_${k}`).ok) k++;
    taken.add(`${stem}_${k}`.toLowerCase());
    out.set(name.toLowerCase(), `${stem}_${k}`);
  }
  return out;
}

/** The highest id a table of the workbook has. */
export const topTableId = (doc: OpenDocument, model: WorkbookModel): number =>
  Math.max(
    0,
    ...model.sheets
      .flatMap((s) => s.tables)
      .map((x) => {
        const t = tokensOf(doc, x.part);
        return Number(attrAt(t, t.root, "id")?.value ?? 0);
      }),
  );

/** The part's formulas with each of the sheet's tables under the copy's name for it. */
function renamedTables(t: XmlTokens, names: ReadonlyMap<string, string>): XmlSplice[] {
  if (names.size === 0) return [];
  return formulasIn(t).flatMap((f) => {
    const read = tokenizeFormula(f.text);
    if (!read.ok) return [];
    const text = printWith(read.tokens, (k) => {
      const table = k.target.kind === "structured" ? names.get(k.target.table.toLowerCase()) : undefined;
      return table === undefined || k.target.kind !== "structured"
        ? null
        : refText(k.prefix, { ...k.target, table });
    });
    return text === f.text ? [] : [textSplice(f, text)];
  });
}

function tableSplices(t: XmlTokens, names: ReadonlyMap<string, string>, id: number): XmlSplice[] {
  const was = attrAt(t, t.root, "displayName")?.value ?? attrAt(t, t.root, "name")?.value ?? "";
  const name = names.get(was.toLowerCase()) ?? was;
  return [
    attrSplice(t, t.root, "id", String(id)),
    ...["name", "displayName"].flatMap((a) =>
      attrAt(t, t.root, a) === null ? [] : [attrSplice(t, t.root, a, name)],
    ),
  ];
}

function sheetSplices(t: XmlTokens): XmlSplice[] {
  const props = childNamed(t, t.root, "sheetPr");
  const page = childNamed(t, t.root, "pageSetup");
  const printer = page === undefined ? undefined : attributesOf(t, page).find((a) => a.name.endsWith(":id"));
  const views = childNamed(t, t.root, "sheetViews");
  const shown = views === undefined ? [] : childrenNamed(t, views, "sheetView");
  return [
    ...(props === undefined ? [] : [attrRemoval(t, props, "codeName")]),
    ...shown.map((v) => attrRemoval(t, v, "tabSelected")),
    ...(page === undefined || printer === undefined ? [] : [attrRemoval(t, page, printer.name)]),
  ].filter((s) => s !== null);
}

/** A copied part's text as the copy's own; `tableId` for a table's part. */
export function ownText(
  t: XmlTokens,
  names: ReadonlyMap<string, string>,
  tableId: () => number,
): string {
  const root = localName(tagName(t, t.root));
  return spliceXml(t.source, [
    ...renamedTables(t, names),
    ...(root === "table" ? tableSplices(t, names, tableId()) : []),
    ...(root === "worksheet" ? sheetSplices(t) : []),
  ]);
}

const GUID = String.raw`\{[0-9A-Fa-f]{8}(?:-[0-9A-Fa-f]{4}){3}-[0-9A-Fa-f]{12}\}`;
/** Where a part says an id of its own: a revision's uid, a thread's comment, an extension's rule. */
const TOLD: readonly RegExp[] = [
  new RegExp(String.raw`\s[\w.-]+:uid\s*=\s*["'](${GUID})["']`, "gu"),
  new RegExp(String.raw`<(?:[\w.-]+:)?threadedComment\b[^>]*?\sid\s*=\s*["'](${GUID})["']`, "gu"),
  new RegExp(String.raw`<(?:[\w.-]+:)?cfRule\b[^>]*?\sid\s*=\s*["'](${GUID})["']`, "gu"),
];

/** An id for the copy in place of `was`, the same for the same sheet name each time the save is worked out. */
function guidFor(was: string, sheet: string): string {
  const hex = [0, 1, 2, 3]
    .map((k) => crc32(new TextEncoder().encode(`${k}|${sheet}|${was.toUpperCase()}`)))
    .map((n) => (n >>> 0).toString(16).padStart(8, "0"))
    .join("")
    .toUpperCase();
  const cut = [hex.slice(0, 8), hex.slice(8, 12), hex.slice(12, 16), hex.slice(16, 20), hex.slice(20, 32)];
  return `{${cut.join("-")}}`;
}

/** The copied parts' texts with each id one of them tells itself by made the copy's own, wherever they name it. */
export function withOwnIds(
  texts: ReadonlyMap<PartName, string>,
  sheet: string,
): Map<PartName, string> {
  const own = new Set(
    [...texts.values()].flatMap((text) =>
      TOLD.flatMap((form) => [...text.matchAll(form)].map((m) => (m[1] ?? "").toUpperCase())),
    ),
  );
  const any = new RegExp(GUID, "gu");
  return new Map(
    [...texts].map(([part, text]) => [
      part,
      own.size === 0 ? text : text.replace(any, (g) => (own.has(g.toUpperCase()) ? guidFor(g, sheet) : g)),
    ]),
  );
}
