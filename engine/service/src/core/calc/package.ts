// The calculation package: a transitional package written from the model, never the person's file, holding what
// recalculation needs and nothing else. IronCalc's own loader hangs on conditional formats and refuses Strict files,
// so neither reaches it. The engine never sees this package's bytes again: values go back into the person's
// file through the patch writer.
import type { CalcPackage, OpenDocument } from "@agentic-office/contracts";
import { columnLetters, formatA1, type RangeAt, type SheetKey } from "@agentic-office/types";
import { strToU8, zipSync } from "fflate";
import { mainDocumentPart, partBytes, relationshipsOf, transitionalType } from "../opc/index.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/index.ts";
import { escapeText } from "../xml/index.ts";
import { writtenOver } from "./branches.ts";
import { keyOf, spaceAttr, valueXml } from "./cells.ts";
import { EngineFormulas } from "./engine-formula.ts";
import { bookFacts, formulaFacts, type BookFacts } from "./features.ts";
import { HiddenRows } from "./hidden-rows.ts";
import {
  contentTypes,
  ROOT_RELS,
  StringTable,
  stylesXml,
  tableRels,
  tableXml,
  workbookRels,
  workbookXml,
} from "./package-parts.ts";
import { engineTime } from "./time-parts.ts";

/** Whether the package gives this cell its formula. Data tables, pivots and members are written as their values. */
export function engineFormula(c: CellModel): boolean {
  const f = c.formula;
  return f !== null && f.storage !== "data_table" && f.stored !== "";
}

const area = (r: RangeAt): string => formatA1(r, null);

/**
 * A number as a formula literal the engine reads back to the same double. It keeps 15 digits of a literal, so 19:00
 * written as 0.7916666666666666 would come back 0.791666666666667: the rest is added on.
 */
export function literalOf(n: number): string {
  const hi = Number(n.toPrecision(15));
  const lo = n - hi;
  const text = (x: number): string => String(x).toUpperCase();
  return lo === 0 ? `(${text(hi)})` : `(${text(hi)}${lo < 0 ? "" : "+"}${text(lo)})`;
}

/** What the engine is handed besides the model: Excel's readings of texts in place, and sheets that learn texts. */
export interface PackageEdits {
  /** A formula's text in place of the one the file stores, by cell key "1!D2". */
  readonly formulas: ReadonlyMap<string, string>;
  /** Sheets after the workbook's own, each of formulas at the addresses of the cells they learn a text for. */
  readonly probes: readonly {
    readonly name: string;
    readonly key: SheetKey;
    readonly cells: readonly {
      readonly row: number;
      readonly col: number;
      readonly formula: string;
      /** Whether it is worked out as an array formula's part is, over every cell of its ranges. */
      readonly array?: boolean;
    }[];
  }[];
  /** The cells whose last operation leaves a crumb (last-sum.ts), by cell key. */
  readonly crumbs: ReadonlySet<string>;
}
export const NO_EDITS: PackageEdits = { formulas: new Map(), probes: [], crumbs: new Set() };

function formulaCell(
  c: CellModel,
  ref: string,
  attrs: string,
  edits: PackageEdits,
  formulas: EngineFormulas,
  book: BookFacts,
): string {
  const f = c.formula;
  if (f === null) return "";
  const v = c.cached === null ? null : valueXml(c.cached);
  const t = v?.t === null || v === null ? "" : ` t="${v.t}"`;
  // IronCalc marks a spill by cm="1" alone and reads no metadata.xml, whatever index the file's own cm names.
  // An array formula entered over its cells is handed to it as one that fills them.
  const cm = f.spill === null ? "" : ' cm="1"';
  const array = f.spill === null ? "" : ` t="array" ref="${area(f.spill)}"`;
  const value = v === null ? "" : `<v>${v.v}</v>`;
  const cuts = formulaFacts(c, book)?.cuts ?? [];
  const stored = edits.formulas.get(keyOf(c.at)) ?? writtenOver(f.stored, cuts);
  const worked =
    f.spill === null
      ? formulas.formula(stored, c.at, edits.crumbs.has(keyOf(c.at)))
      : formulas.array(stored, c.at, f.storage === "array" ? f.spill : null);
  if (cuts[0] !== undefined) formulas.leaves.set(keyOf(c.at), cuts[0].why);
  const text = engineTime(worked);
  return `<c r="${ref}"${attrs}${t}${cm}><f${array}>${escapeText(text)}</f>${value}</c>`;
}

function probeXml(
  { key: sheet, cells }: PackageEdits["probes"][number],
  formulas: EngineFormulas,
): string {
  const rows = new Map<number, string[]>();
  for (const c of [...cells].sort((a, b) => a.row - b.row || a.col - b.col)) {
    const ref = `${columnLetters(c.col)}${c.row}`;
    const at = { sheet, row: c.row, col: c.col };
    const [text, cm, kind] =
      c.array === true
        ? [formulas.array(c.formula, at, null), ' cm="1"', ` t="array" ref="${ref}"`]
        : [formulas.formula(c.formula, at), "", ""];
    const f = `<c r="${ref}"${cm}><f${kind}>${escapeText(engineTime(text))}</f></c>`;
    rows.set(c.row, [...(rows.get(c.row) ?? []), f]);
  }
  const xml = [...rows].map(([r, cs]) => `<row r="${r}">${cs.join("")}</row>`).join("");
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    `<sheetData>${xml}</sheetData></worksheet>`
  );
}

function valueCell(c: CellModel, ref: string, attrs: string, strings: StringTable): string {
  const v = c.cached;
  if (v === null) return "";
  // IronCalc reads a member's t="s" as a cell of its own, which blocks the spill: a member's text is t="str".
  const member = c.role === "spill_member" || c.role === "array_member";
  if (v.kind === "text" && !member)
    return `<c r="${ref}"${attrs} t="s"><v>${strings.indexOf(v.s)}</v></c>`;
  const x = valueXml(v);
  const space = v.kind === "text" ? spaceAttr(v.s) : "";
  return `<c r="${ref}"${attrs}${x.t === null ? "" : ` t="${x.t}"`}><v${space}>${x.v}</v></c>`;
}

function sheetXml(
  s: SheetModel,
  strings: StringTable,
  xfs: number,
  tables: number,
  edits: PackageEdits,
  formulas: EngineFormulas,
  book: BookFacts,
): string {
  const rows: string[] = [];
  for (const r of s.cells.rowNumbers()) {
    const cells: string[] = [];
    for (const c of s.cells.row(r)) {
      const ref = `${columnLetters(c.at.col)}${c.at.row}`;
      // An xf the file does not hold reads as 0, as Excel reads it (sml StyleTable.xf).
      const xf = Number(c.xf);
      const attrs = xf === 0 || xf >= xfs ? "" : ` s="${xf}"`;
      const xml = engineFormula(c)
        ? formulaCell(c, ref, attrs, edits, formulas, book)
        : valueCell(c, ref, attrs, strings);
      if (xml !== "") cells.push(xml);
    }
    if (cells.length > 0) rows.push(`<row r="${r}">${cells.join("")}</row>`);
  }
  const parts = Array.from({ length: tables }, (_, i) => `<tablePart r:id="rId${i + 1}"/>`);
  const tableParts =
    tables === 0 ? "" : `<tableParts count="${tables}">${parts.join("")}</tableParts>`;
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    `<sheetData>${rows.join("")}</sheetData>${tableParts}</worksheet>`
  );
}

/** The file's xl/metadata.xml, copied byte for byte: the cm indexes of dynamic arrays point into it. */
function metadataOf(doc: OpenDocument): Uint8Array | null {
  const rel = relationshipsOf(doc, mainDocumentPart(doc)).find(
    (r) => r.part !== null && transitionalType(r.type).endsWith("/sheetMetadata"),
  );
  if (rel?.part == null) return null;
  const b = partBytes(doc, rel.part);
  return b?.ok === true ? b.bytes : null;
}

/** The package, and the cells no form of the engine's gives Excel's value for, each with why. */
export interface WrittenPackage extends CalcPackage {
  readonly refused: ReadonlyMap<string, string>;
  /** The cells whose value is left for Excel where it is the error LEFT (rewriting.ts), each with why. */
  readonly leaves: ReadonlyMap<string, string>;
}

export function writeCalcPackage(
  doc: OpenDocument,
  model: WorkbookModel,
  edits: PackageEdits = NO_EDITS,
  book: BookFacts = bookFacts(model),
): WrittenPackage {
  const strings = new StringTable();
  const formulas = new EngineFormulas(model, new HiddenRows(doc, model));
  const files: Record<string, Uint8Array> = {};
  let table = 0;
  let formulaCells = 0;
  const xfs = model.styles.xfs.reduce((n, x) => Math.max(n, Number(x.index) + 1), 1);
  model.sheets.forEach((s, i) => {
    const n = i + 1;
    const own = s.kind === "worksheet" || s.kind === "macrosheet" ? s.tables : [];
    files[`xl/worksheets/sheet${n}.xml`] = strToU8(
      sheetXml(s, strings, xfs, own.length, edits, formulas, book),
    );
    if (own.length > 0)
      files[`xl/worksheets/_rels/sheet${n}.xml.rels`] = strToU8(tableRels(table + 1, own.length));
    for (const t of own) {
      table++;
      files[`xl/tables/table${table}.xml`] = strToU8(tableXml(t, table, area(t.range), formulas.columns));
    }
    for (const r of s.cells.rowNumbers())
      for (const c of s.cells.row(r)) if (engineFormula(c)) formulaCells++;
  });
  edits.probes.forEach((p, i) => {
    files[`xl/worksheets/sheet${model.sheets.length + i + 1}.xml`] = strToU8(probeXml(p, formulas));
  });
  const metadata = metadataOf(doc);
  const sheets = model.sheets.length + edits.probes.length;
  const layout = { sheets, tables: table, metadata: metadata !== null };
  files["[Content_Types].xml"] = strToU8(contentTypes(layout));
  files["_rels/.rels"] = strToU8(ROOT_RELS);
  files["xl/workbook.xml"] = strToU8(workbookXml(model, edits.probes));
  files["xl/_rels/workbook.xml.rels"] = strToU8(workbookRels(layout));
  files["xl/styles.xml"] = strToU8(stylesXml(model));
  files["xl/sharedStrings.xml"] = strToU8(strings.xml());
  if (metadata !== null) files["xl/metadata.xml"] = metadata;
  return {
    // Stored, not deflated: the engine reads it once, in the same process's memory.
    bytes: zipSync(files, { level: 0 }),
    sheets: [...model.sheets, ...edits.probes].map((s) => ({ key: s.key, name: s.name })),
    formulaCells,
    refused: formulas.refused,
    leaves: formulas.leaves,
  };
}
