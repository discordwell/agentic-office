// Value write-back: each decided cell's <v> and t rewritten in its sheet part's text, every other character
// kept, and fullCalcOnLoad set on calcPr exactly while a formula cell has no <v>.
import type { CellValue, OpenDocument } from "@agentic-office/contracts";
import { columnLetters, formatA1, type Area, type PartName } from "@agentic-office/types";
import { mainDocumentPart, partXml, type PartEdit } from "../opc/index.ts";
import { cellPrefix, placeCells, type Placement } from "../sheet-write/rows.ts";
import type { CellModel, WorkbookModel } from "../sml/index.ts";
import { childElements, elementRange, localName, spliceXml, tagName } from "../xml/index.ts";
import { spaceAttr, valueXml } from "./cells.ts";
import { knownForm } from "./unworked.ts";

/**
 * A cell's new value, or null to remove its <v>; `over`: the cells an array formula's answer lies over now, null for one
 * that is a formula of its own cell from now on.
 */
export interface ValueWrite {
  readonly cell: CellModel;
  readonly value: CellValue | null;
  readonly over?: Area | null;
}

const START = /^<((?:[\w.-]+:)?)c\b([^>]*?)(\/?)>/u;
const T_ATTR = /\s+t\s*=\s*("[^"]*"|'[^']*')/u;
const LAID_OVER = /(<(?:[\w.-]+:)?f\b[^>]*?\sref\s*=\s*)(?:"[^"]*"|'[^']*')/u;
const OF_SEVERAL = /<(?:[\w.-]+:)?f\b[^>]*>/u;
const LAID = /\s(?:t|ref|aca)\s*=\s*(?:"[^"]*"|'[^']*')/gu;
const MARK = /\scm\s*=\s*(?:"[^"]*"|'[^']*')/u;
const FLAG = /\s+fullCalcOnLoad\s*=\s*("[^"]*"|'[^']*')/u;

/** The <c> element with its value replaced: <v> after <f>, as CT_Cell orders them, and t as the value's kind needs; a function that a program did not know and wrote in small letters by its own name. */
export function rewriteCell(element: string, value: CellValue | null): string {
  const m = START.exec(element);
  if (m === null) throw new RangeError(`not a cell element: ${element.slice(0, 40)}`);
  const prefix = m[1] ?? "";
  const tag = `${prefix}c`;
  const attrs = (m[2] ?? "").replace(T_ATTR, "");
  const body = m[3] === "/" ? "" : element.slice(m[0].length, element.length - `</${tag}>`.length);
  // The old value, as <v> or as an inline string's <is>: a cell holds one or the other.
  const v = new RegExp(`<${prefix}(v|is)\\b[^>]*?(?:/>|>[\\s\\S]*?</${prefix}\\1>)`, "u");
  const f = new RegExp(`<${prefix}f\\b[^>]*?(?:/>|>[\\s\\S]*?</${prefix}f>)`, "u");
  const rest = body.replace(v, "").replace(f, knownForm);
  if (value === null) return rest === "" ? `<${tag}${attrs}/>` : `<${tag}${attrs}>${rest}</${tag}>`;
  const x = valueXml(value);
  const space = value.kind === "text" ? spaceAttr(value.s) : "";
  const fm = f.exec(rest);
  const at = fm === null ? 0 : fm.index + fm[0].length;
  const t = x.t === null ? "" : ` t="${x.t}"`;
  return `<${tag}${attrs}${t}>${rest.slice(0, at)}<${prefix}v${space}>${x.v}</${prefix}v>${rest.slice(at)}</${tag}>`;
}

/** The sheet parts with every write applied, one edit per part. */
export function valueEdits(
  doc: OpenDocument,
  model: WorkbookModel,
  writes: readonly ValueWrite[],
): PartEdit[] {
  const sheets = new Map(model.sheets.map((s) => [s.key, s] as const));
  const byPart = new Map<PartName, ValueWrite[]>();
  for (const w of writes) {
    const part = sheets.get(w.cell.at.sheet)?.part;
    if (part == null) continue;
    const list = byPart.get(part);
    if (list === undefined) byPart.set(part, [w]);
    else list.push(w);
  }
  const edits: PartEdit[] = [];
  for (const [part, list] of byPart) {
    const read = partXml(doc, part);
    if (read === undefined || !read.ok) continue;
    const text = read.xml.text;
    const prefix = cellPrefix(read.xml.tokens);
    const placed = list.map(({ cell: c, value, over }): Placement => {
      const cells = sheets.get(c.at.sheet)?.cells;
      const src = cells?.get(c.at.row, c.at.col) === undefined ? null : (cells?.srcOf(c) ?? null);
      // One the part does not hold yet lies under a formula's answer.
      const element = src === null ? `<${prefix}c r="${columnLetters(c.at.col)}${c.at.row}"${c.xf === 0 ? "" : ` s="${c.xf}"`}/>` : text.slice(src.start, src.end);
      const written = rewriteCell(element, value);
      return { at: c.at, src, text: over === undefined ? written : over === null ? written.replace(START, (c) => c.replace(MARK, "")).replace(OF_SEVERAL, (f) => f.replaceAll(LAID, "")) : written.replace(LAID_OVER, (_, before: string) => `${before}"${formatA1(over, null)}"`) };
    });
    edits.push({ part, text: spliceXml(text, placeCells(read.xml.tokens, placed)) });
  }
  return edits;
}

// CT_Workbook's children after calcPr, in order: a calcPr the file lacks goes before the first of them.
const AFTER_CALC = new Set([
  "oleSize",
  "customWorkbookViews",
  "pivotCaches",
  "smartTagPr",
  "smartTagTypes",
  "webPublishing",
  "fileRecoveryPr",
  "webPublishObjects",
  "extLst",
]);

/** The workbook part with fullCalcOnLoad="1" on calcPr, or with the attribute removed. */
export function calcFlagEdit(doc: OpenDocument, on: boolean): PartEdit | null {
  const part = mainDocumentPart(doc);
  const read = partXml(doc, part);
  if (read === undefined || !read.ok) return null;
  const t = read.xml.tokens;
  const text = read.xml.text;
  const kids = childElements(t, t.root);
  const calc = kids.find((k) => localName(tagName(t, k)) === "calcPr");
  if (calc === undefined) {
    if (!on) return null;
    const prefix = tagName(t, t.root).slice(0, -"workbook".length);
    const before = kids.find((k) => AFTER_CALC.has(localName(tagName(t, k))));
    const at =
      before === undefined
        ? elementRange(t, t.root).to - `</${prefix}workbook>`.length
        : elementRange(t, before).from;
    const insert = `<${prefix}calcPr fullCalcOnLoad="1"/>`;
    return { part, text: spliceXml(text, [{ from: at, to: at, text: insert }]) };
  }
  const r = elementRange(t, calc);
  const element = text.slice(r.from, r.to);
  const end = element.indexOf(">");
  const head = element.slice(0, end).replace(FLAG, "");
  const selfClosing = head.endsWith("/");
  const open = (selfClosing ? head.slice(0, -1) : head).trimEnd();
  const next = `${open}${on ? ' fullCalcOnLoad="1"' : ""}${selfClosing ? "/" : ""}${element.slice(end)}`;
  return { part, text: spliceXml(text, [{ from: r.from, to: r.to, text: next }]) };
}
