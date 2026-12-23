// What keeps Excel from opening a workbook at all, though every part of it parses and other programs open it. Each of
// these was seen: Excel 16 for Mac opened nothing of a workbook that had this one thing wrong in it. Faults that are only
// like these have no place here, as Excel opens many a file that is against the format: a cell of an unknown type, a style
// written 1.0, a colour with a #, a chart's settings out of their order. Those of its lists and names are book-refused-lists.ts.
import type { OpenDocument } from "@agentic-office/contracts";
import { formatA1 } from "@agentic-office/types";
import { attribute, childElements, decodeAttribute, isElement, localName, packageParts, partXml, tagName, type XmlTokens } from "../../core/index.ts";
import type { SheetModel, TableModel, WorkbookModel } from "../../core/sml/index.ts";
import type { BookRead } from "./book-things.ts";
import { cut, some, type Finding } from "./things.ts";

export const refused = (key: string, at: string, what: string, fix: string): Finding => ({ key: `refused ${key}`, at, seen: `Excel does not open this file as it is: ${what}`, fix, rank: 0 });

export const kids = (t: XmlTokens, i: number, name: string): number[] => childElements(t, i).filter((k) => localName(tagName(t, k)) === name);
export const partsOf = (doc: OpenDocument, type: RegExp): { readonly name: string; readonly t: XmlTokens }[] =>
  packageParts(doc).flatMap((p) => (p.xml !== null && type.test(p.contentType ?? "") ? [{ name: p.name, t: p.xml.tokens }] : []));

const VALUE_FIRST = /<\/(?:\w+:)?v>\s*<(?:\w+:)?f[\s/>]/gu;
/** A value that does not begin as a number does. */
const WORDS = /<(?:\w+:)?v>(?!\s*[-+]?\.?\d)([^<]+)<\/(?:\w+:)?v>/gu;
const NO_MERGES = /<(?:\w+:)?mergeCells\b[^>]*(?:\/>|>\s*<\/)/u;
const NO_COLS = /<(?:\w+:)?cols\s*(?:\/>|>\s*<\/)/u;
const VIEW = /<(?:\w+:)?sheetView\b[^>]*[^/]>.*?<\/(?:\w+:)?sheetView>/gsu;
const SELECTION = /<(?:\w+:)?selection\b[^>]*?\spane="(?!topLeft")([^"]*)"/u;
const VALIDATION = /<(?:\w+:)?dataValidation\b[^>]*>/gu;
/** The most characters of the message a validation shows beside its cell. */
const MESSAGE = 255;

/** Finds the tag of the cell that holds what stands at a place of a sheet's text, by the prefix the sheet's cells have. */
function cellTags(text: string): (at: number) => string {
  const open = /<(?:\w+:)?c\s/u.exec(text)?.[0] ?? "<c ";
  return (at) => {
    const from = text.lastIndexOf(open, at);
    return from < 0 ? "" : text.slice(from, text.indexOf(">", from) + 1);
  };
}
const named = (tag: string): string => /\sr="([A-Z]+\d+)"/u.exec(tag)?.[1] ?? "a cell";

function cellsOf(home: string, text: string): Finding[] {
  const tagAt = cellTags(text);
  const first = [...text.matchAll(VALUE_FIRST)].map((m) => named(tagAt(m.index)));
  const words = [...text.matchAll(WORDS)].flatMap((m) => {
    const tag = tagAt(m.index);
    return /\st="(?!n")/u.test(tag) ? [] : [{ cell: named(tag), holds: cut(m[1] ?? "", 40) }];
  });
  const one = words.length === 1;
  return [
    ...(first.length === 0 ? [] : [refused("value first", `${home}, ${some(first)}`, `the value stands before the formula there, <v> before <f>`, "Write <f> before <v> in every cell")]),
    ...(words.length === 0 ? [] : [refused("words for a number", `${home}, ${some(words.map((w) => w.cell))}`, `${one ? "it is a number cell and holds" : "they are number cells and hold words, the first"} "${words[0]?.holds ?? ""}"`, `Write ${one ? "it" : "them"} as text, with t="str" on the <c>, or as ${one ? "a number" : "numbers"}`)]),
  ];
}

function sheetOf(doc: OpenDocument, s: SheetModel): Finding[] {
  const read = s.part === null || s.kind !== "worksheet" ? undefined : partXml(doc, s.part);
  if (read?.ok !== true) return [];
  const { text } = read.xml;
  const home = `sheet "${s.name}"`;
  const pane = [...text.matchAll(VIEW)].flatMap(([view]) => (/<(?:\w+:)?pane\b/u.test(view) ? [] : (SELECTION.exec(view)?.[1] ?? [])))[0];
  const long = [...text.matchAll(VALIDATION)].flatMap(([tag]) => {
    const length = decodeAttribute(/\sprompt="([^"]*)"/u.exec(tag)?.[1] ?? "").length;
    return length <= MESSAGE ? [] : [{ at: (/\ssqref="([^"]*)"/u.exec(tag)?.[1] ?? "").replaceAll(" ", ", "), length }];
  });
  return [
    ...cellsOf(home, text),
    ...(NO_MERGES.test(text) ? [refused("no merges", home, "its list of merged cells is there and holds none", "Take the empty <mergeCells> out")] : []),
    ...(NO_COLS.test(text) ? [refused("no columns", home, "its list of columns is there and holds none", "Take the empty <cols> out")] : []),
    ...(pane === undefined ? [] : [refused("pane", home, `its <selection> is of the pane ${pane}, and the sheet is not split into panes`, `Take pane="${pane}" off the <selection>`)]),
    ...(long[0] === undefined ? [] : [refused("message", `${home}, ${some(long.map((v) => v.at))}`, `the message shown beside the cell has ${long[0].length} characters, and Excel takes ${MESSAGE}`, `Say it in ${MESSAGE} characters`)]),
    ...s.tables.flatMap((t) => tableOf(home, t)),
  ];
}

function tableOf(home: string, t: TableModel): Finding[] {
  const wide = t.range.right - t.range.left + 1;
  const at = `${home}, ${formatA1(t.range, null)}`;
  return [
    ...(t.columns.length >= wide ? [] : [refused(`columns ${t.name}`, at, `the table ${t.name} is ${wide} columns wide and names ${t.columns.length}`, "Name every column in the table's <tableColumns>, as its heading does")]),
    ...(t.header && t.range.top === t.range.bottom ? [refused(`one row ${t.name}`, at, `the table ${t.name} is its heading alone`, "Let its range take in a row under the heading, an empty one if there is nothing to list")] : []),
  ];
}

/** The looks of cells that name a font past the last. */
function fonts(doc: OpenDocument): Finding[] {
  return partsOf(doc, /spreadsheetml\.styles\+xml$/u).flatMap(({ name, t }) => {
    const held = kids(t, t.root, "fonts").flatMap((f) => kids(t, f, "font")).length;
    const past = kids(t, t.root, "cellXfs").flatMap((l) => kids(t, l, "xf")).flatMap((x) => (Number(attribute(t, x, "fontId") ?? 0) >= held ? [attribute(t, x, "fontId") ?? ""] : []));
    if (held === 0 || past.length === 0) return [];
    return [refused("font", `the cell styles (${name.slice(1)})`, `${past.length === 1 ? "one names" : `${past.length} name`} the font ${past[0] ?? ""}, and the file has ${held} fonts`, "Give each a font that is there, the first being 0")];
  });
}

const ANCHORS = new Set(["twoCellAnchor", "oneCellAnchor", "absoluteAnchor"]);
/** Charts and pictures whose anchor lacks its last element. */
function anchors(doc: OpenDocument): Finding[] {
  const bare = partsOf(doc, /officedocument\.drawing\+xml$/u).flatMap(({ name, t }) =>
    Array.from({ length: t.count }, (_, i) => i)
      .filter((i) => isElement(t, i) && ANCHORS.has(localName(tagName(t, i))) && kids(t, i, "clientData").length === 0)
      .map((i) => {
        const end = t.pair[i] ?? i;
        const piece = Array.from({ length: Math.max(0, end - i) }, (_, k) => i + k).find((k) => isElement(t, k) && localName(tagName(t, k)) === "cNvPr");
        return { name, called: piece === undefined ? "a piece" : `"${attribute(t, piece, "name") ?? ""}"` };
      }),
  );
  const [first] = bare;
  if (first === undefined) return [];
  return [refused("anchor", `${some(bare.map((b) => b.called))} (${first.name.slice(1)})`, `the anchor that holds ${bare.length === 1 ? "it" : "each"} has no <xdr:clientData>`, "Write <xdr:clientData/> last in the anchor")];
}

function whole(doc: OpenDocument, m: WorkbookModel): Finding[] {
  const names = m.names.filter((n) => n.builtin === null && !n.hidden && n.name.includes("-")).map((n) => n.name);
  const ids = partsOf(doc, /(?:sheet|template)\.(?:main|macroEnabled\.main)\+xml$/u).flatMap(({ t }) =>
    kids(t, t.root, "sheets").flatMap((l) => kids(t, l, "sheet")).map((s) => ({ id: attribute(t, s, "sheetId") ?? "", name: attribute(t, s, "name") ?? "" })),
  );
  const same = [...Map.groupBy(ids, (s) => s.id)].find(([, all]) => all.length > 1);
  return [
    ...(m.sheets.length > 0 && m.sheets.every((s) => s.state !== "visible") ? [refused("hidden", "the workbook", "every one of its sheets is hidden", "Show the one it is to open on")] : []),
    ...(same === undefined ? [] : [refused("sheet id", `the sheets ${some(same[1].map((s) => `"${s.name}"`))}`, `they have one sheetId, ${same[0]}`, "Give each sheet of xl/workbook.xml a sheetId of its own")]),
    ...(names.length === 0 ? [] : [refused("hyphen", "the workbook's names", `${some(names.map((n) => `"${n}"`))} ${names.length === 1 ? "holds" : "hold"} a hyphen, which no name may`, `Call ${names.length === 1 ? "it" : "them"} ${some(names.map((n) => n.replace(/[\s-]+/gu, "_")))} or the like, in the formulas that name ${names.length === 1 ? "it" : "them"} too`)]),
  ];
}

export const refusedIn = ({ doc, model }: BookRead): Finding[] => [...whole(doc, model), ...model.sheets.flatMap((s) => sheetOf(doc, s)), ...fonts(doc), ...anchors(doc)];
