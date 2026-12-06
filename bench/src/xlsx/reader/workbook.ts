/// <reference types="node" />
// The bench's SpreadsheetML reader, written from ECMA-376 Part 1, section 18. A file is read, or refused with a
// typed reason (model.ts), never half read: a part the reader needs that does not parse refuses the file. Every
// part is reached through relationships from the package root.
import type { XElement } from "../../reference/xml.ts";
import { readSheetData } from "./cells.ts";
import { readDrawing } from "./drawing.ts";
import type { DefinedName, PartRead, ReadResult, SheetKind, SheetRead, Workbook } from "./model.ts";
import { openXlsx, type Rel, type XlsxPackage } from "./package.ts";
import { readNotes, readPersons, readPivots, readTables } from "./parts.ts";
import { readProperties, readTexts } from "./properties.ts";
import {
  isProtected,
  readAutoFilter,
  readCols,
  readExtensions,
  readHyperlinks,
  readMerges,
  readRules,
  readView,
} from "./sheet.ts";
import { readSharedStrings } from "./strings.ts";
import { EMPTY_STYLES, readStyles, type StyleTable } from "./styles.ts";
import { at, bool, kid, kids, NS, num, ReadError, rid, textOf } from "./xml.ts";

const SHEET_KINDS: ReadonlyMap<string, SheetKind> = new Map([
  ["worksheet", "worksheet"],
  ["chartsheet", "chartsheet"],
  ["dialogsheet", "dialogsheet"],
  ["xlMacrosheet", "macrosheet"],
  ["xlIntlMacrosheet", "macrosheet"],
]);

const one = (rels: readonly Rel[], type: string): string | null =>
  rels.find((r) => r.type === type && r.part !== null)?.part ?? null;

function readSheet(
  pkg: XlsxPackage,
  el: XElement,
  rel: Rel,
  ctx: {
    strings: ReturnType<typeof readSharedStrings>;
    styles: StyleTable;
    persons: Map<string, string>;
  },
): SheetRead {
  const part = rel.part ?? "";
  const parsed = pkg.xml(part);
  if (parsed === undefined) throw new ReadError("missing_part", `no part ${part}`);
  const root = parsed.doc.root;
  const kind = SHEET_KINDS.get(rel.type) ?? "worksheet";
  const rels = pkg.rels(part);
  const data =
    kind === "chartsheet"
      ? { cells: [], rows: [] }
      : readSheetData(kid(root, NS.main, "sheetData"), ctx.strings);
  const ext = readExtensions(root);
  const state = at(el, "state");
  return {
    name: at(el, "name") ?? "",
    sheetId: num(at(el, "sheetId"), 0),
    state: state === "hidden" || state === "veryHidden" ? state : "visible",
    kind,
    part,
    cells: data.cells,
    rows: data.rows,
    cols: readCols(root),
    view: readView(root),
    merges: readMerges(root),
    rules: [...readRules(root, ctx.styles.dxfs), ...ext.rules],
    hyperlinks: readHyperlinks(root, rels),
    autoFilter: readAutoFilter(root),
    tables: readTables(pkg, root, rels),
    notes: readNotes(pkg, rels, ctx.persons),
    drawings: readDrawing(pkg, root, rels),
    pivots: readPivots(pkg, rels),
    extensions: ext.other,
    protected: isProtected(root),
  };
}

function readNames(root: XElement, sheetNames: readonly string[]): DefinedName[] {
  const list = kid(root, NS.main, "definedNames");
  return (list === undefined ? [] : kids(list, NS.main, "definedName")).map((n) => {
    const local = at(n, "localSheetId");
    return {
      name: at(n, "name") ?? "",
      scope: local === undefined ? null : (sheetNames[num(local, -1)] ?? `#${local}`),
      formula: textOf(n),
      hidden: bool(at(n, "hidden")),
    };
  });
}

/** Every part reached by a relationship, keyed by its source's key, its type and its rank among that type. */
function readParts(
  pkg: XlsxPackage,
  workbookPart: string,
  sheetKeys: ReadonlyMap<string, string>,
): PartRead[] {
  const out: PartRead[] = [];
  const seen = new Set<string>();
  const queue: { source: string; key: string }[] = [{ source: "", key: "package" }];
  for (let next = queue.shift(); next !== undefined; next = queue.shift()) {
    const byType = new Map<string, Rel[]>();
    for (const r of pkg.rels(next.source))
      if (r.part !== null) byType.set(r.type, [...(byType.get(r.type) ?? []), r]);
    for (const [type, rels] of byType) {
      rels.sort((x, y) => ((x.part ?? "") < (y.part ?? "") ? -1 : 1));
      rels.forEach((r, n) => {
        const part = r.part ?? "";
        if (seen.has(part.toLowerCase())) return;
        seen.add(part.toLowerCase());
        const key =
          part === workbookPart ? "workbook" : (sheetKeys.get(part) ?? `${next.key}>${type}#${n}`);
        const present = pkg.bytes(part) !== undefined;
        out.push({
          key,
          type,
          part,
          contentType: present ? pkg.contentType(part) : null,
          sha256: present ? pkg.hash(part) : "missing",
        });
        if (present) queue.push({ source: part, key });
      });
    }
  }
  return out;
}

async function read(data: Uint8Array): Promise<Workbook> {
  const pkg = await openXlsx(data);
  const workbookPart = one(pkg.rels(""), "officeDocument");
  const parsed = workbookPart === null ? undefined : pkg.xml(workbookPart);
  const root = parsed?.doc.root;
  if (
    workbookPart === null ||
    root === undefined ||
    root.uri !== NS.main ||
    root.local !== "workbook"
  )
    throw new ReadError(
      "no_workbook",
      "no officeDocument relationship to a SpreadsheetML workbook",
    );
  const rels = pkg.rels(workbookPart);
  const sharedStrings = one(rels, "sharedStrings");
  const stylesPart = one(rels, "styles");
  const ctx = {
    strings: readSharedStrings(
      sharedStrings === null ? undefined : pkg.xml(sharedStrings)?.doc.root,
    ),
    styles: stylesPart === null ? EMPTY_STYLES : readStyles(pkg.xml(stylesPart)?.doc.root),
    persons: readPersons(pkg, rels),
  };
  const sheetEls = kids(kid(root, NS.main, "sheets") ?? root, NS.main, "sheet");
  const sheets: SheetRead[] = [];
  const sheetKeys = new Map<string, string>();
  for (const el of sheetEls) {
    const rel = rels.find((r) => r.id === rid(el));
    if (rel?.part === null || rel === undefined || pkg.bytes(rel.part) === undefined)
      throw new ReadError("missing_part", `sheet ${at(el, "name") ?? ""} has no part`);
    const sheet = readSheet(pkg, el, rel, ctx);
    sheets.push(sheet);
    sheetKeys.set(sheet.part, `sheet:${sheet.name}`);
  }
  const pr = kid(root, NS.main, "workbookPr");
  const calc = kid(root, NS.main, "calcPr");
  return {
    strict: parsed?.strict ?? false,
    date1904: bool(at(pr, "date1904")),
    fullCalcOnLoad: bool(at(calc, "fullCalcOnLoad")),
    fullPrecision: bool(at(calc, "fullPrecision"), true),
    sheets,
    names: readNames(
      root,
      sheets.map((s) => s.name),
    ),
    xfStyles: ctx.styles.xfStyles,
    xfFormats: ctx.styles.xfFormats,
    parts: readParts(pkg, workbookPart, sheetKeys),
    properties: readProperties(pkg),
    texts: () => readTexts(pkg),
  };
}

/** Reads a workbook, or says why not. Any other failure is the reader's own bug and is thrown. */
export async function readWorkbook(data: Uint8Array): Promise<ReadResult> {
  try {
    return { kind: "read", workbook: await read(data) };
  } catch (error) {
    if (error instanceof ReadError)
      return { kind: "refused", reason: error.reason, detail: error.message };
    throw error;
  }
}
