// The other workbooks that formulas of this one read, in the order their formulas number them, [1] first, each with the
// values this file remembers of it from when it was last open beside it (ECMA-376 Part 1, 18.14 externalBook).
import type { CellValue, ErrorValue, OpenDocument } from "@agentic-office/contracts";
import { parseA1, type PartName } from "@agentic-office/types";
import { partXml, relationshipsOf } from "../opc/index.ts";
import { textContent, type XmlTokens } from "../xml/index.ts";
import { once } from "./once.ts";
import { attr, int, kid, kids, relId } from "./xml.ts";

export interface LinkedSheet {
  readonly name: string;
  /** The remembered cells by "row,col"; null for one that is known to be empty. */
  readonly cells: ReadonlyMap<string, CellValue | null>;
}
export interface LinkedBook {
  readonly part: PartName;
  /** The file, as the link names it. */
  readonly target: string | null;
  readonly sheets: readonly LinkedSheet[];
  /** Its defined names in lower case, each with what it stands for there. */
  readonly names: ReadonlyMap<string, string>;
}

/** The elements of a list that an element may lack. */
const inside = (t: XmlTokens, el: number, list: string, local: string): number[] => {
  const of = kid(t, el, list);
  return of === undefined ? [] : kids(t, of, local);
};

function valueOf(t: XmlTokens, cell: number): CellValue | null {
  const v = kid(t, cell, "v");
  if (v === undefined) return null;
  const s = textContent(t, v);
  switch (attr(t, cell, "t") ?? "n") {
    case "b":
      return { kind: "bool", b: s === "1" || s === "true" };
    case "e":
      return { kind: "error", e: s as ErrorValue };
    case "n":
      return s.trim() === "" || !Number.isFinite(Number(s)) ? null : { kind: "number", n: Number(s) };
    default:
      return { kind: "text", s };
  }
}

function bookOf(t: XmlTokens, book: number): Pick<LinkedBook, "sheets" | "names"> {
  const names = inside(t, book, "sheetNames", "sheetName").map((n) => attr(t, n, "val") ?? "");
  const sets = inside(t, book, "sheetDataSet", "sheetData");
  const sheets = names.map((name, k): LinkedSheet => {
    const cells = new Map<string, CellValue | null>();
    for (const data of sets.filter((s) => int(attr(t, s, "sheetId")) === k))
      for (const row of kids(t, data, "row"))
        for (const cell of kids(t, row, "cell")) {
          const [at, v] = [parseA1(attr(t, cell, "r") ?? ""), valueOf(t, cell)];
          if (at.ok && (v !== null || kid(t, cell, "v") === undefined)) cells.set(`${at.range.top},${at.range.left}`, v);
        }
    return { name, cells };
  });
  const defined = inside(t, book, "definedNames", "definedName");
  return { sheets, names: new Map(defined.map((d) => [(attr(t, d, "name") ?? "").toLowerCase(), (attr(t, d, "refersTo") ?? "").replace(/^=/u, "")])) };
}

/** `workbook`: the workbook part's tokens. */
export function linkedBooks(doc: OpenDocument, main: PartName, workbook: XmlTokens): LinkedBook[] {
  const refs = inside(workbook, workbook.root, "externalReferences", "externalReference");
  const rels = relationshipsOf(doc, main);
  return refs.flatMap((r): LinkedBook[] => {
    const part = rels.find((x) => x.id === relId(workbook, r))?.part;
    if (part == null) return [];
    const read = partXml(doc, part);
    const t = read?.ok === true ? read.xml.tokens : null;
    const book = t === null ? undefined : kid(t, t.root, "externalBook");
    const target = relationshipsOf(doc, part).find((x) => x.external)?.target ?? null;
    // One of another kind, as a DDE link, keeps its number.
    if (t === null || book === undefined) return [{ part, target, sheets: [], names: new Map() }];
    return [{ part, target, ...once(t, "linked", [], () => bookOf(t, book)) }];
  });
}
