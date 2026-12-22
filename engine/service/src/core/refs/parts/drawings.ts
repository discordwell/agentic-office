// The drawings holder: each anchor of a drawing on the changed sheet moves by its editAs (ECMA-376 ST_EditAs,
// inferred from the standard's names). twoCell, the default, moves each corner with its cell, so the object moves and
// sizes; oneCell moves both corners as its top-left one moves, so it keeps its size in cells; absolute and an
// absoluteAnchor stay. A corner whose line a delete takes goes to the line the delete leaves there, at offset 0. A
// delete that takes every line of an anchor is a broken reference: Excel's handling of it is not modeled. A shape's
// textlink is a reference on its sheet, shifted, renamed and checked as a cell's formula is; the place in the workbook
// a shape's or picture's link opens takes a renamed sheet's new name. xdr:row and xdr:col count from 0.
import { columnLetters, quoteSheet, type PartName } from "@agentic-office/types";
import { relationshipsOf, relationshipsPartOf } from "../../opc/index.ts";
import type { KeptPart, SheetModel } from "../../sml/index.ts";
import { textContent, type XmlTokens } from "../../xml/index.ts";
import { shiftStored, siteOf, type FormulaShift } from "../formulas.ts";
import { formulaUnparsed } from "../refusals.ts";
import {
  attrAt,
  attrSplice,
  childNamed,
  childrenNamed,
  localOf,
  textOf,
  textSplice,
  tokensOf,
} from "../sheet-xml.ts";
import { deletedSpan, keptLine, shiftLine } from "../span.ts";
import {
  EditsBuilder,
  type AnyChange,
  type HolderBook,
  type HolderChange,
  type HolderResult,
  type ReferenceHolder,
  type SheetRename,
} from "../types.ts";
import { changedName, namesSheet, renamedPlace, tableSheets, tabFormula } from "./sheet-change.ts";
import { descendantsNamed } from "./xml.ts";

interface Corner {
  /** The xdr:row or xdr:col element of the change's axis, and its offset element. */
  readonly line: number;
  readonly off: number | undefined;
  /** 1-based. */
  readonly n: number;
}

interface Pass {
  readonly book: HolderBook;
  readonly sheet: SheetModel;
  readonly part: PartName;
  readonly t: XmlTokens;
  readonly out: EditsBuilder;
}

function cornerOf(t: XmlTokens, anchor: number, local: string, c: HolderChange): Corner | null {
  const el = childNamed(t, anchor, local);
  if (el === undefined) return null;
  const line = childNamed(t, el, c.axis === "row" ? "row" : "col");
  if (line === undefined) return null;
  const n = Number(textContent(t, line).trim());
  if (!Number.isInteger(n)) return null;
  return { line, off: childNamed(t, el, c.axis === "row" ? "rowOff" : "colOff"), n: n + 1 };
}

function setCorner(p: Pass, k: Corner, n: number, zeroOffset: boolean): void {
  const body = textOf(p.t, k.line);
  if (body !== null && n !== k.n) p.out.splice(p.part, textSplice(body, String(n - 1)));
  const off = k.off === undefined ? null : textOf(p.t, k.off);
  if (zeroOffset && off !== null && off.text.trim() !== "0")
    p.out.splice(p.part, textSplice(off, "0"));
}

/** A corner after the change: its line, and whether a delete took it. */
function moved(k: Corner, c: HolderChange): { n: number; gone: boolean } {
  const n = shiftLine(k.n, c);
  return n === null ? { n: keptLine(k.n, c), gone: true } : { n, gone: false };
}

function nameOf(t: XmlTokens, anchor: number): string {
  const nv = descendantsNamed(t, "cNvPr", anchor)[0];
  return nv === undefined ? "drawing" : (attrAt(t, nv, "name")?.value ?? "drawing");
}

/** Every line of [from, to] taken by the delete. */
function allTaken(from: number, to: number, c: HolderChange): boolean {
  if (c.delta >= 0) return false;
  const [d0, d1] = deletedSpan(c);
  return d0 <= from && d1 >= to;
}

function anchorEdits(p: Pass, anchor: number, c: HolderChange): void {
  const two = localOf(p.t, anchor) === "twoCellAnchor";
  const editAs = two ? (attrAt(p.t, anchor, "editAs")?.value ?? "twoCell") : "oneCell";
  if (editAs === "absolute") return;
  const from = cornerOf(p.t, anchor, "from", c);
  if (from === null) return;
  const to = two ? cornerOf(p.t, anchor, "to", c) : null;
  const last = to?.n ?? from.n;
  if (allTaken(from.n, last, c)) {
    const line = (n: number): string => (c.axis === "row" ? String(n) : columnLetters(n));
    p.out.broken.push({
      at: `drawing ${nameOf(p.t, anchor)} on ${p.sheet.name}`,
      formula: "its anchor",
      reads: `${quoteSheet(p.sheet.name)}!${line(from.n)}:${line(last)}`,
      label: null,
    });
    return;
  }
  const f = moved(from, c);
  setCorner(p, from, f.n, f.gone);
  if (to === null) return;
  if (editAs === "oneCell") {
    setCorner(p, to, to.n + (f.n - from.n), false);
    return;
  }
  const t = moved(to, c);
  setCorner(p, to, t.n, t.gone);
}

/** A shape's textlink, a reference on the drawing's sheet, through the change. */
function textlinks(p: Pass, c: AnyChange): HolderResult | null {
  const site = siteOf(p.book.model, p.sheet.key);
  for (const sp of descendantsNamed(p.t, "sp")) {
    const link = attrAt(p.t, sp, "textlink");
    if (link === null || link.value === "") continue;
    const r: FormulaShift =
      "kind" in c
        ? tabFormula(link.value, site, c, tableSheets(p.book.model))
        : shiftStored(link.value, site, c);
    const at = `the textlink of ${nameOf(p.t, sp)} on ${p.sheet.name}`;
    if (!r.ok) {
      const name = changedName(p.book.model, c);
      if (r.why !== "unparsed" || namesSheet(link.value, name) || p.sheet.key === c.sheet)
        return { refused: formulaUnparsed(c, [at]) };
      continue;
    }
    for (const ref of r.broken)
      p.out.broken.push({ at, formula: `=${link.value}`, reads: ref, label: null });
    if (r.changed) p.out.splice(p.part, attrSplice(p.t, sp, "textlink", r.text));
  }
  return null;
}

/** A link's target with its %20 and the like read; as written where it holds a % that stands for nothing. */
function unescapedTarget(target: string): string {
  try {
    return decodeURIComponent(target);
  } catch {
    return target;
  }
}

/** The places in the workbook that a drawing's shapes and pictures link to, `#Sales!A1`, after a sheet's rename. */
function shapeLinks(book: HolderBook, d: { part: KeptPart; sheet: SheetModel }, out: EditsBuilder, c: SheetRename): HolderResult | null {
  const links = relationshipsOf(book.doc, d.part.part).filter((r) => r.target.startsWith("#"));
  if (links.length === 0) return null;
  const rels = relationshipsPartOf(d.part.part);
  const t = tokensOf(book.doc, rels);
  for (const el of childrenNamed(t, t.root, "Relationship")) {
    const target = attrAt(t, el, "Target");
    if (target === null || !target.value.startsWith("#")) continue;
    const was = unescapedTarget(target.value);
    const now = renamedPlace(was, c);
    const at = `a link of a drawing on ${d.sheet.name}`;
    if (now === null) return { refused: formulaUnparsed(c, [at]) };
    if (now === was) continue;
    out.splice(rels, attrSplice(t, el, "Target", now.replace(/[% ]/gu, encodeURIComponent)));
    out.rewrites.push({ at, holder: "hyperlinks", now, where: null });
  }
  return null;
}

function drawingsOf(book: HolderBook): { readonly part: KeptPart; readonly sheet: SheetModel }[] {
  return book.model.kept.flatMap((k) => {
    const sheet = book.model.sheets.find((s) => s.key === k.sheet);
    return k.kind === "drawing" && k.shifts === "yes" && sheet !== undefined
      ? [{ part: k, sheet }]
      : [];
  });
}

function rewrite(book: HolderBook, c: AnyChange): HolderResult {
  const out = new EditsBuilder();
  for (const d of drawingsOf(book)) {
    if ("kind" in c && c.kind === "delete_sheet" && d.sheet.key === c.sheet) continue;
    const t = tokensOf(book.doc, d.part.part);
    const p: Pass = { book, sheet: d.sheet, part: d.part.part, t, out };
    if (!("kind" in c) && d.sheet.key === c.sheet)
      for (const local of ["twoCellAnchor", "oneCellAnchor"])
        for (const a of descendantsNamed(t, local)) anchorEdits(p, a, c);
    const refused =
      textlinks(p, c) ?? ("kind" in c && c.kind === "rename" ? shapeLinks(book, d, out, c) : null);
    if (refused !== null) return refused;
  }
  return out.done();
}

export const drawingsHolder: ReferenceHolder = {
  kind: "drawings",
  ops: ["shift", "rename", "delete_sheet"],
  rewrite,
};
