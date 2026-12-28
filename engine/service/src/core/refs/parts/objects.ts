// Where the objects and buttons of a sheet stand, and which cells they are linked to: the anchors of <oleObjects> and
// <controls>, the VML shapes that draw them, and the properties of form controls. No holder moves them, so a line change
// that reaches none of these leaves them as they are, and any other is refused (kept.ts).
import { parseA1, type Area } from "@agentic-office/types";
import type { SheetModel } from "../../sml/index.ts";
import { textContent, type XmlTokens } from "../../xml/index.ts";
import { attrAt, childNamed, childrenNamed, localOf, tokensOf } from "../sheet-xml.ts";
import type { HolderBook } from "../types.ts";
import { descendantsNamed, keptOn, partSource } from "./xml.ts";

const HOLDS: ReadonlySet<string> = new Set(["oleObjects", "controls"]);
/** The attributes of a control in the sheet, and of a form control's own part, that name cells. */
const LINKS = ["linkedCell", "listFillRange"];
const FORMULAS = ["fmlaLink", "fmlaRange", "fmlaTxbx", "fmlaGroup"];

/** A shape's cells by its x:Anchor, "col, off, row, off" twice, which counts from 0. */
function anchored(text: string): Area | null {
  const v = text.split(",").map((s) => Number(s.trim()));
  const [left, , top, , right, , bottom] = v;
  if (v.length !== 8 || !v.every((n) => Number.isInteger(n) && n >= 0) || left === undefined || top === undefined || right === undefined || bottom === undefined) return null;
  return { top: top + 1, bottom: bottom + 1, left: left + 1, right: right + 1 };
}

/** The cells an object's element stands on by its own anchor; null for one that has none there. */
function onSheet(t: XmlTokens, el: number): Area | null {
  const [anchor] = descendantsNamed(t, "anchor", el);
  const line = (corner: string, axis: string): number => {
    const at = anchor === undefined ? undefined : childNamed(t, anchor, corner);
    const n = at === undefined ? undefined : childNamed(t, at, axis);
    return n === undefined ? Number.NaN : Number(textContent(t, n)) + 1;
  };
  const area = { top: line("from", "row"), bottom: line("to", "row"), left: line("from", "col"), right: line("to", "col") };
  return Object.values(area).every((n) => Number.isInteger(n) && n > 0) ? area : null;
}

/**
 * Every area of its sheet that the objects and controls in `el` stand on or are linked to; null where one of them does not
 * say, or `el` holds something else.
 */
export function objectAreas(book: HolderBook, sheet: SheetModel, t: XmlTokens, el: number): Area[] | null {
  const lists = localOf(t, el) === "AlternateContent" ? ["Choice", "Fallback"].flatMap((n) => childrenNamed(t, el, n)).flatMap((k) => [...HOLDS].flatMap((n) => childrenNamed(t, k, n))) : [el];
  if (lists.length === 0 || !lists.every((k) => HOLDS.has(localOf(t, k)))) return null;
  const out: Area[] = [];
  let isKnown = true;
  const link = (text: string | undefined): void => {
    const formula = (text ?? "").trim().replace(/^=/u, "");
    if (formula === "") return;
    const p = parseA1(formula.replace(/^\[0\]!/u, ""));
    if (!p.ok) isKnown = false;
    else if (p.sheet === null || p.sheet.toLowerCase() === sheet.name.toLowerCase()) out.push(p.range);
  };
  const shapes = keptOn(book.model, sheet.key, ["vml"]).map((p) => partSource(book.doc, p.part));
  for (const list of lists)
    for (const name of ["oleObject", "control"])
      for (const k of descendantsNamed(t, name, list)) {
        const id = attrAt(t, k, "shapeId")?.value ?? "";
        const drawn = shapes.flatMap((text) => [...text.matchAll(/<(?:[\w.-]+:)?shape\b[\s\S]*?<\/(?:[\w.-]+:)?shape>/gu)].filter(([own]) => new RegExp(`_s${id}["']`, "u").test(own.slice(0, own.indexOf(">") + 1))).map(([own]) => own));
        const field = (own: string, local: string): string[] => [...own.matchAll(new RegExp(`<(?:[\\w.-]+:)?${local}(?:\\s[^>]*)?>([^<]*)<`, "gu"))].map((m) => m[1] ?? "");
        const places = [onSheet(t, k), ...drawn.flatMap((own) => field(own, "Anchor")).map(anchored)].filter((a) => a !== null);
        // The fallback for an older program names the object a second time, without its anchor.
        if (places.length === 0) isKnown = false;
        out.push(...places);
        for (const p of descendantsNamed(t, "controlPr", k)) for (const a of LINKS) link(attrAt(t, p, a)?.value);
        for (const own of drawn) for (const f of ["FmlaLink", "FmlaRange", "FmlaTxbx", "FmlaGroup", "FmlaPict"]) for (const text of field(own, f)) link(text);
      }
  for (const p of keptOnAny(book, sheet)) {
    const x = tokensOf(book.doc, p);
    if (localOf(x, x.root) === "formControlPr") for (const a of FORMULAS) link(attrAt(x, x.root, a)?.value);
  }
  return isKnown ? out : null;
}

/** The parts of the sheet's form controls. */
const keptOnAny = (book: HolderBook, sheet: SheetModel) => book.model.kept.filter((k) => k.kind === "control" && k.sheet === sheet.key && /\/ctrlProps\//iu.test(k.part)).map((k) => k.part);
