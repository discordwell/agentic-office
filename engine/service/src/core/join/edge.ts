// Where a table starts. In a file of Word 2013 or later a table's edge stands at its indent; in one of an earlier
// form the words of its first cell do, its edge outside by the cell's margin (w:compatibilityMode, MS-DOCX 2.10.3). A
// table that comes from the one kind of file to the other keeps its place by an indent of its own.
import { markupAt } from "../constructs/xml.ts";
import { TBLPR_ORDER } from "../ops/table-format.ts";
import { attr, child, children, toggleOn, type Named } from "../wml/names.ts";
import type { XmlSplice } from "../xml/index.ts";
import type { Look } from "./looks.ts";
import { placed } from "./source.ts";
import { goneAt } from "./theme.ts";

/** Whether the first cell's words stand at a table's indent; a file that names no mode is of Word 2007. */
export function wordsAtIndent(settings: Named | null): boolean {
  if (settings === null) return true;
  const compat = child(settings, settings.t.root, "w:compat");
  const mode = (compat < 0 ? [] : children(settings, compat)).find((c) => attr(settings, c, "w", "name") === "compatibilityMode");
  return Number(mode === undefined ? 12 : (attr(settings, mode, "w", "val") ?? 12)) < 15;
}

/** Twentieths of a point; null for a share of the width, which is left as it is. */
function twips(type: string | undefined, w: string | undefined): number | null {
  if (type === "nil" || type === "auto" || w === undefined) return 0;
  return type === "pct" ? null : Number(w);
}
const inLook = (xml: string | undefined, name: string): string | undefined => new RegExp(` w:${name}="([^"]*)"`, "u").exec(xml ?? "")?.[1];
/** The margin of a cell that nothing states (17.4.34). */
const PLAIN_MARGIN = 115;

/** The splices that keep table `t` where it stood. `by`: 1 where its words stood at the indent and its edge now does. `style`: its style's look. */
export function edgeKept(n: Named, t: number, by: 1 | -1, style: Look): XmlSplice[] {
  const pr = child(n, t, "w:tblPr");
  if (pr < 0 || child(n, pr, "w:tblpPr") >= 0) return [];
  const jc = child(n, pr, "w:jc");
  const across = jc < 0 ? inLook(style.get("t/jc"), "val") : attr(n, jc, "w", "val");
  if (!["left", "start", undefined].includes(across)) return [];
  const turned = child(n, pr, "w:bidiVisual");
  const sides = turned >= 0 && toggleOn(n, turned) ? ["right", "end"] : ["left", "start"];
  const mar = child(n, pr, "w:tblCellMar");
  const own = mar < 0 ? -1 : (sides.map((s) => child(n, mar, `w:${s}`)).find((x) => x >= 0) ?? -1);
  const styled = sides.map((s) => style.get(`t/tblCellMar.${s}`)).find((x) => x !== undefined);
  const margin =
    own >= 0
      ? twips(attr(n, own, "w", "type"), attr(n, own, "w", "w"))
      : styled === undefined ? PLAIN_MARGIN : twips(inLook(styled, "type"), inLook(styled, "w"));
  const ind = child(n, pr, "w:tblInd");
  const at = ind >= 0 ? twips(attr(n, ind, "w", "type"), attr(n, ind, "w", "w")) : twips(inLook(style.get("t/tblInd"), "type"), inLook(style.get("t/tblInd"), "w"));
  if (margin === null || at === null || margin === 0) return [];
  const xml = markupAt(n, pr).tag("tblInd", [["w:w", String(at - by * margin)], ["w:type", "dxa"]], true);
  return ind >= 0 ? [{ ...goneAt(n, ind), text: xml }] : placed(n, pr, children(n, pr), [{ name: "w:tblInd", xml }], TBLPR_ORDER);
}
