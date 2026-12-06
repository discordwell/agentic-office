// A sheet's drawing (ECMA-376 Part 1) and the charts it holds: each object's anchor, kind, name and alt text, a
// picture's media hash, a shape's text, and a chart's types, title and series references. A chart's cached
// points are counted and nothing more.
import type { XElement } from "../../reference/xml.ts";
import type { Anchor, ChartRead, DrawingObject } from "./model.ts";
import type { Rel, XlsxPackage } from "./package.ts";
import { at, canon, descendants, elements, is, kid, NS, rid, shape, textOf } from "./xml.ts";

const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const ANCHORS = new Map<string, Anchor["kind"]>([
  ["twoCellAnchor", "twoCell"],
  ["oneCellAnchor", "oneCell"],
  ["absoluteAnchor", "absolute"],
]);

function corner(el: XElement | undefined): string | null {
  if (el === undefined) return null;
  const part = (local: string): string => textOf(kid(el, NS.xdr, local) ?? el).trim();
  return ["col", "colOff", "row", "rowOff"].map(part).join(",");
}

function ext(el: XElement | undefined): string | null {
  return el === undefined ? null : `${at(el, "cx") ?? ""},${at(el, "cy") ?? ""}`;
}

function chartOf(pkg: XlsxPackage, part: string | null): ChartRead | null {
  const root = part === null ? undefined : pkg.xml(part)?.doc.root;
  const chart = kid(root, NS.c, "chart");
  if (chart === undefined) return null;
  const plot = kid(chart, NS.c, "plotArea");
  const types = (plot === undefined ? [] : elements(plot))
    .filter((e) => e.uri === NS.c && e.local.endsWith("Chart"))
    .map((e) => {
      const dir = at(kid(e, NS.c, "barDir"), "val");
      const grouping = at(kid(e, NS.c, "grouping"), "val");
      return [e.local, dir, grouping].filter((x) => x !== undefined).join(":");
    });
  const title = kid(chart, NS.c, "title");
  const titleText =
    title === undefined
      ? ""
      : [
          ...descendants(title, NS.a, "t").map(textOf),
          ...descendants(title, NS.c, "f").map(textOf),
        ].join("");
  const series = descendants(plot ?? chart, NS.c, "ser").map((s) =>
    descendants(s, NS.c, "f").map(textOf),
  );
  const cached = descendants(plot ?? chart, NS.c, "pt").length;
  return { types, title: titleText, series, cached };
}

function objectOf(
  pkg: XlsxPackage,
  el: XElement,
  rels: readonly Rel[],
): Omit<DrawingObject, "anchor"> {
  const target = (id: string | undefined): Rel | undefined => rels.find((r) => r.id === id);
  const nv = descendants(el, NS.xdr, "cNvPr")[0];
  const base = { name: at(nv, "name") ?? "", descr: at(nv, "descr") ?? "" };
  if (is(el, NS.xdr, "graphicFrame")) {
    const ref = descendants(el, NS.c, "chart")[0];
    if (ref !== undefined) {
      const rel = target(rid(ref));
      return { ...base, kind: "chart", content: "", chart: chartOf(pkg, rel?.part ?? null) };
    }
    return { ...base, kind: "other", content: canon(shape(el)), chart: null };
  }
  if (is(el, NS.xdr, "pic")) {
    const blip = descendants(el, NS.a, "blip")[0];
    const rel = target(rid(blip, "embed"));
    const media = rel?.part === null || rel === undefined ? "" : pkg.hash(rel.part);
    return { ...base, kind: "picture", content: media, chart: null };
  }
  if (is(el, NS.xdr, "sp") || is(el, NS.xdr, "cxnSp"))
    return {
      ...base,
      kind: "shape",
      content: descendants(el, NS.a, "t").map(textOf).join(""),
      chart: null,
    };
  if (is(el, NS.xdr, "grpSp"))
    return { ...base, kind: "group", content: canon(shape(el)), chart: null };
  return { ...base, kind: "other", content: canon(shape(el)), chart: null };
}

/** The object an anchor holds: its first child after the corners, through an mc:AlternateContent's choice. */
function heldObject(anchor: XElement): XElement | undefined {
  for (const c of elements(anchor)) {
    if (c.uri === NS.xdr && ["from", "to", "pos", "ext", "clientData"].includes(c.local)) continue;
    if (c.uri === MC && c.local === "AlternateContent") {
      const choice = kid(c, MC, "Choice") ?? kid(c, MC, "Fallback");
      const inner = choice === undefined ? undefined : elements(choice)[0];
      if (inner !== undefined) return inner;
      continue;
    }
    return c;
  }
  return undefined;
}

export function readDrawing(
  pkg: XlsxPackage,
  sheetRoot: XElement,
  sheetRels: readonly Rel[],
): DrawingObject[] {
  const ref = kid(sheetRoot, NS.main, "drawing");
  const rel = sheetRels.find((r) => r.id === rid(ref));
  if (rel?.part === null || rel === undefined) return [];
  const root = pkg.xml(rel.part)?.doc.root;
  if (root === undefined) return [];
  const rels = pkg.rels(rel.part);
  return elements(root).flatMap((a): DrawingObject[] => {
    const kind = a.uri === NS.xdr ? ANCHORS.get(a.local) : undefined;
    if (kind === undefined) return [];
    const anchor: Anchor = {
      kind,
      from: corner(kid(a, NS.xdr, "from")),
      to: corner(kid(a, NS.xdr, "to")),
      ext: ext(kid(a, NS.xdr, "ext")),
    };
    const held = heldObject(a);
    if (held === undefined)
      return [{ anchor, kind: "other", name: "", descr: "", content: "", chart: null }];
    return [{ anchor, ...objectOf(pkg, held, rels) }];
  });
}
