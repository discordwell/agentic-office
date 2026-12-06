// A worksheet's facts beyond its cells (ECMA-376 Part 1): views, columns, merges, conditional formats, data
// validation, hyperlinks, the filter and the `extLst` blocks. The x14 conditional formats, validation and sparkline
// groups (MS-XLSX 2.3) are read as rules beside the main ones, with `xm:sqref` and `xm:f`.
import type { XElement } from "../../reference/xml.ts";
import type { ColFacts, Hyperlink, RuleRead, SheetView } from "./model.ts";
import type { Rel } from "./package.ts";
import { at, bool, canon, descendants, elements, kid, kids, NS, num, rid, shape } from "./xml.ts";

const X14_CF = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";
const X14_DV = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}";
const X14_SPARK = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";
const MODELLED_EXT = new Set([X14_CF, X14_DV, X14_SPARK].map((u) => u.toUpperCase()));

/** Attributes with no namespace, as a sorted record. */
function attrs(el: XElement, drop: readonly string[] = []): Record<string, string> {
  return Object.fromEntries(
    el.attrs.filter((a) => a.uri === "" && !drop.includes(a.local)).map((a) => [a.local, a.value]),
  );
}

export function readView(root: XElement): SheetView | null {
  const view = kid(kid(root, NS.main, "sheetViews"), NS.main, "sheetView");
  if (view === undefined) return null;
  const pane = kid(view, NS.main, "pane");
  return {
    pane:
      pane === undefined
        ? null
        : {
            xSplit: num(at(pane, "xSplit"), 0),
            ySplit: num(at(pane, "ySplit"), 0),
            state: at(pane, "state") ?? "split",
          },
    showGridLines: bool(at(view, "showGridLines"), true),
    rightToLeft: bool(at(view, "rightToLeft")),
    zoom: num(at(view, "zoomScale"), 100),
  };
}

export function readCols(root: XElement): ColFacts[] {
  return kids(root, NS.main, "cols")
    .flatMap((cols) => kids(cols, NS.main, "col"))
    .map((c) => {
      const width = at(c, "width");
      return {
        min: num(at(c, "min"), 0),
        max: num(at(c, "max"), 0),
        width: width === undefined ? null : num(width, 0),
        hidden: bool(at(c, "hidden")),
        outline: num(at(c, "outlineLevel"), 0),
        xf: at(c, "style") === undefined ? null : num(at(c, "style"), 0),
      };
    });
}

export function readMerges(root: XElement): string[] {
  const m = kid(root, NS.main, "mergeCells");
  return m === undefined ? [] : kids(m, NS.main, "mergeCell").map((c) => at(c, "ref") ?? "");
}

function mainRules(root: XElement, dxfs: readonly string[]): RuleRead[] {
  const out: RuleRead[] = [];
  for (const cf of kids(root, NS.main, "conditionalFormatting")) {
    for (const rule of kids(cf, NS.main, "cfRule")) {
      const dxf = at(rule, "dxfId");
      out.push({
        kind: "conditional",
        ext: false,
        sqref: at(cf, "sqref") ?? "",
        formulas: kids(rule, NS.main, "formula").map((f) => textOfAll(f)),
        facts: canon({
          ...attrs(rule, ["dxfId"]),
          dxf: dxf === undefined ? undefined : (dxfs[num(dxf, -1)] ?? `missing:${dxf}`),
          parts: elements(rule)
            .filter((e) => e.local !== "formula")
            .map(shape),
        }),
      });
    }
  }
  const dvs = kid(root, NS.main, "dataValidations");
  for (const dv of dvs === undefined ? [] : kids(dvs, NS.main, "dataValidation")) {
    out.push({
      kind: "validation",
      ext: false,
      sqref: at(dv, "sqref") ?? "",
      formulas: ["formula1", "formula2"].flatMap((n) => {
        const f = kid(dv, NS.main, n);
        return f === undefined ? [] : [textOfAll(f)];
      }),
      facts: canon(attrs(dv, ["sqref"])),
    });
  }
  return out;
}

const textOfAll = (el: XElement): string =>
  el.children.map((c) => (c.kind === "text" ? c.text : textOfAll(c))).join("");

const xmF = (el: XElement | undefined): string[] =>
  el === undefined ? [] : descendants(el, NS.xm, "f").map(textOfAll);
const xmSqref = (el: XElement): string => {
  const s = kid(el, NS.xm, "sqref");
  return s === undefined ? "" : textOfAll(s);
};

function extRules(ext: XElement, uri: string): RuleRead[] {
  if (uri === X14_CF.toUpperCase())
    return descendants(ext, NS.x14, "conditionalFormatting").flatMap((cf) =>
      kids(cf, NS.x14, "cfRule").map((rule) => ({
        kind: "conditional" as const,
        ext: true,
        sqref: xmSqref(cf),
        formulas: kids(rule, NS.xm, "f").map(textOfAll),
        facts: canon({
          ...attrs(rule, ["id"]),
          parts: elements(rule)
            .filter((e) => !(e.uri === NS.xm && e.local === "f"))
            .map(shape),
        }),
      })),
    );
  if (uri === X14_DV.toUpperCase())
    return descendants(ext, NS.x14, "dataValidation").map((dv) => ({
      kind: "validation" as const,
      ext: true,
      sqref: xmSqref(dv),
      formulas: [...xmF(kid(dv, NS.x14, "formula1")), ...xmF(kid(dv, NS.x14, "formula2"))],
      facts: canon(attrs(dv)),
    }));
  return descendants(ext, NS.x14, "sparklineGroup").flatMap((g) =>
    descendants(g, NS.x14, "sparkline").map((s) => ({
      kind: "sparkline" as const,
      ext: true,
      sqref: xmSqref(s),
      formulas: kids(s, NS.xm, "f").map(textOfAll),
      facts: canon({
        ...attrs(g),
        parts: elements(g)
          .filter((e) => e.local !== "sparklines")
          .map(shape),
      }),
    })),
  );
}

export interface Extensions {
  readonly rules: RuleRead[];
  /** Blocks the reader does not model: "uri" and a canonical digest of their content. */
  readonly other: string[];
}

export function readExtensions(root: XElement): Extensions {
  const rules: RuleRead[] = [];
  const other: string[] = [];
  const lst = kid(root, NS.main, "extLst");
  for (const ext of lst === undefined ? [] : kids(lst, NS.main, "ext")) {
    const uri = (at(ext, "uri") ?? "").toUpperCase();
    if (MODELLED_EXT.has(uri)) rules.push(...extRules(ext, uri));
    else other.push(`${uri} ${canon(shape(ext))}`);
  }
  return { rules, other };
}

export function readRules(root: XElement, dxfs: readonly string[]): RuleRead[] {
  return mainRules(root, dxfs);
}

export function readHyperlinks(root: XElement, rels: readonly Rel[]): Hyperlink[] {
  const list = kid(root, NS.main, "hyperlinks");
  return (list === undefined ? [] : kids(list, NS.main, "hyperlink")).map((h) => {
    const id = rid(h);
    return {
      ref: at(h, "ref") ?? "",
      target: id === undefined ? null : (rels.find((r) => r.id === id)?.target ?? null),
      location: at(h, "location") ?? null,
      display: at(h, "display") ?? null,
      tooltip: at(h, "tooltip") ?? null,
    };
  });
}

export function readAutoFilter(root: XElement): string | null {
  const f = kid(root, NS.main, "autoFilter");
  return f === undefined ? null : canon(shape(f));
}

export const isProtected = (root: XElement): boolean =>
  bool(at(kid(root, NS.main, "sheetProtection"), "sheet"));
