// A section's, and a table's, tracked format change in the folder's words: the page setup as its line's [ ] says it,
// before and now, and the table's properties by name with its rows', cells' and column widths' under one change.
import {
  attr,
  child,
  hexOf,
  setupOf,
  tableStyleName,
  wVal,
  type Named,
  type StyleSheet,
} from "../../../core/index.ts";
import { differing, named, onOff, turn, type Changed } from "./changed.ts";
import { ALIGNED, alignOf } from "./look-words.ts";
import { FIRST_PAGE, marginWords, NUMBERS_FROM, paperWords, START_WORDS } from "./sections.ts";

const SECTION_NAMES: Readonly<Record<string, string>> = {
  "w:pgSz": "paper",
  "w:pgMar": "header and footer distance",
  "w:cols": "column widths",
  "w:pgNumType": "page number format",
  "w:pgBorders": "page borders",
  "w:lnNumType": "line numbers",
  "w:docGrid": "text grid",
  "w:vAlign": "vertical alignment",
  "w:textDirection": "text direction",
  "w:bidi": "text direction",
  "w:rtlGutter": "gutter",
  "w:footnotePr": "footnote numbers",
  "w:endnotePr": "endnote numbers",
  "w:paperSrc": "paper tray",
};

/** What a section's w:sectPrChange at `change` changes. */
export function sectionChanged(n: Named, change: number): Changed {
  const sect = n.t.parent[change] ?? -1;
  const old = child(n, change, "w:sectPr");
  const [now, was] = [setupOf(n, sect), setupOf(n, old)];
  const columns = (k: number): string => `${String(k)} column${k === 1 ? "" : "s"}`;
  const from = (k: number | null): string => (k === null ? "page numbers that go on" : `${NUMBERS_FROM} ${String(k)}`);
  const parts: readonly (readonly [string, readonly string[]])[] = [
    ["w:pgSz", turn(paperWords(was.width, was.height), paperWords(now.width, now.height))],
    ["w:pgMar", turn(marginWords(was.margins), marginWords(now.margins))],
    ["w:cols", turn(columns(was.columns), columns(now.columns))],
    ["w:type", turn(START_WORDS[was.start], START_WORDS[now.start], "starts")],
    ["w:titlePg", onOff(was.firstPage, now.firstPage, FIRST_PAGE)],
    ["w:pgNumType", turn(from(was.numbersFrom), from(now.numbersFrom))],
  ];
  const told = new Set(["w:type", "w:titlePg", ...parts.flatMap(([name, t]) => (t.length > 0 ? [name] : []))]);
  return { turns: parts.flatMap(([, t]) => t), names: named(differing(n, sect, old), SECTION_NAMES, told) };
}

const TABLE_NAMES: Readonly<Record<string, string>> = {
  "w:tblW": "table width",
  "w:tblInd": "table indent",
  "w:tblpPr": "table position",
  "w:tblOverlap": "table position",
  "w:tblLayout": "column fitting",
  "w:tblLook": "style options",
  "w:tblCellMar": "cell margins",
  "w:tblCellSpacing": "cell spacing",
  "w:tblStyleRowBandSize": "style options",
  "w:tblStyleColBandSize": "style options",
  "w:tblCaption": "alt text",
  "w:tblDescription": "alt text",
  "w:tblBorders": "borders",
  "w:shd": "shading",
  "w:bidiVisual": "text direction",
  "w:trHeight": "row height",
  "w:tblHeader": "header row",
  "w:cantSplit": "rows kept whole",
  "w:gridBefore": "row indent",
  "w:gridAfter": "row indent",
  "w:wBefore": "row indent",
  "w:wAfter": "row indent",
  "w:cnfStyle": "style options",
  "w:hidden": "hidden rows",
  "w:tcW": "cell widths",
  "w:tcBorders": "cell borders",
  "w:tcMar": "cell margins",
  "w:vAlign": "vertical alignment",
  "w:gridSpan": "merged cells",
  "w:vMerge": "merged cells",
  "w:hMerge": "merged cells",
  "w:noWrap": "line breaks in cells",
  "w:tcFitText": "text fitted to cells",
  "w:textDirection": "text direction",
};
/** The change element of a table's own properties, a row's exceptions to them, a row's and a cell's. */
const PROPS: Readonly<Record<string, string>> = {
  "w:tblPrChange": "w:tblPr",
  "w:tblPrExChange": "w:tblPrEx",
  "w:trPrChange": "w:trPr",
  "w:tcPrChange": "w:tcPr",
};
const PLAIN: ReadonlySet<string> = new Set(["w:tblStyle", "w:jc"]);

const fillOf = (n: Named, props: number): string => {
  const shd = child(n, props, "w:shd");
  const fill = shd < 0 ? "auto" : (hexOf(attr(n, shd, "w", "fill")) ?? "auto");
  return fill.toLowerCase() === "auto" ? "none" : fill.toUpperCase();
};

/** What one element of a table's change records: its style, where it lies and its cells' fill in words, else names. */
function partChanged(sheet: StyleSheet, n: Named, change: number): Changed {
  if (n.name[change] === "w:tblGridChange") return { turns: [], names: ["column widths"] };
  const now = n.t.parent[change] ?? -1;
  const was = child(n, change, PROPS[n.name[change] ?? ""] ?? "");
  const style = (el: number): string => {
    const at = child(n, el, "w:tblStyle");
    return tableStyleName(sheet, at < 0 ? null : (wVal(n, at) ?? null));
  };
  const lies = (el: number): string => {
    const at = child(n, el, "w:jc");
    const align = alignOf(at < 0 ? "left" : (wVal(n, at) ?? "left"));
    return ALIGNED[align] ?? align;
  };
  const fill = turn(fillOf(n, was), fillOf(n, now), "shading");
  return {
    turns: [...turn(style(was), style(now), "table style"), ...turn(lies(was), lies(now)), ...fill],
    names: named(differing(n, now, was), TABLE_NAMES, fill.length > 0 ? new Set([...PLAIN, "w:shd"]) : PLAIN),
  };
}

/** What a table's, a row's or its cells' change, recorded by these elements, changes. */
export function tableChanged(sheet: StyleSheet, n: Named, changes: readonly number[]): Changed {
  const parts = changes.map((c) => partChanged(sheet, n, c));
  return {
    turns: [...new Set(parts.flatMap((p) => p.turns))],
    names: [...new Set(parts.flatMap((p) => p.names))],
  };
}
