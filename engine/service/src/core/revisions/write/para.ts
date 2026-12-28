// The paragraph properties a format sets: space before and after, line spacing, keep with next and alignment, and its
// border and fill, written into a w:pPr's children in schema order (CT_PPrBase, ECMA-376 17.3.1.26), with the
// w:spacing attributes the format does not name kept. A paragraph's own pPr takes them tracked (format.ts); a
// style's, directly (define.ts).
import type { ParaSetEffect } from "@agentic-office/contracts";
import { countedFor, type Counted } from "../../styles/para.ts";
import type { Named } from "../../wml/index.ts";
import { attributesOf, escapeAttribute } from "../../xml/index.ts";
import type { W } from "./xml.ts";

/** In twentieths of a point; `line` in 240ths of a line, rule auto. */
export type ParaSet = Omit<ParaSetEffect, "toStyle" | "ofStyle">;

/** What the style under the properties gives, which turning a property off must override: Word reads each on its own. */
export interface Inherited {
  readonly keep: boolean;
  /** Keep lines together. */
  readonly lines?: boolean;
  readonly border: boolean;
  readonly shade: boolean;
  readonly pageBreak?: boolean;
  /** Automatic spacing, and measures in lines or characters, which a length stated beside them must turn off. */
  readonly counted?: Counted;
  /** Of a style: its border has the sides asked already, whose lines stay as they are, in another colour. */
  readonly recolour?: boolean;
  /** Where the style has tab stops the paragraph's own are to stand in place of, in twentieths of a point. */
  readonly stops?: readonly number[];
}
const NOTHING_INHERITED: Inherited = { keep: false, border: false, shade: false };

/** Each border kind's sides, line width in eighths of a point and distance from the text in points. */
const LINES: Readonly<
  Record<string, { readonly sides: readonly string[]; readonly sz: number; readonly space: number }>
> = {
  box: { sides: ["top", "left", "bottom", "right"], sz: 8, space: 4 },
  top: { sides: ["top"], sz: 6, space: 4 },
  bottom: { sides: ["bottom"], sz: 6, space: 4 },
  left: { sides: ["left"], sz: 24, space: 8 },
  none: { sides: [], sz: 0, space: 0 },
};

/**
 * The w:pBdr `border` writes; null takes the paragraph's own away. Under a style's border every side is stated, those
 * not drawn as nil, since a side the paragraph leaves out is the style's.
 */
function borderXml(
  w: W,
  border: NonNullable<ParaSet["border"]>,
  inherited: boolean,
): string | null {
  const kind = LINES[border.sides] ?? { sides: [], sz: 0, space: 0 };
  if (kind.sides.length === 0 && !inherited) return null;
  const color = escapeAttribute(border.color === "auto" ? "auto" : border.color.toUpperCase());
  const sides = inherited ? ["top", "left", "bottom", "right"] : kind.sides;
  const edges = sides.map((side) =>
    kind.sides.includes(side)
      ? `<${w.el(side)} ${w.el("val")}="single" ${w.el("sz")}="${kind.sz}" ${w.el("space")}="${kind.space}" ${w.el("color")}="${color}"/>`
      : `<${w.el(side)} ${w.el("val")}="nil"/>`,
  );
  return `<${w.el("pBdr")}>${edges.join("")}</${w.el("pBdr")}>`;
}

/** The w:pBdr `xml` with every line that is drawn in another colour. */
const recoloured = (w: W, xml: string, color: string): string =>
  xml.replace(/<[^>]*\/>/gu, (line) =>
    /\bval="(?:nil|none)"/u.test(line)
      ? line
      : line.replace(/ [\w:]*\b(?:color|themeColor|themeTint|themeShade)="[^"]*"/gu, "").replace("/>", ` ${w.el("color")}="${color === "auto" ? color : color.toUpperCase()}"/>`),
  );

/** The w:shd `shade` writes, a clear pattern over its fill; null takes the paragraph's own away. */
function shadeXml(w: W, shade: string, inherited: boolean): string | null {
  if (shade === "none" && !inherited) return null;
  const fill = shade === "none" ? "auto" : escapeAttribute(shade.toUpperCase());
  return `<${w.el("shd")} ${w.el("val")}="clear" ${w.el("color")}="auto" ${w.el("fill")}="${fill}"/>`;
}

/** What turns off the measures of the style that would go before the length `k`. */
const off = (w: W, counted: Counted | undefined, k: Parameters<typeof countedFor>[1]): string[] =>
  countedFor(counted, k).map((name) => ` ${w.el(name)}="0"`);

/** The w:ind of an own indent; null for none, which takes the paragraph's own away. */
function indentXml(w: W, indent: NonNullable<ParaSet["indent"]> | null, counted: Counted | undefined): string | null {
  if (indent === null) return null;
  const parts = [
    indent.left === undefined ? "" : ` ${w.el("left")}="${indent.left}"`,
    indent.right === undefined ? "" : ` ${w.el("right")}="${indent.right}"`,
    indent.first === undefined
      ? ""
      : indent.first < 0
        ? ` ${w.el("hanging")}="${-indent.first}"`
        : ` ${w.el("firstLine")}="${indent.first}"`,
    ...(["left", "right", "first"] as const).flatMap((k) => (indent[k] === undefined ? [] : off(w, counted, k))),
  ].join("");
  return parts === "" ? null : `<${w.el("ind")}${parts}/>`;
}

/**
 * The w:tabs of own tab stops, a style's stops at `under` cleared where none of them stands, and the stops of `was`
 * that clear a style's kept, as they are no stop the paragraph shows; null for none, which takes the style's again.
 */
function tabsXml(
  w: W,
  was: string,
  tabs: NonNullable<ParaSet["tabs"]> | null,
  under: readonly number[],
): string | null {
  if (tabs === null || tabs.length === 0) return null;
  const own = new Set(tabs.map((t) => t.pos));
  const cleared = (was.match(/<[\w:]*tab\b[^>]*\bval="clear"[^>]*\/>/gu) ?? []).flatMap((x) => {
    const pos = Number(/\bpos="(-?\d+)"/u.exec(x)?.[1] ?? "NaN");
    return Number.isNaN(pos) ? [] : [pos];
  });
  const off = [...new Set([...cleared, ...under])].filter((pos) => !own.has(pos));
  const stop = (pos: number, val: string, leader?: string): string =>
    `<${w.el("tab")} ${w.el("val")}="${escapeAttribute(val)}"${leader === undefined ? "" : ` ${w.el("leader")}="${escapeAttribute(leader)}"`} ${w.el("pos")}="${pos}"/>`;
  const all = [
    ...off.map((pos) => ({ pos, xml: stop(pos, "clear") })),
    ...tabs.map((t) => ({ pos: t.pos, xml: stop(t.pos, t.align ?? "left", t.leader) })),
  ].sort((a, b) => a.pos - b.pos);
  return `<${w.el("tabs")}>${all.map((x) => x.xml).join("")}</${w.el("tabs")}>`;
}

/** A pPr child, by name, as markup. */
export interface PItem {
  readonly name: string;
  readonly xml: string;
}

/** CT_PPr's elements in schema order, for placing a property a write adds. */
export const PPR_ORDER: readonly string[] = [
  "w:pStyle",
  "w:keepNext",
  "w:keepLines",
  "w:pageBreakBefore",
  "w:framePr",
  "w:widowControl",
  "w:numPr",
  "w:suppressLineNumbers",
  "w:pBdr",
  "w:shd",
  "w:tabs",
  "w:suppressAutoHyphens",
  "w:kinsoku",
  "w:wordWrap",
  "w:overflowPunct",
  "w:topLinePunct",
  "w:autoSpaceDE",
  "w:autoSpaceDN",
  "w:bidi",
  "w:adjustRightInd",
  "w:snapToGrid",
  "w:spacing",
  "w:ind",
  "w:contextualSpacing",
  "w:mirrorIndents",
  "w:suppressOverlap",
  "w:jc",
  "w:textDirection",
  "w:textAlignment",
  "w:textboxTightWrap",
  "w:outlineLvl",
  "w:divId",
  "w:cnfStyle",
  "w:rPr",
  "w:sectPr",
  "w:pPrChange",
];

const SPACES = ["before", "after", "line"] as const;

/**
 * The w:spacing with `set`'s values over `spacing`'s (-1: none), null for one left with none; an autospacing flag would
 * override a stated value.
 */
function spacingXml(w: W, n: Named, spacing: number, set: ParaSet, counted: Counted | undefined): string | null {
  const drop = new Set<string>(SPACES.filter((k) => set[k] !== undefined));
  if (set.before !== undefined) ["beforeAutospacing", "beforeLines"].forEach((k) => drop.add(k));
  if (set.after !== undefined) ["afterAutospacing", "afterLines"].forEach((k) => drop.add(k));
  if (set.line !== undefined) drop.add("lineRule");
  const kept = (spacing < 0 ? [] : attributesOf(n.t, spacing))
    .filter((a) => !drop.has(a.name.slice(a.name.indexOf(":") + 1)))
    .map((a) => ` ${a.name}="${a.raw.replaceAll('"', "&quot;")}"`)
    .join("");
  const given = (k: (typeof SPACES)[number]): boolean => (set[k] ?? null) !== null;
  const values = SPACES.filter(given).map((k) => ` ${w.el(k)}="${set[k]}"`);
  const turned = (["before", "after"] as const).flatMap((k) => (given(k) ? off(w, counted, k) : []));
  const all = `${kept}${values.join("")}${turned.join("")}${given("line") ? ` ${w.el("lineRule")}="auto"` : ""}`;
  return all === "" ? null : `<${w.el("spacing")}${all}/>`;
}

/**
 * `items`, a pPr's children, with `set` applied in schema order. `spacing`: their w:spacing element, or -1.
 * `inherited`: what the style gives, so turning keep with next off writes w:val 0, and no border or fill overrides. A
 * look `set` gives as null leaves its element out, whatever the style gives.
 */
export function withParagraph(
  w: W,
  n: Named,
  items: readonly PItem[],
  spacing: number,
  set: ParaSet,
  inherited: Inherited = NOTHING_INHERITED,
): PItem[] {
  let out = [...items];
  const put = (name: string, xml: string | null): void => {
    out = out.filter((x) => x.name !== name);
    if (xml !== null) out.push({ name, xml });
  };
  if (SPACES.some((k) => set[k] !== undefined)) put("w:spacing", spacingXml(w, n, spacing, set, inherited.counted));
  if (set.close !== undefined)
    put(
      "w:contextualSpacing",
      set.close === null ? null : `<${w.el("contextualSpacing")}${set.close ? "" : ` ${w.el("val")}="0"`}/>`,
    );
  const toggle = (name: string, on: boolean | null, styled: boolean): string | null =>
    on === true
      ? `<${w.el(name)}/>`
      : on === false && styled
        ? `<${w.el(name)} ${w.el("val")}="0"/>`
        : null;
  if (set.keepNext !== undefined)
    put("w:keepNext", toggle("keepNext", set.keepNext, inherited.keep));
  if (set.keepLines !== undefined)
    put("w:keepLines", toggle("keepLines", set.keepLines, inherited.lines === true));
  if (set.pageBreak !== undefined)
    put("w:pageBreakBefore", toggle("pageBreakBefore", set.pageBreak, inherited.pageBreak === true));
  const lines = inherited.recolour === true ? items.find((x) => x.name === "w:pBdr")?.xml : undefined;
  if (set.border !== undefined)
    put("w:pBdr", set.border === null ? null : lines !== undefined ? recoloured(w, lines, set.border.color) : borderXml(w, set.border, inherited.border));
  if (set.shade !== undefined)
    put("w:shd", set.shade === null ? null : shadeXml(w, set.shade, inherited.shade));
  if (set.align !== undefined)
    put(
      "w:jc",
      set.align === null
        ? null
        : `<${w.el("jc")} ${w.el("val")}="${escapeAttribute(set.align)}"/>`,
    );
  if (set.indent !== undefined) put("w:ind", indentXml(w, set.indent, inherited.counted));
  if (set.tabs !== undefined)
    put(
      "w:tabs",
      tabsXml(w, items.find((x) => x.name === "w:tabs")?.xml ?? "", set.tabs, inherited.stops ?? []),
    );
  // An element this list does not know goes before the run properties.
  const rank = (name: string): number => {
    const at = PPR_ORDER.indexOf(name);
    return at < 0 ? PPR_ORDER.indexOf("w:rPr") - 0.5 : at;
  };
  return out
    .map((x, k) => ({ x, k }))
    .sort((a, b) => rank(a.x.name) - rank(b.x.name) || a.k - b.k)
    .map((e) => e.x);
}
