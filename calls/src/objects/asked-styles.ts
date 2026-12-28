// The typed edits of styles read: another look for one, a new one like another, and one for lines.
import { findStyle, lackedStyle, viewOf } from "@agentic-office/service/core";
import type { Laid, Layout } from "../layout.ts";
import type { Look } from "./types.ts";
import { no, only, record, UNHELD, type Given, type Read } from "./unread.ts";

export type AskedStyles =
  | { readonly k: "look"; readonly edit: number; readonly style: string; readonly look: Partial<Look> }
  | { readonly k: "new_style"; readonly edit: number; readonly style: string; readonly like: string; readonly look: Partial<Look> }
  | { readonly k: "style"; readonly edit: number; readonly style: string; readonly lines: readonly Laid[] };

const FORMS =
  "An edit of styles is { style, look } for another look of one, { newStyle, like, look? } for a new one, or { lines, style } to give lines a style.";
const LOOK =
  "A look is { font?, size?, bold?, italic?, color?, before?, after?, line?, align?, left?, right?, first?, keepWithNext?, keepLines?, pageBreakBefore?, border?, fill? }: lengths in points, `line` in lines as 1.15, colours as six hex digits, align left, center, right or justify, border { sides: none, box, top, bottom or left, color? }, fill a colour or null for none.";

const number = (least: number, most: number) => (x: unknown): boolean => typeof x === "number" && x >= least && x <= most;
const colour = (x: unknown): boolean => typeof x === "string" && /^[0-9a-f]{6}$/iu.test(x);
const flag = (x: unknown): boolean => typeof x === "boolean";
const name = (x: unknown): x is string => typeof x === "string" && x.trim() !== "" && !UNHELD.test(x);

const LOOKS: Readonly<Record<keyof Look, (x: unknown) => boolean>> = {
  font: (x) => x === null || (name(x) && x.length <= 64),
  size: (x) => x === null || number(1, 1638)(x),
  bold: flag,
  italic: flag,
  color: (x) => x === null || colour(x),
  before: number(0, 1584),
  after: number(0, 1584),
  line: (x) => x === null || number(0.06, 132)(x),
  align: (x) => ["left", "center", "right", "justify"].includes(x as string),
  left: number(-1584, 1584),
  right: number(-1584, 1584),
  first: number(-1584, 1584),
  keepWithNext: flag,
  keepLines: flag,
  pageBreakBefore: flag,
  border: (x) => {
    const b = record(x);
    return b !== null && only(b, ["sides", "color"]) && ["none", "box", "top", "bottom", "left", "other"].includes(b["sides"] as string) && (b["color"] == null || colour(b["color"]));
  },
  fill: (x) => x === null || colour(x),
};

function lookIn(x: unknown): Read<Partial<Look>> {
  const e = record(x);
  const given = Object.entries(e ?? {}).filter(([, v]) => v !== undefined);
  const wrong = given.find(([k, v]) => !(k in LOOKS) || !LOOKS[k as keyof Look](v));
  if (e === null || wrong !== undefined) return no("look_unread", `${wrong === undefined ? "`look` is no look." : `\`${wrong[0]}\` is not read.`} ${LOOK}`);
  return { ok: true, value: Object.fromEntries(given) };
}

const PARAGRAPHS: ReadonlySet<string> = new Set(["paragraph", "heading", "list_item"]);

function linesAsked(edit: number, e: Given, { lines }: Layout): Read<AskedStyles> {
  const { lines: names, style } = e;
  if (!only(e, ["lines", "style"]) || !Array.isArray(names) || names.length === 0 || !names.every((x) => typeof x === "string") || !name(style)) return no("edit_unread", FORMS);
  const byName = new Map(lines.map((l) => [l.line as string, l] as const));
  const found: Laid[] = [];
  for (const x of new Set(names as string[])) {
    const l = byName.get(x);
    if (l === undefined) return no("line_unknown", `The file has no line ${x}.`);
    if (!PARAGRAPHS.has(l.kind)) return no("no_paragraph", `The line ${x} is a ${l.kind === "row" ? "table's row" : l.kind.replaceAll("_", " ")}, and only a paragraph, a heading or a list item has a paragraph style.`);
    found.push(l);
  }
  return { ok: true, value: { k: "style", edit, style, lines: found } };
}

/** Whether the file or Word has a paragraph style of this name; else the nearest there are. */
function styleKnown({ doc }: Layout, style: string): Read<null> {
  const { sheet } = viewOf(doc).wdoc;
  const found = findStyle(sheet, style, "paragraph");
  if (found.ok || lackedStyle(sheet, style) !== null) return { ok: true, value: null };
  const near = found.candidates.slice(0, 5).map((c) => c.name).join(", ");
  return no("style_unknown", `The file has no paragraph style ${style}${near === "" ? "" : `; the nearest are ${near}`}: make it with { newStyle, like }.`);
}

export function stylesAsked(edit: number, e: Given, layout: Layout): Read<AskedStyles> {
  if (e["lines"] !== undefined) return linesAsked(edit, e, layout);
  const [look, style] = [lookIn(e["look"] ?? {}), e["style"]];
  if (!look.ok) return look;
  if (e["newStyle"] !== undefined) {
    const { newStyle, like } = e;
    if (!only(e, ["newStyle", "like", "look"]) || !name(newStyle) || newStyle.length > 253 || !name(like)) return no("edit_unread", FORMS);
    const base = styleKnown(layout, like);
    if (!base.ok) return base;
    if (styleKnown(layout, newStyle).ok) return no("style_exists", `The file, or Word itself, has a style ${newStyle.trim()} already: change it with { style, look }, or give the new one another name.`);
    return { ok: true, value: { k: "new_style", edit, style: newStyle.trim(), like, look: look.value } };
  }
  if (!only(e, ["style", "look"]) || !name(style)) return no("edit_unread", FORMS);
  const known = styleKnown(layout, style);
  if (!known.ok) return known;
  if (Object.keys(look.value).length === 0) return no("look_unread", LOOK);
  return { ok: true, value: { k: "look", edit, style, look: look.value } };
}
