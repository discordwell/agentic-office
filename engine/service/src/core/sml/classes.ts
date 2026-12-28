// Style classes: the cellXfs entries that differ in nothing a reader sees, numbered S1, S2,... by first use in tab
// order, then the unused ones by xf index. Entries that differ only in protection or apply flags share a class; a
// write still lands an exact xf.
import type { StyleClassId, XfIndex } from "@agentic-office/types";
import { colorName } from "./colors.ts";
import type { StyleClass, StyleTable, XfModel } from "./model.ts";
import { formatKind } from "./numfmt.ts";
import { DEFAULT_FONT, NO_SIDES, type StylesRead, type XfFacts } from "./styles.ts";

const DEFAULT_XF: XfFacts = {
  numFmtId: 0,
  code: "General",
  font: DEFAULT_FONT,
  fill: null,
  border: false,
  sides: NO_SIDES,
  align: { horizontal: null, vertical: null, indent: 0, rotation: 0, wrap: false },
  protection: { locked: true, hidden: false },
  xfId: 0,
  own: { color: false, fill: false },
};

/** What a reader sees of an entry, and the named style it was given: a person who chose "Input" chose a class. */
function visibleKey(x: XfFacts, style: string | null): string {
  return JSON.stringify([x.code, x.font, x.fill, x.border, x.align, style]);
}

/** What a reader sees of an entry, in words: its number format, font marks and colours, and border. */
export function looksOf(x: Pick<XfFacts, "code" | "font" | "fill" | "border">): string[] {
  const parts: string[] = [];
  if (x.code !== "General") parts.push(x.code);
  if (x.font.bold) parts.push("bold");
  if (x.font.italic) parts.push("italic");
  if (x.font.underline !== null) parts.push("underlined");
  if (x.font.strike) parts.push("struck through");
  if (x.font.color !== null && x.font.color !== "000000")
    parts.push(`${colorName(x.font.color)} font`);
  if (x.fill !== null) parts.push(`${colorName(x.fill)} fill`);
  if (x.border) parts.push("border");
  return parts;
}

function labelOf(x: XfFacts, style: string | null): string {
  if (style !== null) return style;
  const parts = looksOf(x);
  return parts.length === 0 ? "General" : parts.join(" · ");
}

class Table implements StyleTable {
  readonly classes: readonly StyleClass[];
  readonly xfs: readonly XfModel[];
  readonly numFmts: ReadonlyMap<number, string>;
  readonly cellStyles: readonly string[];
  readonly dxfs: number;
  readonly theme: readonly (string | null)[];
  readonly #byId: ReadonlyMap<string, StyleClass>;

  constructor(read: StylesRead, classes: StyleClass[], xfs: XfModel[]) {
    this.classes = classes;
    this.xfs = xfs;
    this.numFmts = read.numFmts;
    this.cellStyles = read.cellStyles;
    this.dxfs = read.dxfs;
    this.theme = read.theme;
    this.#byId = new Map(classes.map((c) => [c.id, c]));
  }

  xf(index: XfIndex): XfModel | undefined {
    return this.xfs[index] ?? this.xfs[0];
  }

  classOf(index: XfIndex): StyleClass | undefined {
    const x = this.xf(index);
    return x === undefined ? undefined : this.#byId.get(x.class);
  }
}

/** Whether the two tables were read from the same styles, so that an entry of one is that of the other. */
export const isOneTable = (a: StyleTable, b: StyleTable): boolean => a === b || (SOURCE.has(a) && SOURCE.get(a) === SOURCE.get(b));
const SOURCE = new WeakMap<StyleTable, StylesRead>();
/** An entry of the styles, and how many cells have it. */
export type XfCount = readonly [xf: XfIndex, cells: number];

/** The style table, with classes numbered by the xf of each cell in tab order: `used`, each with how many have it. */
export function styleTable(read: StylesRead, used: Iterable<XfCount>): StyleTable {
  const table = tableOf(read, used);
  SOURCE.set(table, read);
  return table;
}

function tableOf(read: StylesRead, used: Iterable<XfCount>): StyleTable {
  const facts = read.xfs.length === 0 ? [DEFAULT_XF] : read.xfs;
  const keyOf = facts.map((x) => visibleKey(x, read.styleNames.get(x.xfId) ?? null));
  const order: string[] = [];
  const counts = new Map<string, number>();
  const seen = new Set<string>();
  const note = (key: string): void => {
    if (!seen.has(key)) {
      seen.add(key);
      order.push(key);
    }
  };
  for (const [xf, n] of used) {
    const key = keyOf[xf] ?? keyOf[0] ?? "";
    note(key);
    counts.set(key, (counts.get(key) ?? 0) + n);
  }
  keyOf.forEach(note);
  const idOf = new Map(order.map((key, k) => [key, `S${k + 1}` as StyleClassId]));
  const members = new Map<string, XfIndex[]>();
  keyOf.forEach((key, k) => members.set(key, [...(members.get(key) ?? []), k as XfIndex]));
  const classes = order.map((key): StyleClass => {
    const xfs = members.get(key) ?? [];
    const first = facts[xfs[0] ?? 0] ?? DEFAULT_XF;
    return {
      id: idOf.get(key) ?? ("S0" as StyleClassId),
      xfs,
      label: labelOf(first, read.styleNames.get(first.xfId) ?? null),
      numberFormat: { code: first.code, kind: formatKind(first.code) },
      font: first.font,
      fill: first.fill,
      border: first.border,
      align: first.align,
      cells: counts.get(key) ?? 0,
    };
  });
  const xfs = facts.map((x, k): XfModel => ({
    index: k as XfIndex,
    class: idOf.get(keyOf[k] ?? "") ?? ("S0" as StyleClassId),
    numFmtId: x.numFmtId,
    code: x.code,
    protection: x.protection,
    sides: x.sides,
    style: read.styleNames.get(x.xfId) ?? null,
    own: x.own,
  }));
  return new Table(read, classes, xfs);
}
