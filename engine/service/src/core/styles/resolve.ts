// A run's effective properties (ECMA-376 Part 1 17.7.2, the style hierarchy): the document defaults, then the table
// style with its conditional formats, the paragraph style's chain, the character style's chain, then direct
// formatting. Within one style kind basedOn is last-wins. A toggle property set by more than one style kind is the
// exclusive or of their values, so bold in both the paragraph style and the character style reads as not bold; when
// no style kind sets it the defaults' value holds, and direct formatting sets it outright. Theme fonts resolve
// through the theme, and one the package lacks stays unresolved.
import {
  FONT_SLOTS,
  mergeProps,
  THEME_ATTRS,
  TOGGLE_KEYS,
  type FontRef,
  type FontSlot,
  type RunProps,
} from "./props.ts";
import { facesDrawn, type Faces } from "./run-fonts.ts";
import { styleChain, type StyleSheet } from "./styles.ts";
import { resolveThemeFont } from "./theme.ts";

/** A table style's conditional formats this module applies, in the order they apply (the order is inference). */
export const CONDITIONS = ["firstCol", "lastCol", "firstRow", "lastRow"] as const;
export type Condition = (typeof CONDITIONS)[number];

/** What a paragraph in a table cell takes from the table: its style and the conditional formats on for the cell. */
export interface CellStyle {
  /** The table's style, or the default table style; null when neither. */
  readonly style: string | null;
  readonly conditions: readonly Condition[];
}

type Mutable<T> = { -readonly [K in keyof T]: T[K] };
const levels = new WeakMap<StyleSheet, Map<string, RunProps>>();

function cached(sheet: StyleSheet, key: string, make: () => RunProps): RunProps {
  let cache = levels.get(sheet);
  if (cache === undefined) {
    cache = new Map();
    levels.set(sheet, cache);
  }
  const hit = cache.get(key);
  if (hit !== undefined) return hit;
  const made = make();
  cache.set(key, made);
  return made;
}

/** One style kind's level: its chain merged, the root first. */
function chainLevel(sheet: StyleSheet, id: string | null): RunProps {
  if (id === null) return {};
  return cached(sheet, `s\u0000${id}`, () =>
    styleChain(sheet, id).reduce((acc, s) => mergeProps(acc, s.rPr), {}),
  );
}

/** The table level: the style's own run properties, its wholeTable format, then each condition on for the cell. */
function tableLevel(sheet: StyleSheet, cell: CellStyle | null): RunProps {
  if (cell === null || cell.style === null) return {};
  const on = CONDITIONS.filter((c) => cell.conditions.includes(c));
  return cached(sheet, `t\u0000${cell.style}\u0000${on.join(",")}`, () => {
    const chain = styleChain(sheet, cell.style);
    let props: RunProps = chain.reduce((acc, s) => mergeProps(acc, s.rPr), {});
    for (const type of ["wholeTable", ...on])
      for (const s of chain) props = mergeProps(props, s.conditional.get(type) ?? {});
    return props;
  });
}

/** Each slot's theme font resolved to a typeface where the theme has it; the Latin typeface as `font`. */
function resolveFonts(sheet: StyleSheet, p: Mutable<RunProps>): void {
  delete p.font;
  if (p.fonts === undefined) return;
  const fonts: Partial<Record<FontSlot, FontRef>> = {};
  for (const [slot, ref] of Object.entries(p.fonts) as [FontSlot, FontRef][]) {
    const face =
      "face" in ref ? ref.face : resolveThemeFont(sheet.theme, sheet.fontLang, ref.theme);
    fonts[slot] = face === null ? ref : { face };
  }
  p.fonts = fonts;
  const latin = fonts.ascii ?? fonts.hAnsi;
  if (latin !== undefined && "face" in latin) p.font = latin.face;
}

/** The typeface properties state for each slot, a theme's as the theme has it; a slot they leave out is not in it. */
export function slotFaces(sheet: StyleSheet, p: RunProps): ReadonlyMap<FontSlot, string> {
  const props: Mutable<RunProps> = p.fonts === undefined ? {} : { fonts: p.fonts };
  resolveFonts(sheet, props);
  return new Map(FONT_SLOTS.flatMap((slot) => {
    const ref = props.fonts?.[slot];
    return ref !== undefined && "face" in ref ? [[slot, ref.face] as const] : [];
  }));
}

/** The typeface w:rFonts markup `xml` states for letters of each script, a theme's as the theme has it. */
export function facesStated(sheet: StyleSheet, xml: string): Faces {
  const stated = (name: string): string | undefined =>
    new RegExp(`[\\s:]${name}="([^"]*)"`, "u").exec(xml)?.[1];
  const refs = FONT_SLOTS.flatMap((slot): [FontSlot, FontRef][] => {
    const [theme, face] = [stated(THEME_ATTRS[slot]), stated(slot)];
    return theme !== undefined ? [[slot, { theme }]] : face !== undefined ? [[slot, { face }]] : [];
  });
  const props: Mutable<RunProps> = { fonts: Object.fromEntries(refs) };
  resolveFonts(sheet, props);
  return facesDrawn(props);
}

/** The style levels' properties beneath direct formatting, toggles combined across the kinds. */
export function styledProps(
  sheet: StyleSheet,
  pStyle: string | null,
  rStyle: string | null,
  cell: CellStyle | null = null,
): RunProps {
  const key = `r\u0000${pStyle ?? ""}\u0000${rStyle ?? ""}\u0000${cell?.style ?? ""}\u0000${cell?.conditions.join(",") ?? ""}`;
  return cached(sheet, key, () => {
    const kinds = [tableLevel(sheet, cell), chainLevel(sheet, pStyle), chainLevel(sheet, rStyle)];
    const out: Mutable<RunProps> = { ...kinds.reduce(mergeProps, sheet.defaults) };
    for (const t of TOGGLE_KEYS) {
      const stated = kinds.flatMap((k) => (k[t] === undefined ? [] : [k[t]]));
      if (stated.length > 0) out[t] = stated.filter(Boolean).length % 2 === 1;
      else if (sheet.defaults[t] !== undefined) out[t] = sheet.defaults[t];
      else delete out[t];
    }
    return out;
  });
}

/** The effective properties of a run: the style levels, then its direct properties, fonts resolved. One object for all alike. */
export function effectiveProps(
  sheet: StyleSheet,
  pStyle: string | null,
  rStyle: string | null,
  direct: RunProps,
  cell: CellStyle | null = null,
): RunProps {
  const key = `e\u0000${pStyle ?? ""}\u0000${rStyle ?? ""}\u0000${cell?.style ?? ""}\u0000${cell?.conditions.join(",") ?? ""}\u0000${directKey(direct)}`;
  return cached(sheet, key, () => effectiveAnew(sheet, pStyle, rStyle, direct, cell));
}

const KEYS = new WeakMap<RunProps, string>();
function directKey(direct: RunProps): string {
  if (Object.keys(direct).length === 0) return "";
  const had = KEYS.get(direct);
  if (had !== undefined) return had;
  const key = JSON.stringify(direct);
  KEYS.set(direct, key);
  return key;
}

function effectiveAnew(
  sheet: StyleSheet,
  pStyle: string | null,
  rStyle: string | null,
  direct: RunProps,
  cell: CellStyle | null,
): RunProps {
  const out: Mutable<RunProps> = {
    ...mergeProps(styledProps(sheet, pStyle, rStyle, cell), direct),
  };
  resolveFonts(sheet, out);
  return out;
}
