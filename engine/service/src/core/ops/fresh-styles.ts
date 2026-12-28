// The built-in paragraph styles a file does not define, each as the save that first gives a line one adds it: a look
// typed for one in styles.md is read against that look, so the save that writes the line writes its look too.
import { builtinStyle, builtinXml, BUILTIN_STYLES } from "../styles/builtins.ts";
import { displayName, normalLeftOut, type StyleSheet } from "../styles/index.ts";
import { withStyle } from "./first-use.ts";
import { marginStyleXml } from "./section-made.ts";

export interface FreshStyle {
  readonly id: string;
  /** The name a read shows once the file defines it. */
  readonly name: string;
  /** The styles with it defined as the save adds it. */
  readonly sheet: StyleSheet;
  readonly xml: string;
}

/**
 * Each of them, a header's and a footer's too, that no style of the file is named as; hidden ones, a note's, left out. `across`:
 * the width of the page's text in twentieths of a point, which a header's tab stops stand at.
 */
export function freshStyles(sheet: StyleSheet, across = 0): FreshStyle[] {
  const named = new Set([...sheet.byId].map(([id]) => displayName(sheet, id, id).toLowerCase()));
  const made = [
    ...BUILTIN_STYLES.flatMap((s) =>
      s.type === "paragraph" && s.hidden !== true && builtinStyle(sheet, s.id, s.type) !== null
        ? [{ id: s.id, xml: builtinXml(sheet, s) }]
        : [],
    ),
    ...(["Header", "Footer"] as const).flatMap((id) =>
      sheet.byId.has(id) ? [] : [{ id, xml: marginStyleXml(sheet, id, across) }],
    ),
  ];
  return made
    .map((s) => ({ ...s, sheet: withStyle(sheet, s.id, s.xml) }))
    .map((s) => ({ ...s, name: displayName(s.sheet, s.id, s.id) }))
    .filter((s) => !named.has(s.name.toLowerCase()));
}

/**
 * The paragraph style of this name that the file does not define and can be given: the Normal it leaves out, else one of
 * those above. Null for a name the file has or Word does not know.
 */
export function lackedStyle(sheet: StyleSheet, name: string, across = 0): FreshStyle | null {
  const want = name.trim().toLowerCase();
  const normal = want === "normal" ? normalLeftOut(sheet, "Normal") : null;
  if (normal !== null) return { id: "Normal", name: "Normal", sheet: withStyle(sheet, "Normal", normal), xml: normal };
  return freshStyles(sheet, across).find((s) => s.name.toLowerCase() === want) ?? null;
}
