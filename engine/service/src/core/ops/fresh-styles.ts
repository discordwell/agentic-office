// The built-in paragraph styles a file does not define, each as the save that first gives a line one adds it: a look
// typed for one in styles.md is read against that look, so the save that writes the line writes its look too.
import { builtinStyle, BUILTIN_STYLES } from "../styles/builtins.ts";
import { displayName, type StyleSheet } from "../styles/index.ts";
import { withBuiltin, withStyle } from "./first-use.ts";
import { marginStyleXml } from "./section-made.ts";

export interface FreshStyle {
  readonly id: string;
  /** The name a read shows once the file defines it. */
  readonly name: string;
  /** The styles with it defined as the save adds it. */
  readonly sheet: StyleSheet;
}

/** Each of them, Header and Footer too, that no style of the file is named as; hidden ones, a note's, left out. */
export function freshStyles(sheet: StyleSheet): FreshStyle[] {
  const named = new Set([...sheet.byId].map(([id]) => displayName(sheet, id, id).toLowerCase()));
  const made = [
    ...BUILTIN_STYLES.flatMap((s) =>
      s.type === "paragraph" && s.hidden !== true && builtinStyle(sheet, s.id, s.type) !== null
        ? [{ id: s.id, sheet: withBuiltin(sheet, s) }]
        : [],
    ),
    ...(["Header", "Footer"] as const).flatMap((id) =>
      sheet.byId.has(id) ? [] : [{ id, sheet: withStyle(sheet, id, marginStyleXml(sheet, id, 0)) }],
    ),
  ];
  return made
    .map((s) => ({ ...s, name: displayName(s.sheet, s.id, s.id) }))
    .filter((s) => !named.has(s.name.toLowerCase()));
}
