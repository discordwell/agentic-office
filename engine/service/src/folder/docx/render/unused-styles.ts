// The paragraph and table styles a file defines that no line uses: styles.md names them, so a new table or line can
// take the look the document was made with. Without them a new table comes plain, or a reader looks in the file's
// styles.xml for its table styles.
import type { StyleGap } from "@agentic-office/contracts/folder";
import {
  displayName,
  freshStyles,
  SLOT_SCRIPT,
  styleParaProps,
  type LanguageSlot,
  type StyleSheet,
} from "../../../core/index.ts";
import { keptWith } from "../../../core/kept.ts";
import { lookOf, styleLook, type StyleLook } from "./style-look.ts";

/** At most this many are named; the rest are counted. */
const NAMED = 24;

/** The paragraph styles no line uses, each as its id and name, in the file's order. `used`: the names of those lines use. */
export function unusedParagraphs(
  sheet: StyleSheet,
  used: ReadonlySet<string>,
): (readonly [string, string])[] {
  return [...sheet.byId].flatMap(([id, s]) => {
    const name = displayName(sheet, id, id);
    const unused = s.type === "paragraph" && id !== sheet.defaultParagraph;
    return unused && !used.has(name.toLowerCase()) ? [[id, name] as const] : [];
  });
}

/**
 * The look of each paragraph style no line shows, by its name: those no line uses, read into `looks` too, and the
 * built-in ones the file does not define, as the save that first gives a line one adds it. A row typed for one is
 * read against that look (diff/styles.ts).
 */
export function unseenLooks(
  sheet: StyleSheet,
  used: ReadonlySet<string>,
  looks: Map<string, StyleLook>,
  slots: readonly LanguageSlot[],
): ReadonlyMap<string, StyleLook> {
  return new Map([
    ...freshStyles(sheet).map((s) => [s.name, lookOf(s.sheet, s.id, slots.map((x) => SLOT_SCRIPT[x]))] as const),
    ...unusedParagraphs(sheet, used).map(
      ([id, name]) => [name, styleLook(looks, sheet, name, id, slots)] as const,
    ),
  ]);
}

/** "[Quote]" for a paragraph style, "table Grid Table 4" for a table style, in the file's order; none when all are used. */
export function unusedStyles(sheet: StyleSheet, used: ReadonlySet<string>): string[] {
  const out: string[] = [];
  for (const [id, s] of sheet.byId) {
    if (s.type !== "paragraph" && s.type !== "table") continue;
    if (id === sheet.defaultTable || id === sheet.defaultParagraph) continue;
    const name = displayName(sheet, id, id);
    if (!used.has(name.toLowerCase())) out.push(s.type === "table" ? `table ${name}` : `[${name}]`);
  }
  return out.length <= NAMED ? out : [...out.slice(0, NAMED), `${out.length - NAMED} more`];
}

/** Each paragraph style's space before and after, used or not, by its name: what a gap is written beside. */
export const styleGaps = (sheet: StyleSheet): ReadonlyMap<string, StyleGap> => gapsBy(sheet, [], () => gapsIn(sheet));
const gapsBy = keptWith<ReadonlyMap<string, StyleGap>>();

function gapsIn(sheet: StyleSheet): ReadonlyMap<string, StyleGap> {
  const out = new Map<string, StyleGap>();
  for (const [id, s] of sheet.byId) {
    if (s.type !== "paragraph") continue;
    const para = styleParaProps(sheet, id);
    out.set(displayName(sheet, id, id), { before: (para.before ?? 0) / 20, after: (para.after ?? 0) / 20 });
  }
  return out;
}
