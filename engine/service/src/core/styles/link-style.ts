// The look of a link: the character style Word gives words a person makes a link, Hyperlink, by whatever id and name
// the file has it, or Word's own where it has none.
import { builtinStyle, type BuiltinStyle } from "./builtins.ts";
import { findStyle } from "./lookup.ts";
import type { StyleSheet } from "./styles.ts";

/** The names a file gives the style of a link and of one already opened: Word's, then LibreOffice's. */
const UNOPENED = ["Hyperlink", "Internet Link"];
const NAMES: ReadonlySet<string> = new Set([
  "hyperlink",
  "followedhyperlink",
  "internetlink",
  "visitedinternetlink",
]);
const key = (name: string | null): string => (name ?? "").replace(/\s+/gu, "").toLowerCase();

/** The style of a link: the document's own, or Word's to add. */
export function linkStyle(sheet: StyleSheet): {
  readonly id: string;
  readonly built: BuiltinStyle | null;
} {
  for (const name of UNOPENED) {
    const found = findStyle(sheet, name, "character");
    if (found.ok) return { id: found.style.id, built: null };
  }
  const built = builtinStyle(sheet, "Hyperlink", "character");
  return { id: built?.id ?? "Hyperlink", built };
}

/** Whether a run's character style is a link's look. */
export const isLinkStyle = (sheet: StyleSheet, id: string | undefined): boolean =>
  id !== undefined && (NAMES.has(key(id)) || NAMES.has(key(sheet.byId.get(id)?.name ?? null)));
