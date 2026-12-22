// The paragraph style a style's format changes: the one its block has, or the one it names (SetParagraph.ofStyle), which no
// paragraph need have; one of Word's own that the file does not define is defined first, as a line's first use does.
import type { SetParagraph } from "@agentic-office/types";
import { findStyle, normalLeftOut, paragraphStyleId, type StyleSheet } from "../styles/index.ts";
import { sectionProps, setupOf, type WPara } from "../wml/index.ts";
import { freshStyles } from "./fresh-styles.ts";
import type { Context } from "./targets.ts";

export interface StyleAsked {
  readonly id: string;
  /** The file's styles with it among them. */
  readonly sheet: StyleSheet;
  /** Its w:style where the file has none. */
  readonly made: string | null;
}

/** The width of the last section's text in twentieths of a point; 0 for a file with no section. */
function textWidth(c: Context): number {
  const n = c.wdoc.stories.find((s) => s.scope === "body")?.named;
  const sect = n === undefined ? undefined : sectionProps(n).at(-1);
  if (n === undefined || sect === undefined) return 0;
  const { width, margins } = setupOf(n, sect);
  return width - margins.left - margins.right;
}

export function styleAsked(c: Context, op: SetParagraph, p: WPara): StyleAsked {
  const sheet = c.wdoc.sheet;
  const own = paragraphStyleId(sheet, p.styleId);
  if (op.toStyle !== true || op.ofStyle === undefined)
    return { id: own, sheet, made: normalLeftOut(sheet, own) };
  const found = findStyle(sheet, op.ofStyle, "paragraph");
  if (found.ok) return { id: found.style.id, sheet, made: null };
  const want = op.ofStyle.toLowerCase();
  const fresh = freshStyles(sheet, textWidth(c)).find((s) => s.name.toLowerCase() === want);
  return fresh === undefined
    ? { id: op.ofStyle, sheet, made: null }
    : { id: fresh.id, sheet: fresh.sheet, made: fresh.xml };
}
