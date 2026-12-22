// A new line with no words whose [ ] asks for something: it is written as an empty paragraph where that shows without
// words. Any other empty line spaces the text or parts two tables, and is no paragraph (spacer.ts, apart.ts).
import { metaFace } from "./faces.ts";
import type { BlockLine } from "./line.ts";
import { metaLook } from "./looks.ts";
import { wordless } from "./mark-look.ts";
import { PAGE_BREAK } from "./styles.ts";

/**
 * Whether a line has no words, and a look that shows without them: its space or line spacing, a rule or a box, a
 * fill, the font or size that gives it its height, or a new page for the table under it (`aboveTable`), which no line
 * of the table's takes.
 */
export function showsEmpty(l: BlockLine, aboveTable: boolean): boolean {
  if (!wordless(l) || l.marker !== null) return false;
  if (aboveTable && l.meta.includes(PAGE_BREAK)) return true;
  const { spaceBefore, spaceAfter, lineSpacing, border, shade } = metaLook(l.meta) ?? {};
  const { font, size } = metaFace(l.meta);
  const drawn = [border, shade].some((x) => x !== undefined && x !== null && x !== "none");
  return drawn || [spaceBefore, spaceAfter, lineSpacing, font, size].some((x) => x !== undefined);
}
