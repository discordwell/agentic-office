// The paragraph and table styles a file defines that no line uses: styles.md names them, so a new table or line can
// take the look the document was made with. Without them a new table comes plain, or a reader looks in the file's
// styles.xml for its table styles.
import type { ProjectedBlock } from "@agentic-office/contracts";
import { displayName, type StyleSheet } from "../../../core/index.ts";

/** At most this many are named; the rest are counted. */
const NAMED = 24;

/** "[Quote]" for a paragraph style, "table Grid Table 4" for a table style, in the file's order; none when all are used. */
export function unusedStyles(sheet: StyleSheet, blocks: readonly ProjectedBlock[]): string[] {
  const used = new Set(blocks.flatMap((b) => ("style" in b ? [b.style.toLowerCase()] : [])));
  const out: string[] = [];
  for (const [id, s] of sheet.byId) {
    if (s.type !== "paragraph" && s.type !== "table") continue;
    if (id === sheet.defaultTable || id === sheet.defaultParagraph) continue;
    const name = displayName(sheet, id, id);
    if (!used.has(name.toLowerCase())) out.push(s.type === "table" ? `table ${name}` : `[${name}]`);
  }
  return out.length <= NAMED ? out : [...out.slice(0, NAMED), `${out.length - NAMED} more`];
}
