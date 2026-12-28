// The colours the charts of a workbook or a Word document are seen in and on: its theme, on the white a new chart fills
// its frame with (the theme's light background); a file with no theme draws the Office theme's.
import type { OpenDocument } from "@agentic-office/contracts";
import { mainDocumentPart, partXml, relationshipsOf } from "../opc/index.ts";
import { relOfType } from "../sml/book-parts.ts";
import { THEME_ORDER, themeColors } from "../sml/colors.ts";
import { OFFICE_GROUND } from "./paint.ts";
import type { Ground } from "./shades.ts";

/** Names a colour map gives a theme's own: a chart of either has the default map. */
const MAPPED: Readonly<Record<string, string>> = { tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" };

export function themeGround(doc: OpenDocument): Ground {
  const part = relOfType(relationshipsOf(doc, mainDocumentPart(doc)), "theme")?.part;
  const x = part == null ? undefined : partXml(doc, part);
  if (x?.ok !== true) return OFFICE_GROUND;
  const colours = themeColors(x.xml.tokens);
  const colour = (slot: string): string | null => colours[THEME_ORDER.indexOf(MAPPED[slot] ?? slot)] ?? null;
  return { colour, under: colour("lt1") ?? "FFFFFF" };
}
