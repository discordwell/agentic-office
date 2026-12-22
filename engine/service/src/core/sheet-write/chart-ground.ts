// The colours a worksheet's charts are seen in and on: the workbook's theme, on the white a new chart fills its frame
// with (the theme's light background); a workbook with no theme draws the Office theme's.
import type { OpenDocument } from "@agentic-office/contracts";
import { OFFICE_GROUND, type Ground } from "../charts/index.ts";
import { mainDocumentPart, partXml, relationshipsOf } from "../opc/index.ts";
import { relOfType } from "../sml/book-parts.ts";
import { THEME_ORDER, themeColors } from "../sml/colors.ts";

/** Names a colour map gives a theme's own: a chart of a workbook has the default map. */
const MAPPED: Readonly<Record<string, string>> = { tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" };

export function bookGround(doc: OpenDocument): Ground {
  const part = relOfType(relationshipsOf(doc, mainDocumentPart(doc)), "theme")?.part;
  const x = part == null ? undefined : partXml(doc, part);
  if (x?.ok !== true) return OFFICE_GROUND;
  const colours = themeColors(x.xml.tokens);
  const colour = (slot: string): string | null => colours[THEME_ORDER.indexOf(MAPPED[slot] ?? slot)] ?? null;
  return { colour, under: colour("lt1") ?? "FFFFFF" };
}
