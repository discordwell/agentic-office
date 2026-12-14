// A table style built from the theme's colours, for a deck with no table style of its own: a header row filled with
// accent1 in bold lt1 or dk1, whichever has the higher contrast on accent1, body rows tinted from accent1 and banded,
// white rules between cells, text in the theme's body font. Every colour is a scheme reference, so the style follows
// the theme. It is written into ppt/tableStyles.xml, which a deck made from nothing lacks and then gains with its
// relationship.
import type { PartName, ThemeSlot } from "@agentic-office/types";
import { contrast } from "../../checks/sheet-look.ts";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { appendToRoot, freeName, XML_DECLARATION } from "../../opc/edits.ts";
import { A } from "../../pml/xml.ts";
import { relType, type PartPlan } from "../parts.ts";

/** Its id, fixed so a replay writes the same bytes and a second table finds the first one's style. */
export const THEME_STYLE_ID = "{8F44A2AB-5E0B-4C2A-9D1F-3B6C7E2A9D10}";
const TYPE = "application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml";

/** The header's text in a theme's colours: lt1 or dk1, whichever has the higher contrast on accent1. */
const headerInk = (colors: Readonly<Record<ThemeSlot, string>> | undefined): "lt1" | "dk1" =>
  colors !== undefined &&
  contrast(colors.dk1, colors.accent1) > contrast(colors.lt1, colors.accent1)
    ? "dk1"
    : "lt1";

function styleXml(a: string, head: "lt1" | "dk1"): string {
  const p = a === "" ? "" : `${a}:`;
  const clr = (slot: string, tint: number | null): string =>
    `<${p}solidFill><${p}schemeClr val="${slot}">${tint === null ? "" : `<${p}tint val="${tint}"/>`}</${p}schemeClr></${p}solidFill>`;
  const line = `<${p}ln w="12700" cmpd="sng">${clr("lt1", null)}</${p}ln>`;
  const edges = ["left", "right", "top", "bottom", "insideH", "insideV"]
    .map((e) => `<${p}${e}>${line}</${p}${e}>`)
    .join("");
  const text = (bold: boolean, slot: string): string =>
    `<${p}tcTxStyle${bold ? ' b="on"' : ""}><${p}fontRef idx="minor"><${p}prstClr val="black"/></${p}fontRef><${p}schemeClr val="${slot}"/></${p}tcTxStyle>`;
  const fill = (slot: string, tint: number | null): string =>
    `<${p}fill>${clr(slot, tint)}</${p}fill>`;
  return (
    `<${p}tblStyle styleId="${THEME_STYLE_ID}" styleName="Theme Table - Accent 1">` +
    `<${p}wholeTbl>${text(false, "dk1")}<${p}tcStyle><${p}tcBdr>${edges}</${p}tcBdr>${fill("accent1", 20000)}</${p}tcStyle></${p}wholeTbl>` +
    `<${p}band1H><${p}tcStyle><${p}tcBdr/>${fill("accent1", 40000)}</${p}tcStyle></${p}band1H>` +
    `<${p}firstRow>${text(true, head)}<${p}tcStyle><${p}tcBdr/>${fill("accent1", null)}</${p}tcStyle></${p}firstRow>` +
    `</${p}tblStyle>`
  );
}

/** The style written into the deck's ppt/tableStyles.xml, or that part made with it, in `colors`' header ink. */
export function writeThemeStyle(
  plan: PartPlan,
  presentation: PartName,
  part: PartName | null,
  used: Iterable<string>,
  colors: Readonly<Record<ThemeSlot, string>> | undefined,
): void {
  const head = headerInk(colors);
  if (part !== null) {
    const t = plan.tokens(part);
    plan.splice(part, appendToRoot(t, styleXml(prefixFor(t, A) ?? "a", head)));
    return;
  }
  const taken = new Set([...used].map((x) => x.toLowerCase()));
  const named = freeName(plan.doc, "/ppt/", "tableStyles", false, taken);
  plan.add(
    named,
    `${XML_DECLARATION}<a:tblStyleLst xmlns:a="${A}" def="${THEME_STYLE_ID}">${styleXml("a", head)}</a:tblStyleLst>`,
    TYPE,
  );
  plan.relate(presentation, relType("tableStyles"), { part: named });
}
