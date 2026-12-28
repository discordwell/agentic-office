// The table styles PowerPoint knows by their id where a deck names one and does not hold it, as python-pptx leaves every
// table it makes: "Medium Style 2" of the text colour and of each accent, the one a new table has, and the two with no
// style. Their look is as PowerPoint writes it into ppt/tableStyles.xml once a deck is saved with it.
import type { ColorRef, ColorValue } from "@agentic-office/contracts";
import type { DeckModel, Fill, TableBand, TableStyleModel, TableTextStyle } from "./model.ts";

const named = (slot: ColorRef, ...mods: string[]): ColorValue => ({ slot, mods });
const text = (color: ColorValue, bold: boolean | null): TableTextStyle => ({ bold, italic: null, font: { theme: "minor" }, color });

/** Its head, foot and end columns light on its colour, and its rows striped in two tints of it. */
function medium2(id: string, name: string, slot: ColorRef): TableStyleModel {
  const led: readonly TableBand[] = ["lastCol", "firstCol", "lastRow", "firstRow"];
  const pale: Fill = named(slot, "tint=40000");
  return {
    id,
    name,
    bands: new Map([["wholeTbl", text(named("dk1"), null)], ...led.map((b) => [b, text(named("lt1"), true)] as const)]),
    fills: new Map<TableBand, Fill>([["wholeTbl", named(slot, "tint=20000")], ["band1H", pale], ["band1V", pale], ...led.map((b) => [b, named(slot)] as const)]),
    back: "inherited",
  };
}

const plain = (id: string, name: string): TableStyleModel => ({
  id,
  name,
  bands: new Map([["wholeTbl", text(named("tx1"), null)]]),
  fills: new Map<TableBand, Fill>([["wholeTbl", "none"]]),
  back: "inherited",
});

const BUILT_IN: ReadonlyMap<string, TableStyleModel> = new Map(
  [
    medium2("{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}", "Medium Style 2", "dk1"),
    medium2("{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}", "Medium Style 2 - Accent 1", "accent1"),
    medium2("{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}", "Medium Style 2 - Accent 2", "accent2"),
    medium2("{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}", "Medium Style 2 - Accent 3", "accent3"),
    medium2("{00A15C55-8517-42AA-B614-E9B94910E393}", "Medium Style 2 - Accent 4", "accent4"),
    medium2("{7DF18680-E054-41AD-8BC1-D1AEF772440D}", "Medium Style 2 - Accent 5", "accent5"),
    medium2("{93296810-A885-4BE3-A3E7-6D5BEEA58F35}", "Medium Style 2 - Accent 6", "accent6"),
    plain("{2D5ABB26-0587-4C30-8999-92F81FD0307C}", "No Style, No Grid"),
    plain("{5940675A-B579-460E-94D1-54222C63F5DA}", "No Style, Table Grid"),
  ].map((s) => [s.id, s] as const),
);

/** The same object for the same styles, so that what is kept of a slide (by-slide.ts) holds in the deck's next version. */
const WITH = new WeakMap<DeckModel["tableStyles"], DeckModel["tableStyles"]>();

/** The deck with the styles PowerPoint would draw its tables in added to those it holds. */
export function withBuiltInStyles(deck: DeckModel): DeckModel {
  const own = deck.tableStyles;
  const tableStyles = WITH.get(own) ?? { ...own, styles: new Map([...BUILT_IN, ...own.styles]) };
  WITH.set(own, tableStyles);
  return { ...deck, tableStyles };
}
