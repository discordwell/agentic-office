// A workbook write tool's raw input repaired and parsed by the wire schema its arm serves: wb-label's sheet.set
// takes row and column labels, wb-noclass's sheet.format takes no class. The kernel's repairs are noted as the
// workbook's field_alias, its one repair of a field.
import {
  RevertInputSchema,
  SheetDeleteInputSchema,
  SheetFillInputSchema,
  SheetChartInputSchema,
  SheetFormatInputNoClassSchema,
  SheetFormatInputSchema,
  SheetInsertInputSchema,
  SheetSetInputByLabelSchema,
  SheetSetInputSchema,
  SheetTabsInputSchema,
  type ReceiptNote,
  type SheetArmSwitches,
  type SheetReceiptNote,
  type WireParsed,
} from "@agentic-office/contracts";
import { parseInput, type WireSchema } from "../kernel/input.ts";

function schemaOf(tool: string, arm: SheetArmSwitches): WireSchema<unknown> {
  switch (tool) {
    case "sheet.set":
      return arm.targets === "address_or_label" ? SheetSetInputByLabelSchema : SheetSetInputSchema;
    case "sheet.fill":
      return SheetFillInputSchema;
    case "sheet.insert":
      return SheetInsertInputSchema;
    case "sheet.delete":
      return SheetDeleteInputSchema;
    case "sheet.format":
      return arm.classes ? SheetFormatInputSchema : SheetFormatInputNoClassSchema;
    case "sheet.tabs":
      return SheetTabsInputSchema;
    case "sheet.chart":
      return SheetChartInputSchema;
    case "doc.revert":
      return RevertInputSchema;
    default:
      throw new TypeError(`${tool} is not a workbook write tool`);
  }
}

/** A kernel repair as the workbook's receipt notes it. */
function noteOf(n: ReceiptNote): SheetReceiptNote[] {
  if (n.note !== "input_repaired") return [];
  return [{ note: "field_alias", field: n.field, from: n.from, to: n.to }];
}

export async function wireOf(
  tool: string,
  raw: unknown,
  arm: () => Promise<SheetArmSwitches>,
): Promise<WireParsed<"xlsx">> {
  const parsed = parseInput(tool, schemaOf(tool, await arm()), raw);
  if (!parsed.ok) return parsed;
  return {
    ok: true,
    value: parsed.value as Readonly<Record<string, unknown>>,
    notes: parsed.notes.flatMap(noteOf),
  };
}
