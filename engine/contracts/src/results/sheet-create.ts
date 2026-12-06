// doc.create's result for a workbook as the model reads it: what was made, that it is new and empty, its sheets as
// a read's map lines name them, and the first write as one call, so the next turn writes and does not read. The
// call names the new file, so it applies where the session holds another workbook too. The END line gives the base.
import type { CallRenderer } from "@agentic-office/tools";
import { sheetFacts } from "../sheet-view/sheets.ts";
import type { SheetCreateOutput } from "../tools/create.ts";

/** The shape of the first write; "…" marks what the model fills in. A range's values are its rows. */
const FIRST_CELLS = [
  {
    at: "A1:B2",
    values: [
      ["…", "…"],
      ["…", "…"],
    ],
  },
];

export function renderSheetCreated(out: SheetCreateOutput, render: CallRenderer): string {
  const first = out.sheets[0]?.name ?? "";
  const call = render.call("sheet.set", {
    doc: out.doc,
    base: out.draft,
    sheet: first,
    cells: FIRST_CELLS,
  });
  return [
    `CREATED doc.create · "${out.doc}" · a new workbook · draft ${out.draft}`,
    "the file is new and empty: your edits are kept at once, and an empty cell needs no expect",
    ...out.sheets.map((s) => sheetFacts({ sheet: s.name, used: s.used, frozen: null }).join(" · ")),
    `next: ${call}, with your own labels, numbers and formulas as the rows of a range from A1`,
    `END created · draft ${out.draft} · use base ${out.draft} for your first write`,
  ].join("\n");
}
