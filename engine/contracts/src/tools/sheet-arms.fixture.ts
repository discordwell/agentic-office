// The [domain.sheet] tables of the workbook arms, by arm id, as smol-toml parses the arm files. wb-script's table
// parses, and its text is wb-xa's, since no sheet.script tool exists.
export const SHEET_ARM_TABLES: Readonly<Record<string, Readonly<Record<string, unknown>>>> = {
  "wb-xa": {},
  "wb-control": {},
  "wb-xb": { view: "x_b" },
  "wb-noclass": { classes: "off" },
  "wb-label": { targets: "address_or_label" },
  "wb-expect-optional": { expect: "optional" },
  "wb-finish": { finishWithWrites: true },
  "wb-batch": { batchSentence: true },
  "wb-script": { script: true },
};
export const SHEET_ARMS: readonly string[] = Object.keys(SHEET_ARM_TABLES);
