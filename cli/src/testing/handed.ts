// What a workbook handed to LibreOffice holds, for the tests that see it through a stand-in soffice.
import { modelOf } from "@agentic-office/service/folder/xlsx";

/** Each cell of the first sheet handed over that holds a formula or a value: "=" and its formula, else its value. */
export function handed(bytes: Uint8Array | undefined): Readonly<Record<string, string>> {
  const read = modelOf(bytes ?? new Uint8Array());
  if (typeof read === "string") throw new Error(read);
  const cells = read.model.sheets[0]?.cells;
  const out: Record<string, string> = {};
  for (const r of cells?.rowNumbers() ?? [])
    for (const c of cells?.row(r) ?? []) {
      const v = c.cached;
      const value = v === null ? "" : v.kind === "text" ? v.s : v.kind === "number" ? String(v.n) : v.kind === "error" ? v.e : String(v.b);
      out[`${"ABCDEFG"[c.at.col - 1] ?? "?"}${c.at.row}`] = c.formula === null ? value : `=${c.formula.stored}`;
    }
  return out;
}
