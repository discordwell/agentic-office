import { generalText, renderNumber } from "../sml/index.ts";

/** A point as the chart's number format draws it; "" for an empty point. */
export function pointText(
  v: string | number | null,
  formatCode: string | null,
  date1904: boolean,
): string {
  if (v === null) return "";
  if (typeof v === "string") return v;
  if (formatCode === null || formatCode === "General") return generalText(v);
  const r = renderNumber({ kind: "number", n: v }, formatCode, date1904);
  return "shown" in r ? r.shown.trim() : generalText(v);
}
