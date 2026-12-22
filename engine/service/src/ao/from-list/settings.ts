// What a person says of a list after its name, "stock.csv · semicolon · dates day first": how to cut and read it where
// the file does not tell.
import type { DayOrder } from "./dates.ts";
import type { Separator } from "./rows.ts";

export type DecimalMark = "comma" | "point";

export interface ListSettings {
  readonly separator: Separator | null;
  readonly order: DayOrder | null;
  readonly decimal: DecimalMark | null;
  readonly header: boolean;
}

const SETTINGS: Readonly<Record<string, Partial<ListSettings>>> = {
  comma: { separator: "comma" },
  semicolon: { separator: "semicolon" },
  tab: { separator: "tab" },
  bar: { separator: "bar" },
  "dates day first": { order: "day" },
  "dates month first": { order: "month" },
  "decimal comma": { decimal: "comma" },
  "decimal point": { decimal: "point" },
  "no header": { header: false },
};

/** The settings, or the words that are none and those that are. */
export function readSettings(words: string): ListSettings | { readonly why: string } {
  const asked = words.split("·").map((w) => w.trim().toLowerCase()).filter((w) => w !== "");
  const wrong = asked.find((w) => !Object.hasOwn(SETTINGS, w));
  if (wrong !== undefined)
    return { why: `"${wrong}" is no setting of a list. After the file's name and a · write one or more of: ${Object.keys(SETTINGS).join(" · ")}` };
  return Object.assign({ separator: null, order: null, decimal: null, header: true }, ...asked.map((w) => SETTINGS[w])) as ListSettings;
}
