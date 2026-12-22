// The colours the colour buttons of Office name, by the names people type for them: a folder shows and stores RRGGBB.
const COLOURS: Readonly<Record<string, string>> = {
  black: "000000",
  white: "FFFFFF",
  "dark red": "C00000",
  red: "FF0000",
  orange: "FFC000",
  yellow: "FFFF00",
  "light green": "92D050",
  green: "00B050",
  "light blue": "00B0F0",
  blue: "0070C0",
  "dark blue": "002060",
  navy: "002060",
  purple: "7030A0",
  "light gray": "D9D9D9",
  gray: "808080",
  "dark gray": "404040",
};
/** Those names as a pattern, `light blue` before `blue`, gray with an e too. */
export const COLOUR_NAMES: string = Object.keys(COLOURS)
  .toSorted((a, b) => b.length - a.length)
  .join("|")
  .replaceAll("gray", "gr[ae]y");
export const colourNamed = (name: string): string | undefined => COLOURS[name.toLowerCase().replace("grey", "gray")];
