// How a new chart part names its colours and its face: a file with a theme through the theme, a file with none by the
// Office theme's own values, which a viewer could not resolve otherwise. Its texts are greys of the text colour, or on a
// dark slide in the one ink given.
import { OFFICE_THEME } from "../starters/theme.ts";

/** Each colour by value, as the Office theme has it, for a file with no theme of its own. */
const OFFICE: Readonly<Record<string, string>> = {
  ...Object.fromEntries(OFFICE_THEME.colors),
  bg1: "FFFFFF",
};

/** How a part names a colour and a face: through the theme, or by value. */
export interface Paint {
  readonly fill: (slot: string) => string;
  /** The text colour at `lum` thousandths of a percent of its luminance, as tx1 with lumMod. */
  readonly grey: (lum: number) => string;
  /** A text's fill: the ink given, else that grey. */
  readonly text: (lum: number) => string;
  readonly face: string;
}
const hex2 = (n: number): string => n.toString(16).toUpperCase().padStart(2, "0");

/** The names of a file's colours in DrawingML prefix `a`; `ink` is the theme colour its texts are in, absent for greys. */
export function paintOf(themed: boolean, a = "a:", ink?: string): Paint {
  const fill = (slot: string): string =>
    themed
      ? `<${a}solidFill><${a}schemeClr val="${slot}"/></${a}solidFill>`
      : `<${a}solidFill><${a}srgbClr val="${OFFICE[slot] ?? "000000"}"/></${a}solidFill>`;
  const grey = (lum: number): string => {
    if (themed)
      return `<${a}solidFill><${a}schemeClr val="tx1"><${a}lumMod val="${lum}"/><${a}lumOff val="${100_000 - lum}"/></${a}schemeClr></${a}solidFill>`;
    const v = hex2(Math.round((255 * (100_000 - lum)) / 100_000));
    return `<${a}solidFill><${a}srgbClr val="${v}${v}${v}"/></${a}solidFill>`;
  };
  return {
    fill,
    grey,
    text: ink === undefined ? grey : () => fill(ink),
    face: themed
      ? `<${a}latin typeface="+mn-lt"/><${a}ea typeface="+mn-ea"/><${a}cs typeface="+mn-cs"/>`
      : "",
  };
}
