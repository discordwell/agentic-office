// How a new chart part names its colours and its face: a file with a theme through the theme, a file with none by the
// Office theme's own values, which a viewer could not resolve otherwise. Its texts are greys of the text colour and its
// rules a faint one; on a dark slide its texts are in the one ink given, its rules that ink let faintly through, and its
// series the accents as much lighter as they need to show.
import { escapeAttribute } from "../xml/escape.ts";
import { OFFICE_THEME } from "../starters/theme.ts";
import { shadeAt, shaded, shadeMods, type Ground, type SeriesInk } from "./shades.ts";

/** Each colour by value, as the Office theme has it, for a file with no theme of its own. */
const OFFICE: Readonly<Record<string, string>> = {
  ...Object.fromEntries(OFFICE_THEME.colors),
  bg1: "FFFFFF",
};
/** Office's own colours on white, for a chart of a file with no theme. */
export const OFFICE_GROUND: Ground = { colour: (slot) => OFFICE[slot] ?? null, under: "FFFFFF" };

/** How a chart is drawn on a dark slide. */
export interface OnDark {
  /** The theme colour its texts are in. */
  readonly ink: string;
  /** How much lighter each of the six accents is drawn, in thousandths of a percent; 0: as it is. */
  readonly lighter: readonly number[];
}

/** The faces a chart's words name, each absent for the theme's body face; `eastAsia` draws East Asian letters alone. */
export interface Faces {
  readonly face?: string | undefined;
  readonly eastAsia?: string | undefined;
}

/** How a part names a colour and a face: through the theme, or by value. */
export interface Paint {
  readonly fill: (slot: string) => string;
  /** The text colour at `lum` thousandths of a percent of its luminance, as tx1 with lumMod. */
  readonly grey: (lum: number) => string;
  /** A text's fill: the ink given, else that grey. */
  readonly text: (lum: number) => string;
  /** Series `i`'s accent, or its shade. */
  readonly series: (i: number) => string;
  /** A gridline's or an axis line's fill, faint on the slide. */
  readonly rule: string;
  readonly face: string;
  /** Its texts are dark: no dark slide is under it. */
  readonly light: boolean;
}
const hex2 = (n: number): string => n.toString(16).toUpperCase().padStart(2, "0");

/** The grey of a light slide's rule, in thousandths of a percent of the text colour's luminance. */
const RULE = 15_000;
/** The text colour at `lum` thousandths of a percent of its luminance, as a theme names it. */
const greyOf = (lum: number, a: string): string =>
  `<${a}schemeClr val="tx1"><${a}lumMod val="${lum}"/><${a}lumOff val="${100_000 - lum}"/></${a}schemeClr>`;
/** The colour of a rule in a file with a theme: a light grey, or a dark slide's ink at a quarter of its strength. */
export const ruleColour = (ink: string | null, a = "a:"): string =>
  ink === null
    ? greyOf(RULE, a)
    : `<${a}schemeClr val="${ink}"><${a}alpha val="25000"/></${a}schemeClr>`;

/** The faces of a chart's words: those named, the rest the theme's where the file has one. */
export function facesXml(themed: boolean, a: string, { face, eastAsia }: Faces): string {
  const kid = (slot: string, name: string): string => `<${a}${slot} typeface="${escapeAttribute(name)}"/>`;
  const theme = (slot: string, name: string): string => (themed && face === undefined ? kid(slot, name) : "");
  const latin = face === undefined ? theme("latin", "+mn-lt") : kid("latin", face);
  return latin + (eastAsia === undefined ? theme("ea", "+mn-ea") : kid("ea", eastAsia)) + theme("cs", "+mn-cs");
}

/**
 * The names of a file's colours in DrawingML prefix `a`, as a chart on a dark slide takes them where `dark` is given.
 * `shades`: each series' colour by its c:idx; one with none takes the colour at that place in their order (shades.ts).
 */
export function paintOf(themed: boolean, a = "a:", dark?: OnDark, faces: Faces = {}, shades: readonly (SeriesInk | undefined)[] = []): Paint {
  const fill = (slot: string): string =>
    themed
      ? `<${a}solidFill><${a}schemeClr val="${slot}"/></${a}solidFill>`
      : `<${a}solidFill><${a}srgbClr val="${OFFICE[slot] ?? "000000"}"/></${a}solidFill>`;
  const grey = (lum: number): string => {
    if (themed) return `<${a}solidFill>${greyOf(lum, a)}</${a}solidFill>`;
    const v = hex2(Math.round((255 * (100_000 - lum)) / 100_000));
    return `<${a}solidFill><${a}srgbClr val="${v}${v}${v}"/></${a}solidFill>`;
  };
  const series = (i: number): string => {
    const shade = shades[i] ?? shadeAt(i, dark?.lighter);
    if (typeof shade === "string") return `<${a}solidFill>${shade.replace(/<(\/?)a:/gu, `<$1${a}`)}</${a}solidFill>`;
    const [slot, mods] = [`accent${shade.accent}`, shadeMods(shade, a)];
    if (mods === "") return fill(slot);
    return themed
      ? `<${a}solidFill><${a}schemeClr val="${slot}">${mods}</${a}schemeClr></${a}solidFill>`
      : `<${a}solidFill><${a}srgbClr val="${shaded(OFFICE[slot] ?? "000000", shade)}"/></${a}solidFill>`;
  };
  return {
    fill,
    grey,
    series,
    text: dark === undefined ? grey : () => fill(dark.ink),
    rule: dark === undefined ? grey(RULE) : `<${a}solidFill>${ruleColour(dark.ink, a)}</${a}solidFill>`,
    light: dark === undefined,
    face: facesXml(themed, a, faces),
  };
}
