// Whether a font is bold, by its PDF name. The weight a PDF reader gives is only reckoned from how thick the font's
// stems are said to be, and many a font's stems are said wrong: TeX's regular Roman comes out heavier than its bold. So
// it counts for a font alone whose name says nothing of its style.

const BOLD = /bold|black|heavy|demi|medi(?:$|ital)/iu;
/** A style that is not bold, where the name says none that is. */
const PLAIN = /regu|roman|book|light|thin|medium|normal|ital|oblique/iu;
/** TeX's own fonts, Computer Modern and its kin: their style in capitals before their size, as "SFBX1200". */
const TEX = /^(?:CM|SF|EC|TC)[A-Z]{1,5}\d+$/u;
const TEX_BOLD = /^(?:CMB|CMSSBX|CMMIB|(?:SF|EC|TC)(?:BX|BL|BI|RB|XC|OC|SX|SO))/u;

/** Whether letters in a font of this name, of the weight reckoned for it, are bold. */
export function isBold(font: string, weight: number): boolean {
  // The name without the letters a subset of the font is marked with.
  const name = font.replace(/^[A-Z]{6}\+/u, "");
  if (TEX.test(name)) return TEX_BOLD.test(name);
  return BOLD.test(name) || (weight >= 600 && !PLAIN.test(name));
}
