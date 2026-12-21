// Whether a font of a PDF has the widths of a face, read from the widths the file gives its letters and digits. A
// clone's name does not tell: Caladea 1.002 has Cambria's widths, and the Caladea 1.001 that Debian and Ubuntu install
// is narrower, its digits by up to a third.
import type { DrawFont } from "../pdf/fill/fonts.ts";
import { packFace } from "./fonts.ts";

const JUDGED = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789";
/** The share of their widths the font's characters may differ by together: a clone misses a character or two. */
const NEAR = 0.005;
/** A face whose widths another's row of the table gives: Arial was drawn to Helvetica's. */
const AS: ReadonlyMap<string, string> = new Map([["helvetica", "Arial"]]);

/** Whether every line set in the face ends where it would in the font; false for a face the table does not measure. */
export function hasWidthsOf(font: DrawFont, face: string): boolean {
  const style = [/bold/iu, /italic|oblique/iu].map((re) => re.test(font.baseFont)) as [boolean, boolean];
  const own = packFace(AS.get(face.trim().toLowerCase()) ?? face, ...style)?.metrics;
  if (own === undefined) return false;
  let all = 0;
  let off = 0;
  for (const ch of JUDGED) {
    const [code] = font.encode(ch).codes;
    const advance = own.advance(ch.codePointAt(0) ?? 0);
    if (code === undefined || advance === null) continue;
    const width = (1000 * advance) / own.unitsPerEm;
    all += width;
    off += Math.abs(font.width(code) - width);
  }
  return all > 0 && off <= NEAR * all;
}
