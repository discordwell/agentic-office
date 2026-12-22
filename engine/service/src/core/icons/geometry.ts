// A Lucide icon as DrawingML custom geometry: one unfilled path in a path space of 2400 by 2400 (Lucide's 24 grid
// times 100) of absolute moves, lines, cubics and closes, which the shape strokes with its own line. Drawn this way
// it shows alike in PowerPoint and LibreOffice.
import { iconIndex } from "./data.ts";
import { parsePathData, type Segment } from "./path-data.ts";

/** The icon's path space, Lucide's 24 grid times 100. */
export const ICON_SPACE = 2400;
const SCALE = ICON_SPACE / 24;

function segmentXml(a: string, s: Segment): string {
  const pt = (x: number, y: number): string =>
    `<${a}pt x="${Math.round(x * SCALE)}" y="${Math.round(y * SCALE)}"/>`;
  switch (s[0]) {
    case "M":
      return `<${a}moveTo>${pt(s[1], s[2])}</${a}moveTo>`;
    case "L":
      return `<${a}lnTo>${pt(s[1], s[2])}</${a}lnTo>`;
    case "C":
      return `<${a}cubicBezTo>${pt(s[1], s[2])}${pt(s[3], s[4])}${pt(s[5], s[6])}</${a}cubicBezTo>`;
    case "Z":
      return `<${a}close/>`;
  }
}

/** The geometry of a Lucide icon as <a:custGeom>, with the DrawingML prefix given with its colon ("a:"). */
export function iconGeometry(a: string, name: string): string | null {
  const row = iconIndex().byName.get(name);
  if (row === undefined) return null;
  const path = row.paths
    .flatMap((d) => parsePathData(d))
    .map((s) => segmentXml(a, s))
    .join("");
  return (
    `<${a}custGeom><${a}avLst/><${a}gdLst/><${a}ahLst/><${a}cxnLst/><${a}rect l="0" t="0" r="r" b="b"/>` +
    `<${a}pathLst><${a}path w="${ICON_SPACE}" h="${ICON_SPACE}" fill="none">${path}</${a}path></${a}pathLst></${a}custGeom>`
  );
}

/** The icon's outline on Lucide's 24 grid as one SVG path of absolute moves, which a stroke draws. */
export function iconPath(name: string): string | null {
  const row = iconIndex().byName.get(name);
  return row === undefined ? null : row.paths.flatMap((d) => parsePathData(d)).map((s) => s.join(" ")).join(" ");
}

/** The line width of an icon drawn `size` EMU wide: its stroke as Lucide draws it. */
export function iconStroke(size: number): number {
  // Lucide strokes 2 on its 24 grid.
  return Math.round((size * 2) / 24);
}
