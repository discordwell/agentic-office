// Pictures of a workbook that are out of their own shape since a change: one that hangs between two cells goes with
// them, so that a logo over a column that a script made wide enough for its longest entry is drawn as wide, and another
// image put in the place of one has that one's frame. openpyxl keeps such a picture between its two cells.
import type { OpenDocument } from "@agentic-office/contracts";
import { formatA1 } from "@agentic-office/types";
import { partBytes } from "../../core/index.ts";
import { pixelSize } from "../../core/pml/image-size.ts";
import { columnPoints, NARROW_DIGIT_PX } from "../../core/printing/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { anchorsOf } from "./book-drawn.ts";
import type { BookRead } from "./book-things.ts";
import type { Sheets } from "./book-shifted.ts";
import { mediaSign, partAt } from "./media.ts";
import { cut, type Finding } from "./things.ts";

/** A point in the drawing's units, and the height in points of a row that states none. */
const [POINT, ROW] = [12700, 15];
/** How far out of shape a picture has to be, and to have come since, to be seen. */
const SEEN = 1.15;
/** A picture of fewer pixels one way is a rule or a dot, drawn to any size. */
const LINE = 24;

interface Drawn {
  readonly same: string;
  readonly alt: string;
  readonly at: string;
  /** Its frame in points, and how many times too wide that is for its height by its own shape. */
  readonly width: number;
  readonly height: number;
  readonly pulled: number;
}

const inside = (xml: string, name: string): string => new RegExp(`<(?:\\w+:)?${name}>([\\s\\S]*?)</(?:\\w+:)?${name}>`, "u").exec(xml)?.[1] ?? "";
const valueOf = (xml: string, name: string): number => Number(inside(xml, name) || 0);

/** How far from the sheet's corner a place of an anchor is, in points. */
function reach(s: SheetModel, corner: string): { readonly x: number; readonly y: number } {
  const [col, row] = [valueOf(corner, "col"), valueOf(corner, "row")];
  const high = (r: number): number => { const line = s.rows.get(r); return line?.hidden === true ? 0 : (line?.size ?? s.defaultHeight ?? ROW); };
  const sum = (n: number, of: (k: number) => number): number => Array.from({ length: n }, (_, k) => of(k + 1)).reduce((a, b) => a + b, 0);
  return {
    x: sum(col, (c) => (s.cols.get(c)?.hidden === true ? 0 : columnPoints(s, c, NARROW_DIGIT_PX))) + valueOf(corner, "colOff") / POINT,
    y: sum(row, high) + valueOf(corner, "rowOff") / POINT,
  };
}

/** The pictures of each sheet that one image fills whole and nothing turns. */
function drawnIn(doc: OpenDocument, model: WorkbookModel): ReadonlyMap<SheetModel, readonly Drawn[]> {
  const all = anchorsOf(doc, model).flatMap(({ sheet, part, xml }): { sheet: SheetModel; p: Drawn }[] => {
    const pics = xml.match(/<(?:\w+:)?pic[\s>]/gu) ?? [];
    if (pics.length !== 1 || /<(?:\w+:)?(?:grpSp|srcRect\s[^>]*[lrtb]=)|\brot="/u.test(xml)) return [];
    const media = partAt(doc, part, /\s\w+:embed="([^"]*)"/u.exec(xml)?.[1] ?? null);
    const bytes = media === null ? undefined : partBytes(doc, media);
    const own = bytes?.ok === true ? pixelSize(bytes.bytes) : null;
    if (own === null || own.w < LINE || own.h < LINE) return [];
    const [from, to] = [inside(xml, "from"), inside(xml, "to")];
    const ext = /<(?:\w+:)?ext\s[^>]*?\bcx="(\d+)"[^>]*?\bcy="(\d+)"/u.exec(xml);
    if (from === "" || (to === "" && ext === null)) return [];
    const [a, b] = [reach(sheet, from), to === "" ? null : reach(sheet, to)];
    const [width, height] = b === null ? [Number(ext?.[1]) / POINT, Number(ext?.[2]) / POINT] : [b.x - a.x, b.y - a.y];
    if (!(width > 0 && height > 0)) return [];
    const [col, row] = [valueOf(from, "col") + 1, valueOf(from, "row") + 1];
    const alt = /<(?:\w+:)?cNvPr\s[^>]*?\bdescr="([^"]*)"/u.exec(xml)?.[1] ?? "";
    return [{ sheet, p: { same: mediaSign(doc, media), alt, at: formatA1({ top: row, bottom: row, left: col, right: col }, null), width, height, pulled: width / height / (own.w / own.h) } }];
  });
  return new Map([...Map.groupBy(all, (x) => x.sheet)].map(([s, xs]) => [s, xs.map((x) => x.p)]));
}

const isOut = (pulled: number): boolean => pulled > SEEN || pulled < 1 / SEEN;
const times = (n: number): string => (Math.abs(n - 2) < 0.05 ? "twice" : `${n.toFixed(1)} times`);

export function stretchedPictures(x: Sheets, was: BookRead, now: BookRead): Finding[] {
  const has = drawnIn(now.doc, now.model);
  if (has.size === 0) return [];
  const had = drawnIn(was.doc, was.model);
  return [...x.now].flatMap(([s, to]) => (has.get(to) ?? []).flatMap((p): Finding[] => {
    const olds = had.get(s) ?? [];
    const old = olds.find((o) => o.same === p.same && o.at === p.at) ?? olds.find((o) => o.same === p.same) ?? olds.find((o) => o.at === p.at);
    if (old === undefined || !isOut(p.pulled) || !isOut(p.pulled / old.pulled) || (old.pulled > 1 ? p.pulled > 1 && p.pulled < old.pulled : p.pulled < 1 && p.pulled > old.pulled)) return [];
    const isSame = old.same === p.same;
    // The same picture gets the size it had, another one the height of the frame.
    const [width, height] = isSame ? [old.width, old.height] : p.pulled > 1 ? [p.width / p.pulled, p.height] : [p.width, p.height * p.pulled];
    const why = !isSame ? "another image was put in the frame of one that had another shape" : p.width === old.width ? "it hangs between two cells, and rows between them have another height now" : "it hangs between two cells, and columns between them have another width now";
    const ext = [width, height].map((v) => String(Math.round(v * POINT))).join(", ");
    return [{
      key: `stretched picture ${s.name} ${p.at}`,
      at: `sheet "${to.name}", the picture ${p.alt === "" ? "" : `"${cut(p.alt, 40)}" `}on ${p.at}`,
      seen: `it is drawn ${times(p.pulled > 1 ? p.pulled : 1 / p.pulled)} as ${p.pulled > 1 ? "wide" : "high"} as its own shape: ${why}`,
      fix: `${isSame ? "Give it the size it had, and hang it" : "Give it its own shape, and hang it"} on its first cell alone (openpyxl: image.anchor = OneCellAnchor(_from=image.anchor._from, ext=XDRPositiveSize2D(${ext})))`,
      rank: 2,
    }];
  }));
}
