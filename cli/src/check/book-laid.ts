// A sheet's pages as three programs lay them, whose columns print a digit 8 pixels wide in Excel for Mac, 7.4 in
// LibreOffice and 7 in Excel for Windows: a check says of the pages what is so in the first two at least, and where the
// third just fits what they part. Its charts and pictures are laid over the cells they cover.
import type { BookRead } from "@agentic-office/service/ao/check";
import { atWidths } from "@agentic-office/service/ao/xlsx";
import { frameArea, printArea, printEstimate, type PrintEstimate } from "@agentic-office/service/core/printing";
import { DEFAULT_WIDTH, pictureFrames, type ChartModel, type SheetModel, type WorkbookModel } from "@agentic-office/service/core/sml";
import { standInOf } from "@agentic-office/service/core/regions";
import type { Area, PartName, XfIndex } from "@agentic-office/types";

/** The pixels of a digit: as the estimate counts it, Excel for Mac's; LibreOffice's, by its own pages; Excel for Windows'. */
const DIGIT = { mac: 8, office: 7.4, windows: 7 };

/** The pixels of a column with no width of its own, in LibreOffice and in Excel for Windows alike. */
const OWN_NONE = 64;

/** Pictures are numbered from here among a sheet's frames, past any chart's number. */
const PICTURES = 1000;
export const isPicture = (n: number): boolean => n >= PICTURES;

const NO_CHART: Omit<ChartModel, "n" | "at"> = {
  ...{ drawing: "" as PartName, rid: "", part: "" as PartName, plots: [], kind: null, why: null, title: null, series: [], looks: [], axes: null, places: null },
  ...{ secondTitle: null, gridlines: null, ends: null, secondEnds: null, legend: null, tickLabels: null, numberFormat: null, stack: null, firstAt: null, labelled: false, alt: null },
};

export interface Laid {
  readonly model: WorkbookModel;
  /** The sheet with its charts and pictures over the cells they cover, by Excel for Mac's columns. */
  readonly sheet: SheetModel;
  readonly mac: PrintEstimate;
  readonly office: PrintEstimate;
  readonly windows: PrintEstimate;
}

export function laid({ doc, model }: BookRead, sheet: SheetModel): Laid {
  const pictures = sheet.part === null ? [] : pictureFrames(doc, sheet.part);
  const frames: readonly ChartModel[] = [...sheet.charts, ...pictures.map((p, k) => ({ ...NO_CHART, ...p, n: PICTURES + k }))];
  const area = printArea(sheet);
  const last = Math.max(sheet.used?.right ?? 1, ...frames.map((f) => (f.at?.left ?? 0) + 30));
  const pixels = (size: number, digit: number): number => (size === DEFAULT_WIDTH ? OWN_NONE : size * digit);
  const as = (digit: number): SheetModel => {
    const sizes = Array.from({ length: last }, (_, k) => [k + 1, pixels(sheet.cols.get(k + 1)?.size ?? sheet.defaultWidth, digit) / DIGIT.mac] as const);
    // A text runs on over columns past the last that holds anything, which have the sheet's own width.
    const to = digit === DIGIT.mac ? sheet : { ...atWidths(sheet, new Map(sizes)), defaultWidth: pixels(sheet.defaultWidth, digit) / DIGIT.mac };
    // What a print area leaves out does not print.
    const printed = (at: Area | null): boolean => area === null || (at !== null && at.left >= area.left && at.right <= area.right && at.top >= area.top && at.bottom <= area.bottom);
    return { ...to, charts: frames.map((f) => ({ ...f, at: frameArea(to, f) })).filter((f) => printed(f.at)) };
  };
  const [mac, office, windows] = [as(DIGIT.mac), as(DIGIT.office), as(DIGIT.windows)];
  return { model, sheet: mac, mac: printEstimate(model, mac), office: printEstimate(model, office), windows: printEstimate(model, windows) };
}

export const both = (l: Laid, is: (e: PrintEstimate) => boolean): boolean => is(l.mac) && is(l.office);

/** Whether ao measures the workbook's own face, whose digits every column's width counts, and not another in its place. */
export const facesKnown = (model: WorkbookModel): boolean => standInOf(model, 0 as XfIndex) === null;

/** Its pages across, "2", or "several" where programs differ or nobody knows how wide its columns are. */
export const across = (l: Pick<Laid, "model" | "mac" | "office">): string =>
  l.office.across.length === l.mac.across.length && facesKnown(l.model) ? String(l.mac.across.length) : "several";
