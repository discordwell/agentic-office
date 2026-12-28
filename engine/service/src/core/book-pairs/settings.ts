// What a sheet's own line and a chart's line say beside their names, setting by setting, held against what they said.
import { parseA1, type Area } from "@agentic-office/types";
import type { ChartModel, SheetModel } from "../sml/index.ts";

/** One setting that is another one; `grew`: it only follows lines that are new or gone. */
export interface SettingDiff {
  readonly key: string;
  readonly was: unknown;
  readonly is: unknown;
  readonly grew?: true;
}

export const isSame = (a: unknown, b: unknown): boolean => a === b || JSON.stringify(a ?? null) === JSON.stringify(b ?? null);

/** The settings that another program writes as it found them; margins, scales and page texts each has its own way with. */
const HELD: ReadonlySet<string> = new Set(["visible", "frozen", "landscape", "titleRows", "titleCols", "area"]);

/** How a sheet shows and prints. */
export function settingsOf(s: SheetModel): ReadonlyMap<string, unknown> {
  const { titleRows, titleCols, fitWidth, landscape, page } = s.print;
  const frozen = s.frozen === null || s.frozen.rows + s.frozen.cols === 0 ? null : s.frozen;
  return new Map<string, unknown>([["visible", s.state === "visible"], ["frozen", frozen], ["titleRows", titleRows], ["titleCols", titleCols], ["fitWidth", fitWidth], ["landscape", landscape], ...Object.entries(page)]);
}

/** The areas of a print area, "A1:F40, H1:K9"; null for one that a formula gives. */
export function printedAreas(area: unknown): Area[] | null {
  if (typeof area !== "string" || area.startsWith("=")) return null;
  const out = area.split(",").map((a) => parseA1(a.trim()));
  return out.every((p) => p.ok) ? out.flatMap((p) => (p.ok ? [p.range] : [])) : null;
}

/** `areas`: what areas of the older sheet are in the newer; `line` where its last frozen line went. */
export function sheetSettings(old: SheetModel, now: SheetModel, isAnew: boolean, areas: (old: readonly Area[], now: readonly Area[]) => "same" | "grew" | "other", frozen: (s: NonNullable<SheetModel["frozen"]>) => SheetModel["frozen"]): SettingDiff[] {
  const [a, b] = [settingsOf(old), settingsOf(now)];
  const over = (key: string, x: unknown): Area[] | null => {
    if (key === "area") return printedAreas(x);
    const l = x as { readonly first: number; readonly last: number } | null;
    if (l === null) return null;
    return key === "titleRows" ? [{ top: l.first, bottom: l.last, left: 1, right: 16_384 }] : key === "titleCols" ? [{ top: 1, bottom: 1_048_576, left: l.first, right: l.last }] : null;
  };
  return [...b].flatMap(([key, is]): SettingDiff[] => {
    const was = a.get(key);
    if (isAnew && !HELD.has(key)) return [];
    const [x, y] = [over(key, was), over(key, is)];
    if (x !== null && y !== null) {
      const same = areas(x, y);
      return same === "same" ? [] : [{ key, was, is, ...(same === "grew" ? { grew: true as const } : {}) }];
    }
    if (isSame(was, is) || (key === "frozen" && was != null && isSame(frozen(was as NonNullable<SheetModel["frozen"]>), is))) return [];
    return [{ key, was, is }];
  });
}

/** What a chart's line says beside its kind, its title and its series. */
const CHART = ["axes", "secondTitle", "gridlines", "ends", "secondEnds", "legend", "tickLabels", "numberFormat", "stack", "firstAt", "labelled", "alt", "places", "looks"] as const satisfies readonly (keyof ChartModel)[];

/** Whether two charts that draw the same series are drawn the same, on the same cells. `corner`: where a cell went. */
export function isDrawnAlike(a: ChartModel, b: ChartModel, area: (a: Area) => Area | null): boolean {
  if (!CHART.every((k) => isSame(a[k], b[k]))) return false;
  if (a.at === null || b.at === null) return a.at === b.at;
  const led = area(a.at);
  // A frame whose own lines are gone stands where the program put it.
  if (led === null) return true;
  const size = (x: Area): readonly number[] => [x.bottom - x.top, x.right - x.left];
  const near = (x: number | undefined, y: number | undefined): boolean => Math.abs((x ?? 0) - (y ?? 0)) < 1;
  const isSized = a.size === undefined || b.size === undefined ? a.size === b.size : near(a.size.right, b.size.right) && near(a.size.down, b.size.down);
  return led.top === b.at.top && led.left === b.at.left && isSized && (isSame(size(a.at), size(b.at)) || isSame(size(led), size(b.at)));
}
