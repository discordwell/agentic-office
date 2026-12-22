// The adjusts a connector keeps when an end of it moves: a turn PowerPoint set is set again for the new ends, and one a
// person dragged stays where they put it, at its share of the way between the ends, or as far past an end as it was.
// Another number of runs, or a first run the other way across, is a new elbow, and none is kept.
import type { Route } from "./route.ts";

export interface Drawn {
  readonly preset: string | null;
  readonly rot: number;
  readonly cx: number;
  readonly cy: number;
  readonly adjusts: Readonly<Record<string, number>>;
}

/** Two adjusts this near, in 100,000ths, are one: a drawing's rounding. */
const SAME = 300;
const ALL = 100_000;

function keptOne(was: number, set: number, now: number, sideWas: number, side: number): number {
  if (Math.abs(was - set) <= SAME || side === 0) return now;
  const between = (v: number): boolean => v >= 0 && v <= ALL;
  if (between(was) && between(now)) return was;
  if (was < 0 && now < 0) return Math.round((was * sideWas) / side);
  if (was > ALL && now > ALL) return ALL + Math.round(((was - ALL) * sideWas) / side);
  return now;
}

/** `now`'s adjusts, `drawn` the connector as the file has it and `then` the route between its ends as they were. */
export function keptAdjusts(drawn: Drawn, then: Route, now: Route): readonly number[] {
  const alike = drawn.preset === then.preset && then.preset === now.preset;
  if (!alike || drawn.rot % 180 !== then.rot % 180 || then.rot % 180 !== now.rot % 180) return now.adjusts;
  return now.adjusts.map((v, i) => {
    const [had, has] = i % 2 === 0 ? [drawn.cx, now.cx] : [drawn.cy, now.cy];
    return keptOne(drawn.adjusts[`adj${i + 1}`] ?? 50_000, then.adjusts[i] ?? 50_000, v, had, has);
  });
}
