// What a page draws or links with some words of a line and no more: a line under or through them, a marker's colour
// behind them, a link over them. It is as long as the words it goes with.
import type { Rect } from "@agentic-office/types";
import { displaySize, type PageModel } from "../read/index.ts";
import { along, type Along, type PageObject } from "./side.ts";

export interface Attached {
  readonly kind: "line" | "colour" | "link";
  readonly from: number;
  readonly to: number;
}

/** How far past the letters what goes with them may reach, in ems: a colour or a link more than a line. */
const PAST = { line: 0.15, colour: 0.4, link: 0.4 } as const;

/** The boxes among `drawn` and `links` that go with some letters of the line at `line`, whose size is `em`. */
export function attachedTo(
  page: PageModel,
  dir: 0 | 90 | 180 | 270,
  line: Along,
  em: number,
  drawn: readonly PageObject[],
  links: readonly Rect[],
): Attached[] {
  const paper = displaySize(page);
  const of = (r: Rect, kind: Attached["kind"]): Attached[] => {
    const a = along(r, dir, paper);
    const with_ = a.from >= line.from - PAST[kind] * em && a.to <= line.to + PAST[kind] * em && a.to - a.from > 0.2 * em;
    const on = a.bottom > line.top && a.top < line.bottom + 0.3 * em && a.bottom < line.bottom + 0.8 * em;
    return with_ && on ? [{ kind, from: a.from, to: a.to }] : [];
  };
  return [
    ...drawn.flatMap((o) => {
      if (o.kind !== "path") return [];
      const a = along(o.rect, dir, paper);
      return of(o.rect, a.bottom - a.top < 0.25 * em ? "line" : "colour");
    }),
    ...links.flatMap((r) => of(r, "link")),
  ];
}
