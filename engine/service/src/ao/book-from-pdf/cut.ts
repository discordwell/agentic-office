// Whether the end of a cell's line cuts a figure or a date in two, which its cell was too narrow for.
import { dayOf } from "./day.ts";
import { figureOf } from "./figure.ts";

/** Whether a cell's words are a number or a date. */
export const isFigure = (s: string): boolean => figureOf(s) !== null || dayOf(s) !== null;

/** Whether two lines are one figure or date its cell was too narrow for: "104." over "6". */
export const cutInTwo = (a: string, b: string): boolean =>
  /[\d/.,-]$/u.test(a) && /^[\d)]/u.test(b) && !isFigure(a) && (/\D$/u.test(a) || !isFigure(`${a} ${b}`)) && isFigure(`${a}${b}`);
