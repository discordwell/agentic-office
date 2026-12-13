// The icons a sticky note of ours is drawn as, in its ICON-point box, filled in its colour (marked.ts markColour).
import { latin1Bytes } from "../objects/syntax.ts";
import { ICON } from "./place.ts";

export const YELLOW: readonly number[] = [1, 0.82, 0.2];

const at_ = (k: number): string => (ICON * k).toFixed(2);
const square = (fill: readonly number[]): string =>
  `q ${fill.join(" ")} rg 0.3 0.25 0.05 RG 1 w 0.5 0.5 ${ICON - 1} ${ICON - 1} re B`;
/** A speech note: a square in `fill` with three lines of "text". */
export const iconAp = (fill: readonly number[]): Uint8Array =>
  latin1Bytes(
    `${square(fill)} 0.8 w ` +
      `${at_(0.22)} ${at_(0.72)} m ${at_(0.78)} ${at_(0.72)} l ${at_(0.22)} ${at_(0.53)} m ${at_(0.78)} ${at_(0.53)} l ` +
      `${at_(0.22)} ${at_(0.33)} m ${at_(0.61)} ${at_(0.33)} l S Q`,
  );
/** An insert note (/Name /Insert): a caret, as a proofreader marks where words go in or came out. */
export const insertAp = (fill: readonly number[]): Uint8Array =>
  latin1Bytes(
    `${square(fill)} 1.6 w 1 J 1 j ${at_(0.22)} ${at_(0.3)} m ${at_(0.5)} ${at_(0.76)} l ${at_(0.78)} ${at_(0.3)} l S Q`,
  );
