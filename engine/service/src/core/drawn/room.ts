// Whether words have room in a box of a fixed height: cut off there, or whole by less than Word may need. Its lines
// break and stand a little apart from the drawing's, so words fit by a hair where a line broken one letter sooner
// makes a line more than the box holds, and upright ones where a letter more has no place along the box.
import type { AnchorId } from "@agentic-office/types";
import { ENDLESS_PT, leastLength } from "../fit/index.ts";
import type { StyleSheet } from "../styles/index.ts";
import type { WBlock } from "../wml/index.ts";
import { blocksLaid, blocksNeed, lettersOf, type Needs } from "./measure.ts";

export interface Drawn {
  readonly anchor: AnchorId;
  /** Which of its block's boxes it is in, "cell 2", "box 1", "frame", so a fault the base had there is known. */
  readonly place: string;
  readonly text: string;
  /** The words it holds, so a save that rewrites them and leaves the fault is said to have left it. */
  readonly words?: string;
  /** Whole as measured, by less than Word may need. */
  readonly hair?: true;
  /** Of level words cut off: the points they need, on how many lines, and those they have in how many of a table's rows, 0 for a box or a frame. */
  readonly level?: { readonly pt: number; readonly lines: number; readonly high: number; readonly rows: number };
}

export const pts = (x: number): string => String(Math.round(x * 10) / 10);
export const linesSaid = (n: number): string => `${n} ${n === 1 ? "line" : "lines"}`;
/** Why level words that fit may take a line more. */
export const SOONER = "a line that breaks a letter sooner makes one more";

const MEASURED_BAND = 0.02;
const SUBSTITUTE_BAND = 0.15;
const bandOf = (rough: boolean): number => 1 + (rough ? SUBSTITUTE_BAND : MEASURED_BAND);

/** Words in a box: what they need there, and whether it cuts them off or holds them by a hair. */
export interface Tight {
  readonly k: "cut" | "hair";
  readonly pt: number;
  readonly lines: number;
}

/** Words with the box they stand in, in points, and the style of the table it is a cell of. */
export interface Held {
  readonly sheet: StyleSheet;
  readonly blocks: readonly WBlock[];
  readonly width: number;
  readonly height: number;
  readonly table?: string | null;
}

/** Level words in their box; null where they have room, or a line more to spare. */
export function levelRoom({ sheet, blocks, width, height, table }: Held): Tight | null {
  const need = blocksNeed(sheet, blocks, width, table);
  if (need === null) return null;
  const { pt, lines } = need;
  const past = (n: Needs, band: number): boolean => n.pt > height * band;
  if (past(need, bandOf(need.approximate))) return { k: "cut", pt, lines };
  const sooner = blocksNeed(sheet, blocks, width - lettersOf(blocks).letter, table);
  const more = sooner !== null && sooner.lines > lines && past(sooner, bandOf(false));
  return more || past(need, bandOf(false)) ? { k: "hair", pt, lines } : null;
}

/** Upright words: the least length that holds them along their box, and with a letter's room to spare. */
export interface Upright extends Tight {
  readonly room: number;
  /** Whether what is past the box's end goes onto a line of its own that the box is wide enough to show. */
  readonly shown: boolean;
}

/** Less than this, in points, is no difference. */
const LEAST = 0.05;

/**
 * Upright words along their box, whose lines stand side by side across its width; null where they have a letter's room
 * to spare. A line more is no fault where it breaks between two words and the box is wide enough for it.
 */
export function uprightRoom({ sheet, blocks, width, height, table }: Held): Upright | null {
  const laid = (length: number) => blocksLaid(sheet, blocks, length, table);
  const one = laid(ENDLESS_PT);
  const { word, letter } = lettersOf(blocks);
  if (one === null || letter === 0) return null;
  const across = (length: number): boolean => {
    const l = laid(length);
    return l !== null && (l.lines === one.lines || l.pt <= width * bandOf(false));
  };
  const holds = (length: number): boolean => word <= length && across(length);
  if (holds(height - letter)) return null;
  const most = leastLength(holds, height - letter, ENDLESS_PT);
  const { lines } = one;
  // A letter with no place breaks off at once, so a measured face needs no band.
  const k = most > (one.guessed ? height * bandOf(true) : height + LEAST) ? "cut" : "hair";
  return { k, pt: most, lines, room: most + letter, shown: across(height) };
}
