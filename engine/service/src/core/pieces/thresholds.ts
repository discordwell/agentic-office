// The thresholds of the class and departure rules. The deck census of bench/src/pptx/census applies the same values
// with its own code, so a value changed here changes there too.

/** K1: slides that must vote before a habit counts. */
export const HABIT_MIN_SLIDES = 3;
/** K2: share of the voting slides that must agree. */
export const HABIT_SHARE = 0.6;
/** K3: boxes count as one place habit when every edge is within this, in EMU. */
export const PLACE_SAME = 18_288;
/** K4: a placeholder departs from its place class when an edge is off by more than this, in EMU. */
export const PLACE_DEPARTS = 45_720;
/** K5: slides with equal free shapes that make a shape class. */
export const SHAPE_MIN_SLIDES = 2;
/** K6: decks of this many slides or fewer have declared classes only. */
export const SMALL_DECK = 2;
