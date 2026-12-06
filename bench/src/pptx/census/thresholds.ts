// The same values as the core's pieces/thresholds.ts, applied by the census's own code: a change to one is a change
// to both.

/** Slides that must vote before a habit counts. */
export const K1 = 3;
/** Share of the voting slides that must agree. */
export const K2 = 0.6;
/** Boxes count as one place habit when every edge is within this, EMU: 0.02 in. */
export const K3 = 18_288;
/** A placeholder departs from its place class when an edge is off by more than this, EMU: 0.05 in. */
export const K4 = 45_720;
/** Slides with equal shapes that make a shape class. */
export const K5 = 2;
/** Decks of this many slides or fewer have declared classes only. */
export const K6 = 2;
