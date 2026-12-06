// The layout's tuned numbers.
//   - A single line is 1.2 times the size for every pack face, whatever its Windows ascent and descent: the medians
//     of the six families' baseline pitches are 1.2000 to 1.2003 em, and (winAscent + winDescent) is off by -1.7%
//     (Carlito) to +8.4% (Liberation Serif).
//   - A percentage of space before or after a paragraph is that share of its first run's size, not of its line.

/** A single-spaced line's height over the size. */
export const SINGLE_LINE_EM = 1.2;
