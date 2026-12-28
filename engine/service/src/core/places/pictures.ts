// A number in the pattern of a merge field, and as the document's language writes it where a place has no pattern.
import { numberShown } from "../fields/number.ts";

/** The mark between whole and part of a number in this language, "," in German. */
export const pointOf = (lid: string): string => {
  try {
    return new Intl.NumberFormat(lid).formatToParts(1.5).find((p) => p.type === "decimal")?.value ?? ".";
  } catch {
    // A language tag the runtime cannot read (the file's own).
    return ".";
  }
};

/** A number with all its figures and no mark between the thousands: a year is a number too. */
export const plainNumber = (n: number, lid: string): string =>
  n.toLocaleString("en-US", { useGrouping: false, maximumFractionDigits: 15 }).replace(".", pointOf(lid));

/** `n` in the pattern of a merge field's `\#`, as a number field shows it. Word reads ",0" as thousands set apart. */
export const pictured = (n: number, picture: string): string => numberShown(n, picture.replace(/^([^#0]*),(?=0)/u, "$1#,##")) ?? String(n);
