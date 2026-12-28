// A number as Word's own patterns show it (ECMA-376 Part 1 17.16.4.2), and as the document's language writes it where a
// place has no pattern.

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

const CORE = /[#0,][#0.,\s]*[#0]|[#0]/u;
const QUOTED = /'([^']*)'/gu;

/** Which of `.` and `,` a pattern sets before the part of a number. */
function pointIn(core: string, lid: string): string {
  const [dot, comma] = [core.lastIndexOf("."), core.lastIndexOf(",")];
  if (dot >= 0 && comma >= 0) return dot > comma ? "." : ",";
  const [only, other] = dot >= 0 ? [".", ","] : [",", "."];
  // One mark before three figures sets thousands apart, "#,##0", but where the language has it for the part.
  return core.length - core.indexOf(only) - 1 === 3 && pointOf(lid) !== only ? other : only;
}

/** The figures of |n| with so many places, rounded as a person rounds them: 1.005 is 1.01. */
function rounded(n: number, places: number): readonly [whole: string, part: string] {
  const whole = Math.round(Number(`${Math.abs(n)}e${places}`));
  const all = Number.isSafeInteger(whole) ? String(whole).padStart(places + 1, "0") : Math.abs(n).toFixed(places).replace(".", "");
  return [all.slice(0, all.length - places), all.slice(all.length - places)];
}

/** `n` in the pattern of a merge field's `\#` or a number field: "#,##0.00", "€ #.##0,00", "0;(0);none". */
export function pictured(n: number, picture: string, lid: string): string {
  const [plus = "", minus, zero] = picture.split(";");
  const part = n < 0 && minus !== undefined ? minus : n === 0 && zero !== undefined ? zero : plus;
  const core = CORE.exec(part)?.[0];
  if (core === undefined) return part.replaceAll(QUOTED, "$1");
  const point = pointIn(core, lid);
  const between = point === "." ? "," : ".";
  const cut = core.includes(point) ? core.lastIndexOf(point) : core.length;
  const [before, after] = [core.slice(0, cut), core.slice(cut + 1)];
  const [left, right] = rounded(n, after.length);
  const figures = left.replace(/^0+/u, "").padStart((before.match(/0/gu) ?? []).length, "0");
  const whole = before.includes(between) ? figures.replace(/\B(?=(?:\d{3})+$)/gu, between) : figures;
  const rest = right.replace(/0+$/u, "").padEnd(after.replace(/#+$/u, "").length, "0");
  const shown = `${whole}${rest === "" ? "" : `${point}${rest}`}` || "0";
  const sign = n < 0 && minus === undefined && /[1-9]/u.test(shown) ? "-" : "";
  return part.replace(core, () => `${sign}${shown}`).replaceAll(QUOTED, "$1");
}
