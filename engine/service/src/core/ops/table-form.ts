// A new table that is a form: its rows are labels with blanks or form fields beside them to fill in. Its first row names no column, so
// it is no header row, and neither is a first row of empty cells; its label columns are as wide as their longest label,
// and the blanks share the rest.
import { lineWidth } from "./column-needs.ts";
import type { FitLook } from "./table-fit.ts";

/** Why a new table's first row is no header row: its rows are labels with blanks beside them, or it holds no words. */
export type NoHead = "blanks" | "empty";

/** A cell to fill in: with no words, or with a form field among them, as "☐ Yes ☐ No" (contracts marks/form-new.ts). */
const blank = (text: string | undefined): boolean =>
  (text ?? "").trim() === "" || /⟦(?:control|check box|field FORM)/u.test(text ?? "");

/**
 * The columns of blanks beside a form's labels: each but the first that is blank in every row, its first row's too,
 * which a header row would name; the second of two whose first row leaves it blank, though a later row fills it.
 */
function blankColumns(rows: readonly (readonly string[])[]): number[] {
  const [first = []] = rows;
  const own = first.flatMap((_, k) => (k > 0 && rows.every((r) => blank(r[k])) ? [k] : []));
  return first.length === 2 && blank(first[1]) ? [1] : own;
}

export function noHead(rows: readonly (readonly string[])[]): NoHead | null {
  if ((rows[0] ?? []).every((c) => c.trim() === "")) return "empty";
  return blankColumns(rows).length > 0 ? "blanks" : null;
}

/** The most of the width a form's labels take together: a longer one wraps, and the answers keep the rest. */
const LABELS = 0.5;
/** A little room, in twentieths of a point, so that a label that just fits stays on one line. */
const SPARE = 60;

/**
 * A form's column widths, summing to `total` twentieths of a point: each label column as wide as its longest label in
 * the cells' face with `sides`, its cell's side margins, and the blanks sharing the rest; null where `rows` is no form.
 */
export function formWidths(
  rows: readonly (readonly string[])[],
  fit: Pick<FitLook, "faces" | "points">,
  sides: number,
  total: number,
): number[] | null {
  if (noHead(rows) !== "blanks") return null;
  const blanks = new Set(blankColumns(rows));
  const face = { ...(fit.faces.latin === undefined ? {} : { font: fit.faces.latin }), sz: String(fit.points * 2) };
  const labels = (rows[0] ?? []).map((_, k) =>
    blanks.has(k)
      ? 0
      : sides + SPARE + Math.max(...rows.map((r) => lineWidth((r[k] ?? "").trim(), face))),
  );
  const sum = labels.reduce((a, b) => a + b, 0);
  const fits = Math.min(1, (total * LABELS) / sum);
  const rest = (total - sum * fits) / blanks.size;
  return labels.map((x, k) => (blanks.has(k) ? rest : x * fits));
}
