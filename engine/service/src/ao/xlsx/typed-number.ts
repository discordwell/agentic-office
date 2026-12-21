// A bare number as Excel's typing reads it: "1,250", "(1,200)", "12.5%", "-40". Digits a person writes as a code stay
// text, as Excel keeps them: groups set off by spaces, a phone number after its +, a leading 0, and more digits than
// the 15 a number holds.

const DIGITS = /^(?:\d{1,3}(?:,\d{3})+|\d*)(?:\.\d+)?(?:[eE][-+]?\d+)?$/u;

/** 1632 960 005, 01632, +007, 4000123456789010, +441632960001. Excel itself reads the last as a number and drops its +. */
const CODE = /\d\s+\d|^[-+(\s]*0\d|^\+?\d{16,}$|^\+\d{8,}$/u;

/** The number typed text reads as, or null. */
export function plainNumber(text: string): number | null {
  if (CODE.test(text)) return null;
  let t = text.replace(/\s/gu, "");
  let sign = 1;
  if (/^\(.*\)$/u.test(t)) [t, sign] = [t.slice(1, -1), -1];
  const percent = t.endsWith("%");
  if (percent) t = t.slice(0, -1);
  if (t.startsWith("-")) [t, sign] = [t.slice(1), -sign];
  else if (t.startsWith("+")) t = t.slice(1);
  if (!DIGITS.test(t) || !/\d/u.test(t)) return null;
  const n = sign * (percent ? hundredth(t.replaceAll(",", "")) : Number(t.replaceAll(",", "")));
  return Number.isFinite(n) ? n : null;
}

/**
 * The hundredth of a typed number, read from its digits with the point moved two places, as Excel stores a typed
 * percentage: "24.6" is 0.246, where 24.6 / 100 is 0.24600000000000002.
 */
function hundredth(digits: string): number {
  const [mantissa = digits, power = "0"] = digits.split(/[eE]/u);
  return Number(`${mantissa}e${Number(power) - 2}`);
}

const GROUPED = /^(-?[1-9]\d{0,2}(?:\s\d{3})+)(?:[.,](\d+))?$/u;
const DECIMAL_COMMA = /^(-?\d+),(\d{2})$/u;

/** How to write the number that text stored as text may mean: "1,200" for 1 200, "12.50" for 12,50; null for other text. */
export function numberMeant(text: string): string | null {
  const m = GROUPED.exec(text) ?? DECIMAL_COMMA.exec(text);
  return m === null ? null : `${(m[1] ?? "").replace(/\s/gu, ",")}${m[2] === undefined ? "" : `.${m[2]}`}`;
}
