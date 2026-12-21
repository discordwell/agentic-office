// A bare number as Excel's typing reads it: "1,250", "(1,200)", "12.5%", "-40". Digits after a leading 0 are a code.

const DIGITS = /^(?:\d{1,3}(?:,\d{3})+|\d*)(?:\.\d+)?(?:[eE][-+]?\d+)?$/u;

/** The number typed text reads as, or null. */
export function plainNumber(text: string): number | null {
  if (/^0\d/u.test(text)) return null;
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
