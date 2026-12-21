// Money as a person types it, £12.50, -£12.50, (£12.50), 12,50 €, CHF 40 or 250 kr, read as its number and the number
// format that shows it so: the sign on the side it was typed, a space where one was typed, the decimals typed. The
// sign is quoted text in the format, as Excel stores the sign of the country it runs in; a dollar sign before the
// number takes ECMA-376's built-in formats 5 and 7. What reads two ways, €1.200 as 1200 or as 1.2, is no money here.
import { formatCode } from "../../core/sml/index.ts";

export interface Money {
  readonly number: number;
  readonly format: string;
}

/** The spaces people group digits with: a plain, a no-break and a narrow no-break one. */
const SPACE = "[ \\u00a0\\u202f]";

/** Three-letter codes read as money beside a space; codes that are words or names of other things are left out. */
const CODES =
  "USD|EUR|GBP|CHF|JPY|CNY|INR|AUD|CAD|NZD|SEK|NOK|DKK|PLN|CZK|HUF|SGD|HKD|ZAR|BRL|MXN|AED|SAR|ILS|KRW|THB";
/** Signs beside the digits: Unicode's own but ¢, whose number is of hundredths, dollars with their country, short names. */
const SIGNS = "(?:US|AU|CA|NZ|HK|MX|[ACSR])?\\$|(?!¢)\\p{Sc}|kr\\.?|zł|Kč|Rs\\.?";

const BEFORE = new RegExp(`^(?:(${SIGNS})(${SPACE}*)|(${CODES})(${SPACE}+))(-?)([\\d.].*)$`, "u");
const AFTER = new RegExp(`^([\\d.].*?)(?:(${SPACE}*)(${SIGNS})|(${SPACE}+)(${CODES}))$`, "u");

/** Signs whose amounts are always written with a decimal point when the sign stands first. */
const POINT = /^(?:(?:US|AU|CA|NZ|HK|MX|[ACS])?\$|£|¥|₹|₩|₦|₱|₪|฿|Rs\.?|GBP|USD|JPY|CNY|INR|AUD|CAD|NZD|SGD|HKD|KRW|THB)$/u;
/** Signs whose thousands are also grouped in twos, 1,20,000. */
const LAKHS = /^(?:₹|Rs\.?|INR)$/u;

const WHOLE = "\\d{1,3}(?:,\\d{3})+|\\d+";
const ENGLISH = new RegExp(`^(${WHOLE})?(?:\\.(\\d+))?$`, "u");
const LAKH = /^(\d{1,2}(?:,\d{2})*,\d{3})(?:\.(\d+))?$/u;
const SPACED = new RegExp(`^(\\d{1,3}(?:${SPACE}\\d{3})+)(?:[.,](\\d+))?$`, "u");
const SWISS = /^(\d{1,3}(?:['’]\d{3})+)(?:\.(\d+))?$/u;
const COMMA = /^(\d{1,3}(?:\.\d{3})+|\d+),(\d{1,2}|\d{4,})$/u;
/** 1.200 where a decimal comma is as likely as a point: 1200 to one reader, 1.2 to the next. */
const TWO_WAYS = /^[1-9]\d{0,2}\.\d{3}$/u;

/** The whole digits and the decimals of a typed amount, `comma` where its currency may write a decimal comma. */
function digitsOf(t: string, sign: string, comma: boolean): readonly [string, string] | null {
  if (comma && TWO_WAYS.test(t)) return null;
  const forms = [
    ENGLISH,
    SPACED,
    ...(comma ? [COMMA] : []),
    ...(LAKHS.test(sign) ? [LAKH] : []),
    ...(sign === "CHF" ? [SWISS] : []),
  ];
  for (const form of forms) {
    const m = form.exec(t);
    if (m !== null) return [(m[1] ?? "").replace(/\D/gu, ""), m[2] ?? ""];
  }
  return null;
}

/** The typed sign, the space beside it and the side it stands on. */
interface Sign {
  readonly text: string;
  readonly space: boolean;
  readonly first: boolean;
}

function formatOf(sign: Sign, decimals: number, bracket: boolean): string {
  const places = decimals === 0 ? "" : `.${"0".repeat(Math.max(2, decimals))}`;
  if (sign.text === "$" && sign.first && !sign.space && decimals <= 2)
    return formatCode(decimals === 0 ? 5 : 7, new Map());
  const space = sign.space ? "\\ " : "";
  const number = `#,##0${places}`;
  const form = sign.first ? `"${sign.text}"${space}${number}` : `${number}${space}"${sign.text}"`;
  return bracket ? `${form}_);\\(${form}\\)` : form;
}

/** The sign, the amount and whether a minus stands between them; null for text with no currency on just one side. */
function parts(t: string): { readonly sign: Sign; readonly amount: string; readonly minus: boolean } | null {
  const b = BEFORE.exec(t);
  if (b !== null) {
    const sign = { text: b[1] ?? b[3] ?? "", space: (b[2] ?? b[4] ?? "") !== "", first: true };
    return { sign, amount: b[6] ?? "", minus: b[5] === "-" };
  }
  const a = AFTER.exec(t);
  if (a === null) return null;
  const sign = { text: a[3] ?? a[5] ?? "", space: (a[2] ?? a[4] ?? "") !== "", first: false };
  return { sign, amount: a[1] ?? "", minus: false };
}

/** What typed money stores and the format it shows in, or null for text that is not plainly an amount with its currency. */
export function moneyOf(text: string): Money | null {
  const inner = /^\((.*)\)$/u.exec(text)?.[1];
  const [, before = "", rest = ""] = /^([-+]?)\s*(.*)$/u.exec(inner ?? text) ?? [];
  const p = parts(rest);
  if (p === null || [inner !== undefined, before !== "", p.minus].filter(Boolean).length > 1) return null;
  const digits = digitsOf(p.amount, p.sign.text, !p.sign.first || !POINT.test(p.sign.text));
  if (digits === null || digits.join("") === "" || /^0\d/u.test(digits[0])) return null;
  const n = Number(`${digits[0] || "0"}.${digits[1] || "0"}`);
  const negative = inner !== undefined || before === "-" || p.minus;
  return {
    number: negative ? -n : n,
    format: formatOf(p.sign, digits[1].length, inner !== undefined),
  };
}

const trimmed = (decimals: string): string => {
  const d = decimals.replace(/0+$/u, "").padEnd(2, "0");
  return d.length === 3 ? `${d}0` : d;
};

/**
 * How to write the amount in text that has a currency and is stored as text though it holds a number: "£12.50" for
 * £12,50, "€1,200 or €1.20" for €1.200. Null for text that is money, or that holds more than an amount.
 */
export function moneyMeant(text: string): string | null {
  const m = /^(\D*)(\d+)([.,])(\d{2,3})(\D*)$/u.exec(text);
  if (m === null || moneyOf(text) !== null) return null;
  const [, head = "", whole = "", mark = "", decimals = "", tail = ""] = m;
  const as = (amount: string): string => `${head}${amount}${tail}`;
  if (moneyOf(as("1")) === null) return null;
  const point = as(`${whole}.${trimmed(decimals)}`);
  return mark === "," || decimals.length === 2 ? point : `${as(`${whole},${decimals}`)} or ${point}`;
}
