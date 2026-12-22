// What a colour rule's words in format.md ask for, `light red fill, dark red font when value > 50`, `colour scale` or
// `data bar`, as the rule a save makes: the folder shows a standing rule in the same words. The test's formulas are
// written for the first cell of the line's ranges, as Excel's own box takes them.
import type { NewRule, PlainTest, RuleOperator, RuleTest } from "@agentic-office/types";
import { expressionOf, tokenizeFormula } from "../../core/formula/index.ts";
import { ruleColour, ruleLook } from "./rule-look.ts";
import { typed } from "./text.ts";

/** The forms a line takes, for a refusal to show. */
export const RULE_FORMS =
  '`red when B2<TODAY()`, `green when value = "Paid"`, `yellow when text contains "late"`, `fill RRGGBB when value between 1 and 5`, `duplicate values`, `top 3`, `bottom 10%`, `above average` or `blank` after `when`, or `colour scale` or `data bar` alone';

export type RuleRead = { readonly rule: NewRule } | { readonly why: string };

/** Excel's colour scales and data bar, by the names it gives their colours (lowest value first in a scale). */
const SCALE = { red: "F8696B", yellow: "FFEB84", green: "63BE7B", white: "FFFFFF", blue: "5A8AC6" };
const BAR = { blue: "638EC6", green: "63C384", red: "FF555A", orange: "FFB628", purple: "D6007B" };
const nameOr = (names: Readonly<Record<string, string>>, word: string): string | null =>
  names[word.toLowerCase()] ?? /^#?([0-9a-f]{6})$/iu.exec(word)?.[1]?.toUpperCase() ?? null;

const OPERATORS: readonly (readonly [RegExp, RuleOperator])[] = [
  [/^(?:>=|at least )/iu, "greaterThanOrEqual"],
  [/^(?:<=|at most )/iu, "lessThanOrEqual"],
  [/^(?:<>|!=|(?:is )?not (?!between))/iu, "notEqual"],
  [/^(?:>|(?:is )?(?:more|greater|higher) than |(?:is )?(?:over|above) )/iu, "greaterThan"],
  [/^(?:<|(?:is )?(?:less|lower|fewer) than |(?:is )?(?:under|below) )/iu, "lessThan"],
  [/^(?:=|is |equals |equal to )/iu, "equal"],
];
const TEXTS: readonly (readonly [RegExp, Extract<RuleTest, { test: "text" }>["how"]])[] = [
  [/^(?:notContains(?:Text)?|(?:text )?does not contain) /iu, "not_contains"],
  [/^(?:containsText|(?:text )?contains) /iu, "contains"],
  [/^(?:beginsWith|(?:text )?(?:begins|starts) with) /iu, "begins"],
  [/^(?:endsWith|(?:text )?ends with) /iu, "ends"],
];
const WHOLE: readonly (readonly [RegExp, PlainTest])[] = [
  [/^duplicates?(?: values?)?$/iu, "duplicate"],
  [/^unique(?: values?)?$/iu, "unique"],
  [/^above (?:the )?average$/iu, "above_average"],
  [/^below (?:the )?average$/iu, "below_average"],
  [/^(?:blank|empty)$/iu, "blank"],
  [/^not (?:blank|empty)$/iu, "not_blank"],
  [/^an error$/iu, "error"],
  [/^not an error$/iu, "not_error"],
];

const quoted = (s: string): string => `"${s.replaceAll('"', '""')}"`;

/** What a value is held against, as the rule's formula holds it: a number, a date, a text, a cell or a formula. */
function operand(text: string, names: ReadonlySet<string>): string {
  const s = text.trim().replaceAll(/[“”]/gu, '"');
  if (s.startsWith("=")) return s.slice(1).trim();
  if (/^"(?:[^"]|"")*"$/u.test(s)) return s;
  const v = typed(s);
  const x = v.kind === "value" ? v.value : null;
  if (typeof x === "number") return String(x);
  if (typeof x === "object" && x !== null && "number" in x) return String(x.number);
  if (typeof x === "object" && x !== null && "date" in x) {
    const [y, m, d] = x.date.split("-").map(Number);
    return `DATE(${y},${m},${d})`;
  }
  const t = tokenizeFormula(s);
  const reads = t.ok
    ? t.tokens.list.some(
        (k) =>
          k.kind === "func" ||
          k.kind === "bool" ||
          (k.kind === "ref" && (k.target.kind !== "name" || names.has(k.target.name.toLowerCase()))),
      )
    : false;
  return reads ? s : quoted(s);
}

const textIn = (s: string): string => {
  const t = s.trim().replaceAll(/[“”]/gu, '"');
  return /^"(?:[^"]|"")*"$/u.test(t) ? t.slice(1, -1).replaceAll('""', '"') : t;
};

/** A test on the cell's value, `value > 50`, `> 50`, `value between 1 and 5`; null for words of another form. */
function valueTest(words: string, names: ReadonlySet<string>): RuleTest | null {
  const said = /^(?:the )?(?:cell )?value /iu.exec(words);
  const rest = said === null ? words : words.slice(said[0].length).trim();
  const span = /^(?:is )?(not )?between (.+) and (.+)$/iu.exec(rest);
  if (span !== null)
    return {
      test: "value",
      operator: span[1] === undefined ? "between" : "notBetween",
      formulas: [operand(span[2] ?? "", names), operand(span[3] ?? "", names)],
    };
  // `=B2<TODAY()` is a formula as Excel's box takes one; `= "Paid"` asks for a value.
  if (said === null && /^=/u.test(rest) && !/^=\s*(?:"[^"]*"|[-\d.,%]+)$/u.test(rest)) return null;
  for (const [form, operator] of OPERATORS) {
    const m = form.exec(rest);
    if (m === null) continue;
    const to = rest.slice(m[0].length).trim();
    return to === "" ? null : { test: "value", operator, formulas: [operand(to, names)] };
  }
  return null;
}

/** What the words after `when` ask of each cell; a formula where they are of no form of their own. */
export function ruleTest(text: string, names: ReadonlySet<string>): RuleTest {
  const words = text.trim();
  for (const [form, test] of WHOLE) if (form.test(words)) return { test };
  const rank = /^(?:in the )?(top|bottom) (\d+) ?(%|percent)?(?: values?| items?)?$/iu.exec(words);
  if (rank !== null)
    return {
      test: "rank",
      side: rank[1]?.toLowerCase() === "top" ? "top" : "bottom",
      n: Number(rank[2]),
      percent: rank[3] !== undefined,
    };
  for (const [form, how] of TEXTS) {
    const m = form.exec(words);
    if (m !== null) return { test: "text", how, text: textIn(words.slice(m[0].length)) };
  }
  return (
    valueTest(words, names) ?? { test: "formula", formula: words.replace(/^=/u, "").trim() }
  );
}

/** Why the words after `when` are no test: words of no form that are no formula either; null where they are one. */
function noTest(words: string, names: ReadonlySet<string>): string | null {
  const test = ruleTest(words, names);
  if (test.test !== "formula") return null;
  const t = tokenizeFormula(test.formula);
  const root = t.ok ? expressionOf(t.tokens) : null;
  const [only, more] = t.ok ? t.tokens.list : [];
  const name = more === undefined && only?.kind === "ref" && only.target.kind === "name" ? only.target.name : null;
  if (name !== null && !names.has(name.toLowerCase()))
    return `"${words}" says nothing to test: \`when value = "${words}"\` marks the cells that say it, \`when text contains "${words}"\` those that hold it`;
  return root === null ? `"${words}" is no test ao or Excel reads: ${RULE_FORMS}` : null;
}

/** `colour scale`, `colour scale white to red`, `data bar green`; null for words of another form. */
function drawn(words: string): RuleRead | null {
  const m = /^(colou?r scale|data bars?)\b[ ,:]*(.*)$/iu.exec(words);
  if (m === null) return null;
  const said = (m[2] ?? "").split(/\s*,\s*|\s+to\s+|\s+/iu).filter((w) => w !== "");
  if (/^data/iu.test(m[1] ?? "")) {
    const color = nameOr(BAR, said[0] ?? "blue");
    return color === null || said.length > 1
      ? { why: `a data bar takes one colour: \`data bar\`, \`data bar green\` or \`data bar 63C384\`` }
      : { rule: { kind: "bar", color } };
  }
  const colors = said.length === 0 ? [SCALE.red, SCALE.yellow, SCALE.green] : said.map((w) => nameOr(SCALE, w));
  return colors.some((c) => c === null) || colors.length < 2 || colors.length > 3
    ? {
        why: "a colour scale takes two or three colours, the lowest value's first: `colour scale`, `colour scale white to red` or `colour scale F8696B to FFEB84 to 63BE7B`",
      }
    : { rule: { kind: "scale", colors: colors.filter((c) => c !== null) } };
}

/**
 * One rule's words read; `known` gives the index of a look the workbook's rules have, by its words, and `own` the look
 * of the rule these words change, which stays where the folder has no words for it.
 */
export function ruleOfWords(
  words: string,
  names: ReadonlySet<string>,
  known: ReadonlyMap<string, number>,
  own?: number,
): RuleRead {
  if (/^icon sets?\b/iu.test(words))
    return { why: "no line makes an icon set: `colour scale` or `data bar` shows how the values compare, and `red when value < 5` marks the cells that pass a test" };
  const bar = drawn(words);
  if (bar !== null) return bar;
  const m = /^(.+?)[ ,:]+(?:when|if|where) (.+)$/iu.exec(words);
  const none = noTest(m?.[2] ?? words, names);
  if (m === null && own !== undefined && none === null)
    return { rule: { kind: "look", test: ruleTest(words, names), look: { dxf: own } } };
  if (m === null) return { why: `a colour rule says its look and when it holds: ${RULE_FORMS}` };
  if (none !== null) return { why: none };
  const test = ruleTest(m[2] ?? "", names);
  const said = (m[1] ?? "").trim();
  const dxf = known.get(said.toLowerCase());
  if (dxf !== undefined) return { rule: { kind: "look", test, look: { dxf } } };
  const look = ruleLook(said);
  if ("unknown" in look)
    return {
      why: `"${look.unknown}" is no look of a rule: write \`red\`, \`yellow\` or \`green\` (a pale fill with dark text), or its parts, \`light blue fill\`, \`fill DDEBF7\`, \`color 1F4E79\`, \`bold\`, \`italic\``,
    };
  // The ready pairs as the workbook's own rules have them, where one shows the same words.
  const pair = known.get(pairWords(look) ?? "");
  return { rule: { kind: "look", test, look: pair === undefined ? look : { dxf: pair } } };
}

/** The folder's words for a ready pair, `light red fill, dark red font`; null for another look. */
function pairWords(look: { readonly fill: string | null; readonly color: string | null; readonly bold: boolean; readonly italic: boolean }): string | null {
  const pair = ["red", "yellow", "green"].find(
    (n) => look.fill === ruleColour(n, "fill") && look.color === ruleColour(n, "color"),
  );
  return pair === undefined || look.bold || look.italic ? null : `light ${pair} fill, dark ${pair} font`;
}

/** The rules one line's words hold, parted by "; " outside quotes and brackets, as the folder joins them. */
export function rulesIn(words: string): string[] {
  const out: string[] = [];
  let [from, depth, inText] = [0, 0, false];
  for (let k = 0; k < words.length; k++) {
    const ch = words[k];
    if (ch === '"') inText = !inText;
    else if (!inText && ch === "(") depth++;
    else if (!inText && ch === ")") depth--;
    else if (!inText && depth === 0 && ch === ";" && words[k + 1] === " ") {
      out.push(words.slice(from, k).trim());
      from = k + 1;
    }
  }
  return [...out, words.slice(from).trim()];
}
