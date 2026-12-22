// A colour rule a save makes, as Excel writes it (ECMA-376 Part 1, 18.3.1.10 cfRule): its test as the type,
// attributes and formula of its kind, its look by index in the workbook's dxfs, a colour scale or a data bar with its
// own colours. A text's, a blank's and an error's formula is the one Excel writes beside the type, for the first cell.
import { columnLetters, type NewRule, type RangeAt, type RuleTest } from "@agentic-office/types";
import { cellText } from "../refs/sheet-xml.ts";
import { escapeAttribute, escapeText } from "../xml/index.ts";

interface Form {
  readonly type: string;
  readonly attrs?: Readonly<Record<string, string>>;
  readonly formulas?: readonly string[];
}

const TYPES = {
  duplicate: { type: "duplicateValues" },
  unique: { type: "uniqueValues" },
  above_average: { type: "aboveAverage" },
  below_average: { type: "aboveAverage", attrs: { aboveAverage: "0" } },
} as const;

/** A text's quotes doubled, as a formula holds it. */
const inFormula = (s: string): string => s.replaceAll('"', '""');

function textForm(t: Extract<RuleTest, { test: "text" }>, at: string): Form {
  const s = `"${inFormula(t.text)}"`;
  const attrs = (operator: string): Record<string, string> => ({ operator, text: t.text });
  switch (t.how) {
    case "contains":
      return {
        type: "containsText",
        attrs: attrs("containsText"),
        formulas: [`NOT(ISERROR(SEARCH(${s},${at})))`],
      };
    case "not_contains":
      return {
        type: "notContainsText",
        attrs: attrs("notContains"),
        formulas: [`ISERROR(SEARCH(${s},${at}))`],
      };
    case "begins":
      return {
        type: "beginsWith",
        attrs: attrs("beginsWith"),
        formulas: [`LEFT(${at},LEN(${s}))=${s}`],
      };
    case "ends":
      return {
        type: "endsWith",
        attrs: attrs("endsWith"),
        formulas: [`RIGHT(${at},LEN(${s}))=${s}`],
      };
  }
}

/** The test as cfRule's type, attributes and formulas; `at` is the first cell of the rule's ranges. */
function formOf(t: RuleTest, at: string): Form {
  switch (t.test) {
    case "value":
      return { type: "cellIs", attrs: { operator: t.operator }, formulas: t.formulas };
    case "formula":
      return { type: "expression", formulas: [t.formula] };
    case "text":
      return textForm(t, at);
    case "rank":
      return {
        type: "top10",
        attrs: {
          ...(t.percent ? { percent: "1" } : {}),
          ...(t.side === "bottom" ? { bottom: "1" } : {}),
          rank: String(t.n),
        },
      };
    case "blank":
      return { type: "containsBlanks", formulas: [`LEN(TRIM(${at}))=0`] };
    case "not_blank":
      return { type: "notContainsBlanks", formulas: [`LEN(TRIM(${at}))>0`] };
    case "error":
      return { type: "containsErrors", formulas: [`ISERROR(${at})`] };
    case "not_error":
      return { type: "notContainsErrors", formulas: [`NOT(ISERROR(${at}))`] };
    default:
      return TYPES[t.test];
  }
}

const color = (p: string, rgb: string): string => `<${p}color rgb="FF${rgb}"/>`;

/** Lowest to highest, the middle colour at the median, as Excel's own scales. */
function scale(p: string, colors: readonly string[]): string {
  const stops = [
    `<${p}cfvo type="min"/>`,
    ...(colors.length === 3 ? [`<${p}cfvo type="percentile" val="50"/>`] : []),
    `<${p}cfvo type="max"/>`,
  ];
  return `<${p}colorScale>${stops.join("")}${colors.map((c) => color(p, c)).join("")}</${p}colorScale>`;
}

/** Bars from zero, so one twice another is twice as long, or from the lowest value where one is below zero. */
function bar(p: string, rgb: string, to: readonly RangeAt[]): string {
  const cells = to.map((a) => `$${columnLetters(a.left)}$${a.top}:$${columnLetters(a.right)}$${a.bottom}`);
  const from = `<${p}cfvo type="formula" val="MIN(0,${cells.join(",")})"/>`;
  return `<${p}dataBar minLength="0" maxLength="100">${from}<${p}cfvo type="max"/>${color(p, rgb)}</${p}dataBar>`;
}

export interface RuleParts {
  /** The part's prefix for its own elements, "" or "x:". */
  readonly prefix: string;
  readonly priority: number;
  /** The look's index in the workbook's dxfs; null for a scale or a bar. */
  readonly dxf: number | null;
  /** The rule's ranges, the one its formulas are written for first. */
  readonly to: readonly RangeAt[];
  readonly stops: boolean;
}

/** The rule's <cfRule>. */
export function ruleXml(r: NewRule, x: RuleParts): string {
  const p = x.prefix;
  const at = cellText(x.to[0]?.top ?? 1, x.to[0]?.left ?? 1);
  const form: Form =
    r.kind === "look" ? formOf(r.test, at) : { type: r.kind === "scale" ? "colorScale" : "dataBar" };
  const attrs = {
    type: form.type,
    ...(x.dxf === null ? {} : { dxfId: String(x.dxf) }),
    priority: String(x.priority),
    ...(x.stops ? { stopIfTrue: "1" } : {}),
    ...form.attrs,
  };
  const inside =
    r.kind === "scale"
      ? scale(p, r.colors)
      : r.kind === "bar"
        ? bar(p, r.color, x.to)
        : (form.formulas ?? []).map((f) => `<${p}formula>${escapeText(f)}</${p}formula>`).join("");
  const head = `<${p}cfRule${Object.entries(attrs)
    .map(([k, v]) => ` ${k}="${escapeAttribute(v, '"')}"`)
    .join("")}`;
  return inside === "" ? `${head}/>` : `${head}>${inside}</${p}cfRule>`;
}
