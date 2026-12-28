// Data validation and conditional formats (ECMA-376 Part 1, [MS-XLSX] 2.6.2 and 2.6.28 for the x14 forms in extLst),
// and the worksheet's extLst blocks by URI.
import type { SheetKey } from "@agentic-office/types";
import { childElements, elementRange, localName, tagName, textContent } from "../xml/access.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { colorName } from "./colors.ts";
import type { ConditionalFormat, ExtBlock, Validation } from "./model.ts";
import { onSheet, sqrefOf } from "./ranges.ts";
import { decodedLines } from "./strings.ts";
import type { DxfFacts } from "./styles.ts";
import { attr, bool, int, kid, kids } from "./xml.ts";

export const X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
export const XM = "http://schemas.microsoft.com/office/excel/2006/main";
const KNOWN: ReadonlyMap<string, ExtBlock["known"]> = new Map([
  ["{78C0D931-6437-407D-A8EE-F0AAD7539E65}", "x14_cf"],
  ["{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}", "x14_dv"],
  ["{05C60535-1F16-4FD2-B633-F4F36F0B64E0}", "sparklines"],
]);
const VALIDATION_TYPES = new Set([
  "list",
  "whole",
  "decimal",
  "date",
  "time",
  "textLength",
  "custom",
]);
const OPERATORS: Readonly<Record<string, string>> = {
  lessThan: "<",
  lessThanOrEqual: "<=",
  equal: "=",
  notEqual: "<>",
  greaterThanOrEqual: ">=",
  greaterThan: ">",
};
const WORDS: Readonly<Record<string, string>> = {
  colorScale: "colour scale",
  dataBar: "data bar",
  iconSet: "icon set",
  uniqueValues: "unique values",
  duplicateValues: "duplicate values",
  containsBlanks: "blank",
  notContainsBlanks: "not blank",
  containsErrors: "an error",
  notContainsErrors: "not an error",
};

const TEXT_WORDS: Readonly<Record<string, string>> = {
  containsText: "text contains",
  notContainsText: "text does not contain",
  beginsWith: "text begins with",
  endsWith: "text ends with",
};

/** "a","b" as a list's literal text: "a,b" between quotes. */
function listValues(type: string, formula1: string): readonly string[] | null {
  if (type !== "list" || !/^".*"$/su.test(formula1)) return null;
  return formula1.slice(1, -1).replaceAll('""', '"').split(",");
}

function validation(
  t: XmlTokens,
  v: number,
  sqref: string | undefined,
  f1: string,
  f2: string | null,
  from: Validation["from"],
  sheet: SheetKey,
): Validation {
  const raw = attr(t, v, "type") ?? "none";
  const type = VALIDATION_TYPES.has(raw) ? (raw as Validation["type"]) : "any";
  const said = (name: "prompt" | "error"): string | null => {
    const words = decodedLines(attr(t, v, name) ?? "") || decodedLines(attr(t, v, `${name}Title`) ?? "");
    return words === "" ? null : words;
  };
  return {
    at: sqrefOf(sqref).map((a) => onSheet(sheet, a)),
    type,
    operator: attr(t, v, "operator") ?? null,
    formula1: f1,
    formula2: f2,
    allowBlank: bool(attr(t, v, "allowBlank"), false),
    stops: bool(attr(t, v, "showErrorMessage"), false) && (attr(t, v, "errorStyle") ?? "stop") === "stop",
    hint: said("prompt"),
    error: said("error"),
    from,
    listValues: listValues(type, f1),
  };
}

export function mainValidations(t: XmlTokens, list: number, sheet: SheetKey): Validation[] {
  return kids(t, list, "dataValidation").map((v) => {
    const f1 = kid(t, v, "formula1");
    const f2 = kid(t, v, "formula2");
    const text = (e: number | undefined): string | null =>
      e === undefined ? null : textContent(t, e);
    return validation(t, v, attr(t, v, "sqref"), text(f1) ?? "", text(f2), "main", sheet);
  });
}

/** An x14 element's formula: <x14:formula1><xm:f>…</xm:f></x14:formula1>. */
function xmFormula(t: XmlTokens, parent: number, local: string): string | null {
  const holder = kid(t, parent, local, X14);
  const f = holder === undefined ? undefined : kid(t, holder, "f", XM);
  return f === undefined ? null : textContent(t, f);
}

function xmSqref(t: XmlTokens, parent: number): string | undefined {
  const s = kid(t, parent, "sqref", XM);
  return s === undefined ? undefined : textContent(t, s);
}

function x14Validations(t: XmlTokens, ext: number, sheet: SheetKey): Validation[] {
  const list = kid(t, ext, "dataValidations", X14);
  if (list === undefined) return [];
  return kids(t, list, "dataValidation", X14).map((v) =>
    validation(
      t,
      v,
      xmSqref(t, v),
      xmFormula(t, v, "formula1") ?? "",
      xmFormula(t, v, "formula2"),
      "x14",
      sheet,
    ),
  );
}

interface Rule {
  readonly type: string;
  readonly formulas: readonly string[];
  readonly dxf: number | null;
  readonly priority: number;
  readonly operator: string | null;
  readonly fills: boolean;
}
type SaidRule = ConditionalFormat["rules"][number];

const fillsBy = (dxf: number | null, dxfs: readonly DxfFacts[]): boolean => dxf !== null && dxfs[dxf]?.fill != null;

type Words = (t: XmlTokens, r: number, f: readonly string[]) => string;

/** The rule types whose words read the rule's attributes or formulas; the rest are WORDS or the type itself. */
const RULE_WORDS: Readonly<Record<string, Words>> = {
  cellIs: (t, r, f) => {
    const op = attr(t, r, "operator") ?? "";
    if (op === "between" || op === "notBetween")
      return `value ${op === "between" ? "between" : "not between"} ${f[0] ?? ""} and ${f[1] ?? ""}`;
    return `value ${Object.hasOwn(OPERATORS, op) ? (OPERATORS[op] ?? op) : op} ${f[0] ?? ""}`;
  },
  expression: (_, __, f) => `when ${f[0] ?? ""}`,
  top10: (t, r) => {
    const side = bool(attr(t, r, "bottom"), false) ? "bottom" : "top";
    return `${side} ${attr(t, r, "rank") ?? "10"}${bool(attr(t, r, "percent"), false) ? "%" : ""}`;
  },
  aboveAverage: (t, r) =>
    bool(attr(t, r, "aboveAverage"), true) ? "above average" : "below average",
  timePeriod: (t, r) => `date ${attr(t, r, "timePeriod") ?? ""}`,
};

function ruleWords(t: XmlTokens, r: number, rule: Rule): string {
  const words = Object.hasOwn(RULE_WORDS, rule.type) ? RULE_WORDS[rule.type] : undefined;
  if (words !== undefined) return words(t, r, rule.formulas);
  const text = attr(t, r, "text");
  if (text !== undefined) return `${TEXT_WORDS[rule.type] ?? rule.type} "${text}"`;
  return Object.hasOwn(WORDS, rule.type) ? (WORDS[rule.type] ?? rule.type) : rule.type;
}

function formatWords(dxf: DxfFacts | undefined): string {
  if (dxf === undefined) return "";
  const parts: string[] = [];
  if (dxf.fill !== null) parts.push(`${colorName(dxf.fill)} fill`);
  if (dxf.font !== null) parts.push(`${colorName(dxf.font)} font`);
  if (dxf.bold) parts.push("bold");
  return parts.length === 0 ? "" : `${parts.join(", ")} `;
}

/** A rule as a person reads it: "red fill when value > 0.1". */
function saidOf(t: XmlTokens, r: number, rule: Rule, dxfs: readonly DxfFacts[]): string {
  const words = ruleWords(t, r, rule);
  const format = formatWords(rule.dxf === null ? undefined : dxfs[rule.dxf]);
  return format === "" ? words : `${format}when ${words.replace(/^when /u, "")}`;
}
function ruleOf(t: XmlTokens, r: number, formulas: readonly number[], dxfs: readonly DxfFacts[]): SaidRule {
  const rule: Rule = {
    type: attr(t, r, "type") ?? "",
    formulas: formulas.map((f) => textContent(t, f)),
    dxf: int(attr(t, r, "dxfId")),
    priority: int(attr(t, r, "priority")) ?? 0,
    operator: attr(t, r, "operator") ?? null,
    fills: fillsBy(int(attr(t, r, "dxfId")), dxfs),
  };
  return { ...rule, words: saidOf(t, r, rule, dxfs) };
}
const summaryOf = (rules: readonly SaidRule[]): string => rules.map((r) => r.words).join("; ");

export function mainConditional(
  t: XmlTokens,
  cf: number,
  sheet: SheetKey,
  dxfs: readonly DxfFacts[],
): ConditionalFormat {
  const els = kids(t, cf, "cfRule");
  const rules = els.map((r) => ruleOf(t, r, kids(t, r, "formula"), dxfs));
  return {
    at: sqrefOf(attr(t, cf, "sqref")).map((a) => onSheet(sheet, a)),
    rules,
    from: "main",
    summary: summaryOf(rules),
  };
}

function x14Conditional(
  t: XmlTokens,
  ext: number,
  sheet: SheetKey,
  dxfs: readonly DxfFacts[],
): ConditionalFormat[] {
  const list = kid(t, ext, "conditionalFormattings", X14);
  if (list === undefined) return [];
  return kids(t, list, "conditionalFormatting", X14).map((cf) => {
    const els = kids(t, cf, "cfRule", X14);
    const rules = els.map((r) => ruleOf(t, r, kids(t, r, "f", XM), dxfs));
    return {
      at: sqrefOf(xmSqref(t, cf)).map((a) => onSheet(sheet, a)),
      rules,
      from: "x14",
      summary: summaryOf(rules),
    };
  });
}

const HOLDS_REF = /<(?:[\w.-]+:)?(?:sqref|f)[\s>/]|\s(?:sqref|ref)=["']/u;

export interface ExtRead {
  readonly blocks: readonly ExtBlock[];
  readonly validations: readonly Validation[];
  readonly conditional: readonly ConditionalFormat[];
}

export function readExtList(
  t: XmlTokens,
  extLst: number,
  sheet: SheetKey,
  dxfs: readonly DxfFacts[],
): ExtRead {
  const blocks: ExtBlock[] = [];
  const validations: Validation[] = [];
  const conditional: ConditionalFormat[] = [];
  for (const ext of childElements(t, extLst)) {
    if (localName(tagName(t, ext)) !== "ext") continue;
    const uri = attr(t, ext, "uri") ?? "";
    const known = KNOWN.get(uri.toUpperCase()) ?? null;
    const r = elementRange(t, ext);
    blocks.push({
      uri,
      known,
      refs: HOLDS_REF.test(t.source.slice(r.from, r.to)),
      src: { start: r.from, end: r.to },
    });
    if (known === "x14_dv") validations.push(...x14Validations(t, ext, sheet));
    if (known === "x14_cf") conditional.push(...x14Conditional(t, ext, sheet, dxfs));
  }
  return { blocks, validations, conditional };
}
