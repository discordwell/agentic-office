// A hybrid form's XFA calculations: each template field's <calculate> script, its names bound to the AcroForm fields
// of the same SOM names. Plain arithmetic over number fields is an `expression` the core computes at each save, in an
// order where each comes after what it reads; any other script is a script the core never runs. A name binds as XFA's
// scripting finds it, approximated: the one field of that name, else the one whose SOM name shares the longest start
// with the script's field; two at that depth leave the name unbound. In OF 1164 every total of the claim is such a
// script, so a viewer that runs no XFA shows the claim with no amount.
import type { CalcExpr, FieldCalc } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import {
  attribute,
  childElements,
  localName,
  tagName,
  textContent,
  TOKEN,
  type XmlTokens,
} from "../../../xml/index.ts";
import type { XfaTemplateField } from "./bind.ts";
import { readScript, type NamedExpr } from "./script.ts";

export interface XfaCalcs {
  readonly byField: ReadonlyMap<AnchorId, FieldCalc>;
  /** The expressions, each after the expressions it reads. */
  readonly order: readonly AnchorId[];
}

const child = (t: XmlTokens, el: number, name: string): number | undefined =>
  childElements(t, el).find((c) => localName(tagName(t, c)) === name);
const firstKind = (t: XmlTokens, el: number | undefined): string | null => {
  const k = el === undefined ? undefined : childElements(t, el)[0];
  return k === undefined ? null : localName(tagName(t, k));
};

/** A SOM name's steps; an escaped dot is part of its step. */
const steps = (som: string): string[] => som.split(/(?<!\\)\./u);
const ownName = (som: string): string =>
  (steps(som).at(-1) ?? som).replace(/\[\d+\]$/u, "").replaceAll("\\.", ".");

/** A number field: a numeric edit, or a decimal, float or integer value. */
function numeric(t: XmlTokens, el: number): boolean {
  if (firstKind(t, child(t, el, "ui")) === "numericEdit") return true;
  return ["decimal", "float", "integer"].includes(firstKind(t, child(t, el, "value")) ?? "");
}

/**
 * The places a field stores a number with: a decimal's fracDigits (2 when unsaid, any for -1), none for an integer,
 * any for a float; else its picture's: a currency's 2, or the digits after the point of its num{} pattern.
 */
function decimalsOf(t: XmlTokens, el: number): number | null {
  const value = child(t, el, "value");
  const kind = value === undefined ? undefined : childElements(t, value)[0];
  const k = kind === undefined ? null : localName(tagName(t, kind));
  if (k === "integer") return 0;
  if (k === "float") return null;
  if (k === "decimal" && kind !== undefined) {
    const d = Number(attribute(t, kind, "fracDigits") ?? "2");
    return Number.isInteger(d) && d >= 0 ? d : null;
  }
  const format = child(t, el, "format");
  const picture = format === undefined ? undefined : child(t, format, "picture");
  const pic = picture === undefined ? "" : textContent(t, picture);
  if (/num\.currency/u.test(pic)) return 2;
  if (/num\.integer/u.test(pic)) return 0;
  const braces = /num(?:\([^)]*\))?\{([^}]*)\}/u.exec(pic)?.[1];
  if (braces === undefined) return null;
  return /\.([9zZ8]+)/u.exec(braces)?.[1]?.length ?? 0;
}

/** The SOM name a script's `name` binds to, from the field whose script it is, or null. */
function resolver(
  fields: ReadonlyMap<string, XfaTemplateField>,
): (from: string, name: string) => string | null {
  const byName = new Map<string, string[]>();
  for (const [som, f] of fields)
    if (f.kind === "field") byName.set(ownName(som), [...(byName.get(ownName(som)) ?? []), som]);
  return (from, name) => {
    const all = byName.get(name) ?? [];
    if (all.length <= 1) return all[0] ?? null;
    const at = steps(from);
    const shared = (som: string): number => {
      const s = steps(som);
      let k = 0;
      while (k < s.length && k < at.length && s[k] === at[k]) k++;
      return k;
    };
    const best = Math.max(...all.map(shared));
    const top = all.filter((s) => shared(s) === best);
    return top.length === 1 ? (top[0] ?? null) : null;
  };
}

/** The expression with each name bound, or null when a name binds to no field. */
function bound(e: NamedExpr, anchorOf: (name: string) => AnchorId | null): CalcExpr | null {
  switch (e.t) {
    case "num":
      return e;
    case "name": {
      const a = anchorOf(e.name);
      return a === null ? null : { t: "ref", a };
    }
    case "neg": {
      const inner = bound(e.e, anchorOf);
      return inner === null ? null : { t: "neg", e: inner };
    }
    case "op": {
      const [l, r] = [bound(e.l, anchorOf), bound(e.r, anchorOf)];
      return l === null || r === null ? null : { t: "op", op: e.op, l, r };
    }
  }
}

const refsOf = (e: CalcExpr): AnchorId[] =>
  e.t === "ref"
    ? [e.a]
    : e.t === "num"
      ? []
      : e.t === "neg"
        ? refsOf(e.e)
        : [...refsOf(e.l), ...refsOf(e.r)];

interface Script {
  readonly som: string;
  readonly anchor: AnchorId;
  readonly text: string;
  readonly contentType: string | null;
}

/** One field's calculation: an expression over number fields that all bind, else a script with what it names. */
function calcOf(
  t: XmlTokens,
  fields: ReadonlyMap<string, XfaTemplateField>,
  s: Script,
  bind: {
    readonly anchor: (from: string, name: string) => AnchorId | null;
    readonly som: ReadonlyMap<AnchorId, string>;
  },
): FieldCalc {
  const read = readScript(s.text, s.contentType, ownName(s.som));
  const anchorOf = (name: string): AnchorId | null => bind.anchor(s.som, name);
  if (read.kind === "arithmetic") {
    const expr = bound(read.expr, anchorOf);
    const of = expr === null ? [] : [...new Set(refsOf(expr))];
    const js = /javascript/iu.test(s.contentType ?? "");
    const numbers = (a: AnchorId): boolean => {
      const f = fields.get(bind.som.get(a) ?? "");
      return f !== undefined && numeric(t, f.element);
    };
    if (expr !== null && !of.includes(s.anchor) && (!js || of.every(numbers))) {
      const own = fields.get(s.som);
      return {
        kind: "expression",
        expr,
        of,
        decimals: own === undefined ? null : decimalsOf(t, own.element),
      };
    }
    return { kind: "script", mentions: of.filter((a) => a !== s.anchor) };
  }
  const mentions = read.names.flatMap((n) => anchorOf(n) ?? []);
  return { kind: "script", mentions: [...new Set(mentions)].filter((a) => a !== s.anchor) };
}

/** The expressions in an order where each follows the expressions it reads; one in a cycle becomes a script. */
function ordered(byField: Map<AnchorId, FieldCalc>): AnchorId[] {
  const deps = new Map<AnchorId, AnchorId[]>();
  for (const [a, c] of byField) if (c.kind === "expression") deps.set(a, []);
  for (const [a, c] of byField)
    if (c.kind === "expression")
      deps.set(
        a,
        c.of.filter((s) => deps.has(s)),
      );
  const out: AnchorId[] = [];
  const done = new Set<AnchorId>();
  let moved = true;
  while (moved) {
    moved = false;
    for (const [a, ds] of deps)
      if (!done.has(a) && ds.every((d) => done.has(d))) {
        done.add(a);
        out.push(a);
        moved = true;
      }
  }
  for (const a of deps.keys()) {
    const c = byField.get(a);
    if (!done.has(a) && c?.kind === "expression")
      byField.set(a, { kind: "script", mentions: c.of });
  }
  return out;
}

/**
 * Whether the template computes or checks a value itself: a <calculate> or <validate> script of any language, which
 * lives in the XFA layer alone, so taking the layer out would drop it.
 */
export function scriptsItself(t: XmlTokens): boolean {
  for (let i = 0; i < t.count; i++) {
    if (t.kind[i] !== TOKEN.start || localName(tagName(t, i)) !== "script") continue;
    const host = t.parent[i] ?? -1;
    const of = host < 0 ? "" : localName(tagName(t, host));
    if ((of === "calculate" || of === "validate") && textContent(t, i).trim() !== "") return true;
  }
  return false;
}

/** Each template field's calculation, by the anchor of the AcroForm field of its SOM name. */
export function xfaCalcs(
  t: XmlTokens,
  fields: ReadonlyMap<string, XfaTemplateField>,
  anchors: ReadonlyMap<string, AnchorId>,
): XfaCalcs {
  const resolve = resolver(fields);
  const bind = {
    anchor: (from: string, name: string): AnchorId | null => {
      const som = resolve(from, name);
      return som === null ? null : (anchors.get(som) ?? null);
    },
    som: new Map([...anchors].map(([som, a]) => [a, som] as const)),
  };
  const byField = new Map<AnchorId, FieldCalc>();
  for (const [som, f] of fields) {
    const anchor = anchors.get(som);
    const calculate = f.kind === "field" ? child(t, f.element, "calculate") : undefined;
    const script = calculate === undefined ? undefined : child(t, calculate, "script");
    if (anchor === undefined || script === undefined) continue;
    const text = textContent(t, script);
    if (text.trim() === "") continue;
    const contentType = attribute(t, script, "contentType") ?? null;
    byField.set(anchor, calcOf(t, fields, { som, anchor, text, contentType }, bind));
  }
  return { byField, order: ordered(byField) };
}
