// One <c> element: a new cell writes r, s, t and its children; a rewritten cell keeps its attribute order and
// every attribute the core does not model (vm, ph), and drops cm, because the writer writes every formula with no
// cell metadata.
import type { ErrorValue } from "@agentic-office/contracts";
import { columnLetters, type CellAt, type XfIndex } from "@agentic-office/types";
import { spaceAttr, valueXml, xstring } from "../calc/cells.ts";
import { escapeText } from "../xml/index.ts";

/**
 * What a write puts in a cell. A formula is as the file holds it: prefixes included, no "="; `array`: entered as an
 * array formula over its one cell, as Ctrl+Shift+Enter enters it (ECMA-376 Part 1, 18.3.1.40).
 */
export type CellContent =
  | { readonly kind: "empty" }
  | { readonly kind: "number"; readonly n: number }
  /** `runs`: its words with their own looks, as the elements of an <is> under the part's prefix. */
  | { readonly kind: "text"; readonly s: string; readonly runs?: (prefix: string) => string }
  | { readonly kind: "bool"; readonly b: boolean }
  | { readonly kind: "error"; readonly e: ErrorValue }
  /** `spills`: its answer fills as many cells as it needs, "maybe" where that is told once it is worked out; `mark`: the cm that says so in the workbook (dynamic-mark.ts). */
  | { readonly kind: "formula"; readonly stored: string; readonly array?: boolean; readonly spills?: true | "maybe"; readonly mark?: number };

/** Where a text value goes: a shared string's index, or an inline string. */
export type TextSlot =
  | { readonly kind: "shared"; readonly index: number }
  | { readonly kind: "inline" };

interface Body {
  readonly t: string | null;
  readonly inner: string;
}

function bodyOf(content: CellContent, ref: string, p: string, slot: (s: string) => TextSlot): Body {
  const v = (text: string): string => `<${p}v>${text}</${p}v>`;
  switch (content.kind) {
    case "empty":
      return { t: null, inner: "" };
    case "formula":
      return {
        t: null,
        inner: `<${p}f${content.array === true || content.mark !== undefined ? ` t="array" ref="${ref}"` : ""}>${escapeText(content.stored)}</${p}f>`,
      };
    case "number":
    case "bool":
    case "error": {
      const x = valueXml(
        content.kind === "number"
          ? { kind: "number", n: content.n }
          : content.kind === "bool"
            ? { kind: "bool", b: content.b }
            : { kind: "error", e: content.e },
      );
      return { t: x.t, inner: v(x.v) };
    }
    case "text": {
      if (content.runs !== undefined) return { t: "inlineStr", inner: `<${p}is>${content.runs(p)}</${p}is>` };
      const s = slot(content.s);
      return s.kind === "shared"
        ? { t: "s", inner: v(String(s.index)) }
        : {
            t: "inlineStr",
            inner: `<${p}is><${p}t${spaceAttr(content.s)}>${xstring(content.s)}</${p}t></${p}is>`,
          };
    }
  }
}

const ATTR = /\s+([\w:.-]+)\s*=\s*("[^"]*"|'[^']*')/gu;
const START = /^<((?:[\w.-]+:)?)c\b([^>]*?)(\/?)>/u;

function attributes(head: string): [string, string][] {
  return [...head.matchAll(ATTR)].map((m) => [m[1] ?? "", m[2] ?? '""']);
}

function set(list: [string, string][], name: string, value: string | null, after: string): void {
  const at = list.findIndex(([n]) => n === name);
  if (value === null) {
    if (at >= 0) list.splice(at, 1);
    return;
  }
  if (at >= 0) {
    list[at] = [name, `"${value}"`];
    return;
  }
  const prev = list.findIndex(([n]) => n === after);
  list.splice(prev < 0 ? 0 : prev + 1, 0, [name, `"${value}"`]);
}

const rOf = (at: CellAt): string => `${columnLetters(at.col)}${at.row}`;

/** A new cell: r, s, t in that order, s left out for xf 0. */
export function newCell(
  at: CellAt,
  xf: XfIndex,
  content: CellContent,
  prefix: string,
  slot: (s: string) => TextSlot,
): string {
  const b = bodyOf(content, rOf(at), prefix, slot);
  const s = xf === 0 ? "" : ` s="${String(xf)}"`;
  const t = b.t === null ? "" : ` t="${b.t}"`;
  const cm = content.kind === "formula" && content.mark !== undefined ? ` cm="${content.mark}"` : "";
  const head = `<${prefix}c r="${rOf(at)}"${s}${t}${cm}`;
  return b.inner === "" ? `${head}/>` : `${head}>${b.inner}</${prefix}c>`;
}

/** The children of a <c> other than its value: an extLst, kept after the new value. */
function keptChildren(body: string, prefix: string): string {
  const value = new RegExp(`<${prefix}(f|v|is)\\b[^>]*?(?:/>|>[\\s\\S]*?</${prefix}\\1>)`, "gu");
  return body.replace(value, "");
}

/**
 * The existing <c> element with a new xf, a new content, or both; undefined keeps that half. A new content replaces
 * <f>, <v> and <is> and drops cm; a new xf only rewrites s.
 */
export function rewrittenCell(
  element: string,
  xf: XfIndex | undefined,
  content: CellContent | undefined,
  slot: (s: string) => TextSlot,
): string {
  const m = START.exec(element);
  if (m === null) throw new RangeError(`not a cell element: ${element.slice(0, 40)}`);
  const prefix = m[1] ?? "";
  const list = attributes(m[2] ?? "");
  if (xf !== undefined) {
    const had = list.some(([n]) => n === "s");
    set(list, "s", xf === 0 && !had ? null : String(xf), "r");
  }
  const close = `</${prefix}c>`;
  const old = m[3] === "/" ? "" : element.slice(m[0].length, element.length - close.length);
  let inner = old;
  if (content !== undefined) {
    const ref = list.find(([n]) => n === "r")?.[1].slice(1, -1) ?? "";
    const b = bodyOf(content, ref, prefix, slot);
    set(list, "t", b.t, list.some(([n]) => n === "s") ? "s" : "r");
    set(list, "cm", content.kind === "formula" && content.mark !== undefined ? String(content.mark) : null, list.at(-1)?.[0] ?? "r");
    inner = b.inner + keptChildren(old, prefix);
  }
  const head = `<${prefix}c${list.map(([n, v]) => ` ${n}=${v}`).join("")}`;
  return inner === "" ? `${head}/>` : `${head}>${inner}${close}`;
}

/** A shared-formula member as its own formula: <f> with the text given, and t, si and ref gone. */
export function expandedCell(element: string, stored: string): string {
  const m = START.exec(element);
  if (m === null) throw new RangeError(`not a cell element: ${element.slice(0, 40)}`);
  const prefix = m[1] ?? "";
  const f = new RegExp(`<${prefix}f\\b[^>]*?(?:/>|>[\\s\\S]*?</${prefix}f>)`, "u");
  return element.replace(f, `<${prefix}f>${escapeText(stored)}</${prefix}f>`);
}
