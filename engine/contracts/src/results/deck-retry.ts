// The deck's corrected calls: the original with only the one named repair applied, when the refusal leaves exactly
// one right repair. undefined: not a deck rule, and retryFor's own rules answer; null: no corrected call. Every
// option a person must choose between is printed by the refusal's lines, never sent as a correction.
import type { CorrectedCall, ToolName } from "@agentic-office/tools";
import { foldMap } from "../fold/index.ts";
import type { RefusalReason } from "../refusal.ts";

type Input = Readonly<Record<string, unknown>>;
const isRecord = (v: unknown): v is Input =>
  typeof v === "object" && v !== null && !Array.isArray(v);
const bare = (t: string): string => t.trim().replace(/^\{(.*)\}$/u, "$1");
const fold = (s: string): string => foldMap(s).folded.toLowerCase().replace(/\s+/gu, " ").trim();

function distance(a: string, b: string): number {
  const row = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    let prev = row[0] ?? 0;
    row[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const was = row[j] ?? 0;
      row[j] = Math.min(was + 1, (row[j - 1] ?? 0) + 1, prev + (a[i - 1] === b[j - 1] ? 0 : 1));
      prev = was;
    }
  }
  return row[b.length] ?? 0;
}

/** The one candidate within edit distance 2 of `given` after folding, or null. */
function near(given: string, candidates: readonly string[]): string | null {
  const hits = candidates.filter((c) => distance(fold(c), fold(given)) <= 2);
  return hits.length === 1 ? (hits[0] ?? null) : null;
}

/** The input with every string equal to `from` (as an anchor or a value) set to `to`, or null when none is. */
function swap(
  v: unknown,
  from: string,
  to: string,
  anchor: boolean,
): { value: unknown; hits: number } {
  if (typeof v === "string") {
    const same = anchor ? bare(v) === bare(from) : v === from;
    return same ? { value: to, hits: 1 } : { value: v, hits: 0 };
  }
  if (Array.isArray(v)) {
    const out = v.map((x) => swap(x, from, to, anchor));
    return { value: out.map((x) => x.value), hits: out.reduce((n, x) => n + x.hits, 0) };
  }
  if (isRecord(v)) {
    let hits = 0;
    const out: Record<string, unknown> = {};
    for (const [k, x] of Object.entries(v)) {
      const r = swap(x, from, to, anchor);
      out[k] = r.value;
      hits += r.hits;
    }
    return { value: out, hits };
  }
  return { value: v, hits: 0 };
}

const swapped = (
  tool: ToolName,
  original: Input,
  from: string,
  to: string,
  anchor = true,
): CorrectedCall | null => {
  const r = swap(original, from, to, anchor);
  return r.hits === 0 ? null : { tool, input: r.value as Input };
};

/** Each op of a slides call that deletes `slide`, given links: "remove". */
function withLinksRemoved(original: Input, slide: string): Input | null {
  const ops = Array.isArray(original["ops"]) ? (original["ops"] as unknown[]) : [];
  let hits = 0;
  const out = ops.map((o) => {
    if (!isRecord(o) || typeof o["delete"] !== "string" || bare(o["delete"]) !== bare(slide))
      return o;
    hits++;
    return { ...o, links: "remove" };
  });
  return hits === 0 ? null : { ...original, ops: out };
}

/** What a corrected call names a piece by: its label as a read prints it. */
export type LabelOf = (anchor: string) => string;

/** Each place call's targets with the piece left behind and the connectors that join it added, by their labels. */
function withConnectors(
  original: Input,
  connectors: readonly string[],
  anchor: string,
  labelOf: LabelOf,
): Input | null {
  const targets = Array.isArray(original["targets"]) ? (original["targets"] as Input[]) : [];
  if (targets.some((t) => bare(String(t["anchor"])) === bare(anchor))) return null;
  const have = new Set(targets.map((t) => bare(String(t["anchor"]))));
  const added = [anchor, ...connectors.filter((c) => c !== anchor)]
    .filter((c) => !have.has(c))
    .map((c) => ({ anchor: c, expect: labelOf(c) }));
  return { ...original, targets: [...targets, ...added] };
}

type Of<K extends RefusalReason["code"]> = Extract<RefusalReason, { readonly code: K }>;
interface Ctx {
  readonly tool: ToolName;
  readonly original: Input;
  readonly labelOf: LabelOf;
}
type Rule<K extends RefusalReason["code"]> = (r: Of<K>, c: Ctx) => CorrectedCall | null;

/** The one near name of a list, swapped in for the one given, or null. */
const nearSwap = (c: Ctx, given: string, names: readonly string[]): CorrectedCall | null => {
  const one = near(given, names);
  return one === null ? null : swapped(c.tool, c.original, given, one, false);
};

function placeholderRenamed(r: Of<"placeholder_not_found">, c: Ctx): CorrectedCall | null {
  const one = near(r.name, r.placeholders);
  if (one === null) return null;
  const ops = Array.isArray(c.original["ops"]) ? (c.original["ops"] as Input[]) : [];
  const fixed = ops.map((o) => {
    const fill = isRecord(o["fill"]) ? o["fill"] : null;
    if (fill === null || !(r.name in fill)) return o;
    const { [r.name]: value, ...rest } = fill;
    return { ...o, fill: { ...rest, [one]: value } };
  });
  return { tool: c.tool, input: { ...c.original, ops: fixed } };
}

/** A doc.delete of one table cell, as deck.table's delete of that cell's row. */
function rowDeleted(r: Of<"wrong_unit">, c: Ctx): CorrectedCall | null {
  const targets = Array.isArray(c.original["targets"]) ? (c.original["targets"] as Input[]) : [];
  const only = targets.length === 1 ? targets[0] : undefined;
  if (c.tool !== "doc.delete" || r.is !== "cell" || only === undefined) return null;
  if (bare(String(only["anchor"])) !== bare(r.anchor)) return null;
  const { targets: _targets, ...rest } = c.original;
  return {
    tool: "deck.table",
    input: { ...rest, ops: [{ deleteRow: r.anchor, expect: only["expect"] ?? "" }] },
  };
}

/** A deck.place resize of one table, as deck.table's sizing of its columns to that width. */
function tableSized(r: Of<"wrong_unit">, c: Ctx): CorrectedCall | null {
  const targets = Array.isArray(c.original["targets"]) ? (c.original["targets"] as Input[]) : [];
  const only = targets.length === 1 ? targets[0] : undefined;
  const size = isRecord(c.original["size"]) ? c.original["size"] : null;
  const w = size?.["w"];
  if (c.tool !== "deck.place" || r.is !== "table" || only === undefined || w === undefined)
    return null;
  if (bare(String(only["anchor"])) !== bare(r.anchor)) return null;
  if (["move", "align", "distribute", "order"].some((k) => c.original[k] !== undefined))
    return null;
  const { targets: _t, size: _s, member: _m, ...rest } = c.original;
  return {
    tool: "deck.table",
    input: { ...rest, ops: [{ table: r.anchor, expect: only["expect"] ?? "", width: w }] },
  };
}

/** The deck's rules by code; a code with none is left to retryFor. */
const RULES: { readonly [K in RefusalReason["code"]]?: Rule<K> } = {
  wrong_unit: (r, c) =>
    r.suggestion === null
      ? (rowDeleted(r, c) ?? tableSized(r, c))
      : swapped(c.tool, c.original, r.anchor, r.suggestion.anchor),
  class_not_found: (r, c) =>
    nearSwap(
      c,
      r.given,
      r.classes.map((x) => x.id),
    ),
  layout_not_found: (r, c) => nearSwap(c, r.layout, r.candidates),
  placeholder_not_found: placeholderRenamed,
  outside_group_box: (r, c) => swapped(c.tool, { ...c.original, member: false }, r.anchor, r.group),
  connected_piece: (r, c) => {
    const input = withConnectors(c.original, r.connectors, r.anchor, c.labelOf);
    return input === null ? null : { tool: c.tool, input };
  },
  empty_placeholder: (r, c) => {
    const { box: _box, anchor: _anchor, ...rest } = c.original;
    return { tool: "doc.insert", input: { ...rest, anchor: r.placeholder, where: "end" } };
  },
  would_break_links: (r, c) => {
    const input = withLinksRemoved(c.original, r.slide);
    return input === null ? null : { tool: c.tool, input };
  },
  image_unreadable: (r, c) => {
    const [only, ...more] = r.files;
    return only === undefined || more.length > 0 || r.why !== "not_found"
      ? null
      : swapped(c.tool, c.original, r.image, only, false);
  },
  // Another anchor only when the one sent does not hold the text, and only the one other unit on its slide that does,
  // which the call does not already name: never a copy on a slide the call did not reach.
  expected_text_mismatch: (r, c) => {
    const [only, ...more] = r.elsewhere;
    if (only === undefined || more.length > 0 || (r.others ?? []).length > 0) return null;
    if (fold(r.blockText).includes(fold(r.expect))) return null;
    if (r.slide === undefined || only.slide !== r.slide) return null;
    if (swap(c.original, only.anchor, only.anchor, true).hits > 0) return null;
    return swapped(c.tool, c.original, r.anchor, only.anchor);
  },
};

export function deckRetry(
  reason: RefusalReason,
  tool: ToolName,
  original: Input,
  labelOf: LabelOf,
): CorrectedCall | null | undefined {
  const rule = RULES[reason.code] as
    | ((r: RefusalReason, c: Ctx) => CorrectedCall | null)
    | undefined;
  return rule === undefined ? undefined : rule(reason, { tool, original, labelOf });
}
