// The PDF's corrected calls, for results/retry.ts's retryFor: only a refusal with exactly one right repair gets
// one. page_shifted, value_format with two readings and quote_ambiguous print every reading under "send one of:"
// and get none, because the choice is the model's. For a batch, the call is the whole batch with the one item
// fixed, so the next call is a copy.
import type { CorrectedCall } from "@agentic-office/tools";
import { foldMap } from "../fold/index.ts";
import type { RefusalReason } from "../refusal.ts";

type Input = Readonly<Record<string, unknown>>;
const isRecord = (v: unknown): v is Input =>
  typeof v === "object" && v !== null && !Array.isArray(v);
const bare = (text: string): string => text.trim().replace(/^\{(.*)\}$/u, "$1");
const folded = (text: string): string => foldMap(text.trim()).folded.toLowerCase();

/** At most one insertion, deletion or substitution apart. */
function oneEdit(a: string, b: string): boolean {
  if (Math.abs(a.length - b.length) > 1) return false;
  let i = 0;
  while (i < a.length && a[i] === b[i]) i++;
  const rest = (x: string, skip: number): string => x.slice(i + skip);
  return rest(a, 1) === rest(b, 1) || rest(a, 1) === rest(b, 0) || rest(a, 0) === rest(b, 1);
}
const near = (sent: string, ...names: readonly string[]): boolean =>
  names.some((n) => oneEdit(folded(sent), folded(n)));

/** The original with each item of `list` whose `key` names `from` changed by `change`; null when none does. */
function swapItem(
  original: Input,
  list: string,
  key: string,
  from: string,
  change: (item: Input) => Input,
): Input | null {
  const items = original[list];
  if (!Array.isArray(items)) return null;
  let hits = 0;
  const out = items.map((x: unknown) => {
    if (!isRecord(x) || typeof x[key] !== "string" || bare(x[key]) !== bare(from)) return x;
    hits++;
    return change(x);
  });
  return hits === 0 ? null : { ...original, [list]: out };
}

/** A reason that carries its one call whole. */
export function pdfWholeCall(reason: RefusalReason): CorrectedCall | null {
  if (reason.code === "value_format")
    return reason.readings.length === 1 ? (reason.readings[0] ?? null) : null;
  if (reason.code === "foreign_note") return reason.reply;
  if (reason.code === "field_names_collide") return reason.withPrefix;
  return null;
}

type Of<K extends RefusalReason["code"]> = Extract<RefusalReason, { readonly code: K }>;
/** The one hit, or undefined when there are none or several. */
const one = <T>(hits: readonly T[]): T | undefined => (hits.length === 1 ? hits[0] : undefined);

/** Each PDF refusal with a one-repair corrected call, and how it repairs the call. */
const PDF_FIXES: {
  readonly [K in RefusalReason["code"]]?: (reason: Of<K>, original: Input) => Input | null;
} = {
  field_not_found: (r, original) => {
    const only = one(r.closest.filter((c) => near(r.given, c.anchor, c.name, c.label ?? "")));
    return only === undefined
      ? null
      : swapItem(original, "fields", "field", r.given, (x) => ({ ...x, field: only.anchor }));
  },
  field_label_not_found: (r, original) => {
    const only = one(r.closest.filter((c) => near(r.label, c.label)));
    return only === undefined
      ? null
      : swapItem(original, "fields", "label", r.label, (x) => ({ ...x, label: only.label }));
  },
  value_not_a_choice: (r, original) => {
    const only = one(r.choices.filter((c) => near(r.sent, c.shown, c.export)));
    return only === undefined
      ? null
      : swapItem(original, "fields", "field", r.field, (x) => ({ ...x, value: only.shown }));
  },
  field_value_mismatch: (r, original) => {
    const only = one(r.holders);
    return only === undefined
      ? null
      : swapItem(original, "fields", "field", r.target, (x) => ({ ...x, field: only.anchor }));
  },
  quote_not_found: (r, original) => {
    const page = one(r.onPages);
    return page === undefined ? null : quoteMoved(original, r.quote, page);
  },
};

/** The corrected input of a PDF write, or null. */
export function pdfCorrected(reason: RefusalReason, original: Input): Input | null {
  const fix = PDF_FIXES[reason.code] as ((r: RefusalReason, o: Input) => Input | null) | undefined;
  return fix === undefined ? null : fix(reason, original);
}

/** Every quote of `text` in the call's items or fixes, sent again on `page`. */
function quoteMoved(original: Input, text: string, page: number): Input | null {
  const move = (q: unknown): unknown =>
    isRecord(q) && q["text"] === text ? { ...q, page: String(page) } : q;
  const each = (x: unknown): unknown =>
    isRecord(x) ? Object.fromEntries(Object.entries(x).map(([k, v]) => [k, move(v)])) : x;
  for (const list of ["items", "fixes"]) {
    const items = original[list];
    if (Array.isArray(items)) return { ...original, [list]: items.map(each) };
  }
  return null;
}

/** stale_target on a fill whose expect still matches the value now: the same call on the current draft. */
export function pdfStale(
  reason: Extract<RefusalReason, { readonly code: "stale_target" }>,
  original: Input,
): Input | null {
  const fields = original["fields"];
  if (!Array.isArray(fields)) return null;
  const expects = fields.flatMap((x: unknown) =>
    isRecord(x) &&
    typeof x["field"] === "string" &&
    bare(x["field"]) === reason.anchor &&
    "expect" in x
      ? [String(x["expect"])]
      : [],
  );
  return expects.length > 0 && expects.every((e) => folded(e) === folded(reason.textNow))
    ? { ...original, base: reason.current }
    : null;
}
