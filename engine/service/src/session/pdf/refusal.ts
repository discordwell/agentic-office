// What a PDF refusal opens in the ledger: the one corrected call retryFor gives, the field it names (the reason's
// own, else the call's first), and what closes it: a later applied call of its tool, or of the tool its corrected
// call names, on one of the fields the call, the reason or the corrected call names. A revert's are its ops.
import type { RefusalFacts, RefusalReason } from "@agentic-office/contracts";
import { retryFor } from "@agentic-office/contracts/results";
import { checkAnchor, type AnchorId } from "@agentic-office/types";

type Input = Readonly<Record<string, unknown>>;
const isRecord = (v: unknown): v is Input =>
  typeof v === "object" && v !== null && !Array.isArray(v);

/** The anchors a call names in its items' `field`. */
function fieldsOf(input: Input): AnchorId[] {
  const items = Array.isArray(input["fields"]) ? (input["fields"] as unknown[]) : [];
  return items.flatMap((x) => {
    if (!isRecord(x) || typeof x["field"] !== "string") return [];
    const a = checkAnchor(x["field"].trim().replace(/^\{(.*)\}$/u, "$1"));
    return a.ok ? [a.anchor] : [];
  });
}

/** What a quote names as a target, the same in a refusal's call and in an applied note's op (core.ts). */
export const quoteTarget = (text: string): string =>
  `quote:${text.replace(/\s+/gu, " ").trim().toLowerCase()}`;

/**
 * What an annotate call's items name: each note's field, each note it changes or removes, and each quote, so the
 * call that lands the same notes closes its refusal.
 */
function itemsOf(input: Input): string[] {
  const items = Array.isArray(input["items"]) ? (input["items"] as unknown[]) : [];
  return items.flatMap((x) => {
    if (!isRecord(x)) return [];
    const anchors = [x["field"], x["change"], x["remove"]].flatMap((v) => {
      if (typeof v !== "string") return [];
      const a = checkAnchor(v.trim().replace(/^\{(.*)\}$/u, "$1"));
      return a.ok ? [a.anchor] : [];
    });
    const at = x["at"];
    const quote = isRecord(at) && typeof at["text"] === "string" ? [quoteTarget(at["text"])] : [];
    return [...anchors, ...quote];
  });
}

/** The fields a reason names: its own field or target, a holder, a candidate or a match. */
function reasonFields(reason: RefusalReason): AnchorId[] {
  const r = reason as Readonly<Record<string, unknown>>;
  const one = [r["field"], r["anchor"], r["target"]].flatMap((v) => {
    if (typeof v !== "string") return [];
    const a = checkAnchor(v);
    return a.ok ? [a.anchor] : [];
  });
  const lists = ["holders", "closest", "matches"].flatMap((k) =>
    Array.isArray(r[k]) ? (r[k] as unknown[]) : [],
  );
  const listed = lists.flatMap((x) => {
    if (!isRecord(x) || typeof x["anchor"] !== "string") return [];
    const a = checkAnchor(x["anchor"]);
    return a.ok ? [a.anchor] : [];
  });
  return [...one, ...listed];
}

/** A fill item's keys in the order a person reads it: the field, what was read there, the new value. */
const ITEM_ORDER = ["field", "label", "expect", "value"];
function ordered(c: RefusalFacts["corrected"]): RefusalFacts["corrected"] {
  if (c === null || !Array.isArray(c.input["fields"])) return c;
  const fields = (c.input["fields"] as unknown[]).map((x) => {
    if (!isRecord(x)) return x;
    const keys = [
      ...ITEM_ORDER.filter((k) => k in x),
      ...Object.keys(x).filter((k) => !ITEM_ORDER.includes(k)),
    ];
    return Object.fromEntries(keys.map((k) => [k, x[k]]));
  });
  return { ...c, input: { ...c.input, fields } };
}

export function pdfRefusalFacts(
  reason: RefusalReason,
  tool: `${string}.${string}`,
  input: Input,
): RefusalFacts {
  const corrected = ordered(retryFor(reason, tool, input));
  const named = fieldsOf(input);
  const noted = itemsOf(input);
  const own = reasonFields(reason);
  const fixed = corrected === null ? [] : fieldsOf(corrected.input);
  const ops = reason.code === "revert_blocked" ? reason.dependents.map((d) => `op:${d}`) : [];
  const revert =
    tool === "doc.revert" && Array.isArray(input["ops"])
      ? (input["ops"] as unknown[]).map((o) => `op:${String(o)}`)
      : [];
  const anchor = own[0] ?? named[0] ?? null;
  return {
    corrected,
    anchor,
    closers: [...new Set<string>([...named, ...noted, ...own, ...fixed, ...ops, ...revert])],
    tools: corrected === null || corrected.tool === tool ? [] : [corrected.tool],
    asked:
      named
        .slice(0, 3)
        .map((a) => `{${a}}`)
        .join(", ") || tool,
  };
}
