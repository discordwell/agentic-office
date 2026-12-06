// What a deck refusal opens in the ledger: the one corrected call retryFor gives, the anchors it names (its own, its
// candidates, every option's, the call's and the corrected call's), and the tools whose applied call closes it: its
// own, the tool it named, and each option's. A later applied call of one of those tools that targets one of those
// anchors closes it, so a refusal that sends the agent to another tool closes when it is obeyed.
import type { RefusalFacts, RefusalReason } from "@agentic-office/contracts";
import { deckRetry, retryFor, type LabelOf } from "@agentic-office/contracts/results";
import { checkAnchor } from "@agentic-office/types";
import { FORMAT_ELSEWHERE } from "./parse-text.ts";

type Input = Readonly<Record<string, unknown>>;

/** Every string in a value that is an anchor, braces and all. */
export function anchorsIn(v: unknown, out: Set<string>): void {
  if (typeof v === "string") {
    const a = checkAnchor(v);
    if (a.ok) out.add(a.anchor);
    return;
  }
  if (Array.isArray(v)) for (const x of v) anchorsIn(x, out);
  else if (typeof v === "object" && v !== null) for (const x of Object.values(v)) anchorsIn(x, out);
}

/** The tools a refusal sends the agent to: the one it names, its options', and a format action's deck tool. */
function toolsIn(
  reason: RefusalReason,
  tool: string,
  input: Input,
  corrected: RefusalFacts["corrected"],
): string[] {
  const r = reason as Readonly<Record<string, unknown>>;
  const out = new Set<string>();
  if (typeof r["tool"] === "string") out.add(r["tool"]);
  const options = Array.isArray(r["options"]) ? (r["options"] as { tool?: unknown }[]) : [];
  for (const o of options) if (typeof o.tool === "string") out.add(o.tool);
  if (corrected !== null) out.add(corrected.tool);
  const formats = Array.isArray(input["formats"])
    ? (input["formats"] as { action?: unknown }[])
    : [];
  if (tool === "doc.format" && reason.code === "invalid_input")
    for (const f of formats) {
      const elsewhere = typeof f.action === "string" ? FORMAT_ELSEWHERE[f.action] : undefined;
      if (elsewhere !== undefined) out.add(elsewhere);
    }
  out.delete(tool);
  return [...out];
}

/** Every string a value holds under `key`, at any depth. */
function stringsAt(key: string, v: unknown): string[] {
  if (Array.isArray(v)) return v.flatMap((x) => stringsAt(key, x));
  if (typeof v !== "object" || v === null) return [];
  return Object.entries(v).flatMap(([k, x]) =>
    k === key && typeof x === "string" ? [x] : stringsAt(key, x),
  );
}

/** The classes a call targets, as targets and closers name them: a class write closes a refusal on that class. */
export const classTargets = (v: unknown): string[] =>
  [...new Set(stringsAt("class", v))].map((c) => `class ${c}`);

/** What a call that names no anchor asked about: the classes it targets, else the first words it expects. */
function askedWithout(input: Input, tool: string): string {
  const classes = classTargets(input);
  return classes.length > 0 ? classes.join(", ") : (stringsAt("expect", input)[0] ?? tool);
}

export function deckRefusalFacts(
  reason: RefusalReason,
  tool: `${string}.${string}`,
  input: Input,
  labelOf: LabelOf,
): RefusalFacts {
  const deck = deckRetry(reason, tool, input, labelOf);
  const corrected = deck === undefined ? retryFor(reason, tool, input) : deck;
  const named = new Set<string>();
  anchorsIn(input, named);
  const own = new Set<string>(classTargets(reason));
  anchorsIn(reason, own);
  const fixed = new Set<string>(classTargets(input));
  if (corrected !== null) {
    anchorsIn(corrected.input, fixed);
    for (const c of classTargets(corrected.input)) fixed.add(c);
  }
  const r = reason as Readonly<Record<string, unknown>>;
  const anchor =
    typeof r["anchor"] === "string" && checkAnchor(r["anchor"]).ok
      ? r["anchor"]
      : ([...named][0] ?? null);
  const ops = reason.code === "revert_blocked" ? reason.dependents.map((d) => `op:${d}`) : [];
  const revert =
    Array.isArray(input["ops"]) && tool === "doc.revert"
      ? (input["ops"] as unknown[]).map((o) => `op:${String(o)}`)
      : [];
  return {
    corrected,
    anchor: anchor as RefusalFacts["anchor"],
    closers: [...new Set([...named, ...own, ...fixed, ...ops, ...revert])],
    tools: toolsIn(reason, tool, input, corrected),
    asked:
      [...named]
        .slice(0, 3)
        .map((a) => `{${a}}`)
        .join(", ") || askedWithout(input, tool),
  };
}
