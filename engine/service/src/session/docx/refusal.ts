// What a Word refusal opens in the ledger: the corrected call retryFor gives, the anchor the open refusal names, what
// closes it, and the asked text. A later applied call of its tool on one of the closers closes it.
import type { RefusalFacts, RefusalReason } from "@agentic-office/contracts";
import { retryFor } from "@agentic-office/contracts/results";
import { checkAnchor, type AnchorId } from "@agentic-office/types";

type Input = Readonly<Record<string, unknown>>;

const ANCHOR_KEYS = new Set(["anchor", "section", "from", "within", "like"]);
const bare = (text: string): string => text.trim().replace(/^\{(.*)\}$/u, "$1");

/** Every anchor-like string the input names, at any depth. */
export function anchorsIn(input: unknown): string[] {
  const out: string[] = [];
  const walk = (v: unknown, key: string): void => {
    if (typeof v === "string" && ANCHOR_KEYS.has(key)) out.push(bare(v));
    else if (Array.isArray(v)) for (const x of v) walk(x, key);
    else if (typeof v === "object" && v !== null)
      for (const [k, x] of Object.entries(v)) walk(x, k);
  };
  walk(input, "");
  return out;
}

/** The anchors a refusal names: its own, and every candidate it offers. */
function reasonAnchors(reason: RefusalReason): string[] {
  const out: string[] = [];
  if ("anchor" in reason && typeof reason.anchor === "string") out.push(reason.anchor);
  const lists = [
    reason.code === "anchor_malformed" ? reason.didYouMean : [],
    reason.code === "anchor_not_found" ? reason.candidates : [],
    "elsewhere" in reason ? reason.elsewhere : [],
    reason.code === "text_matches_several" ? reason.candidates : [],
    reason.code === "text_not_found" && reason.closest !== null ? [reason.closest] : [],
  ];
  for (const list of lists) for (const c of list) out.push(c.anchor);
  return out;
}

const text = (v: unknown): string => (typeof v === "string" ? v : "");

function askedOf(input: Input): string {
  const first = (key: string): Input | undefined => {
    const v = input[key];
    return Array.isArray(v) && typeof v[0] === "object" && v[0] !== null
      ? (v[0] as Input)
      : undefined;
  };
  const edit = first("edits");
  if (edit !== undefined) return `"${text(edit["expect"])}" → "${text(edit["replace"])}"`;
  const block = first("blocks");
  if (block !== undefined) return `insert "${text(block["text"])}"`;
  const target = first("targets");
  if (target !== undefined) return `delete "${text(target["expect"])}"`;
  if (Array.isArray(input["ops"])) return `revert ops ${input["ops"].join(", ")}`;
  return JSON.stringify(input).slice(0, 80);
}

export function refusalFacts(
  reason: RefusalReason,
  tool: `${string}.${string}`,
  original: Input,
): RefusalFacts {
  const corrected = retryFor(reason, tool, original);
  const named = reasonAnchors(reason);
  const targets = anchorsIn(original);
  // An input's anchor string is the model's text: only one in an anchor's shape, a typo of its check character
  // included, is the open refusal's anchor, which the ledger's schema holds to that shape.
  const anchor =
    [...named, ...targets].find((a): a is AnchorId => {
      const parsed = checkAnchor(a);
      return parsed.ok || parsed.reason === "bad_check_char";
    }) ?? null;
  const ops = [
    ...(Array.isArray(original["ops"]) ? original["ops"] : []),
    ...(reason.code === "revert_blocked" ? reason.dependents : []),
  ];
  const closers = [
    ...named,
    ...targets,
    ...(corrected === null ? [] : anchorsIn(corrected.input)),
    ...ops.map((o) => `op:${String(o)}`),
  ];
  return { corrected, anchor, closers, asked: askedOf(original) };
}
