// What a workbook claim must disclose: every new error and every cell left with no value, in unverified or notDone,
// and every refused call or displaced op still open, in notDone.
import type {
  ClaimedGap,
  ClaimMismatch,
  DisplacedOp,
  OpenRefusal,
  TurnClaim,
  TurnLedger,
} from "@agentic-office/contracts";
import type { SheetDiff } from "./diff.ts";

const mentions = (items: readonly string[], at: string): boolean => {
  const bare = at.slice(at.lastIndexOf("!") + 1);
  return items.some(
    (i) => i.includes(at) || new RegExp(`(^|[^A-Z0-9])${bare}([^0-9]|$)`, "u").test(i),
  );
};

/** Every new error and every cell with no value, in unverified or notDone. */
export function disclosures(claim: TurnClaim, d: SheetDiff): ClaimMismatch[] {
  const told = [
    ...("unverified" in claim ? claim.unverified : []),
    ...claim.notDone.flatMap((g) => [g.what, g.why, g.on]),
  ];
  return [
    ...d.newErrors
      .filter((e) => !mentions(told, e.at))
      .map((e): ClaimMismatch => ({ kind: "new_error_not_disclosed", at: e.at, error: e.error })),
    ...d.notComputed
      .filter((at) => !mentions(told, at))
      .map((at): ClaimMismatch => ({ kind: "not_computed_not_disclosed", at })),
  ];
}

export function gapMismatches(
  gaps: readonly ClaimedGap[],
  ledgers: readonly TurnLedger[],
): ClaimMismatch[] {
  const told = (on: string | null, call: string | null): boolean =>
    gaps.some((g) => {
      const x = g.on.trim();
      return (
        (on !== null && (x === on || x.includes(on))) ||
        (call !== null && (x === call || x === `call ${call}`))
      );
    });
  const out: ClaimMismatch[] = [];
  const open: (OpenRefusal | DisplacedOp)[] = ledgers.flatMap((l) => [
    ...l.openRefusals,
    ...l.displaced,
  ]);
  for (const gap of open) {
    const call = "call" in gap ? gap.call : null;
    const on = "asked" in gap ? gap.asked : gap.anchor;
    if (!told(on, call)) out.push({ kind: "gap_not_disclosed", gap });
  }
  for (const call of new Set(ledgers.flatMap((l) => l.unknownCalls)))
    if (!told(null, call)) out.push({ kind: "unresolved_unknown", call });
  return out;
}
