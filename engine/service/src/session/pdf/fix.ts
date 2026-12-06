// The claim the drafts support, as a doc.finish call the model can send back: each field a fill of the turn changed
// by its anchor with its value as the form view shows it, which the claims check accepts as it stands; each field a
// script computes from a changed field in unverified; every open refusal, displaced op and unanswered call in
// notDone. Each draft gives its part by its own core (kernel/supported.ts).
import type { PdfViewSwitches, RefusalFacts } from "@agentic-office/contracts";
import { notComputedBy } from "../../core/pdf/card/index.ts";
import { viewName } from "../../core/pdf/projection/index.ts";
import type { KernelState, Parts } from "../kernel/state.ts";
import { supportedOf } from "../kernel/supported.ts";
import { changesOf } from "./claims.ts";
import type { PdfView } from "./types.ts";

type Input = Readonly<Record<string, unknown>>;
type CorrectedCall = NonNullable<RefusalFacts["corrected"]>;
const isRecord = (v: unknown): v is Input =>
  typeof v === "object" && v !== null && !Array.isArray(v);
const bare = (a: string): string => a.trim().replace(/^\{(.*)\}$/u, "$1");

function summaryOf(sent: unknown, anchor: string): string {
  const changes =
    isRecord(sent) && Array.isArray(sent["changes"]) ? (sent["changes"] as unknown[]) : [];
  for (const c of changes)
    if (
      isRecord(c) &&
      typeof c["anchor"] === "string" &&
      typeof c["summary"] === "string" &&
      bare(c["anchor"]) === anchor
    )
      return c["summary"];
  return "filled";
}

export interface ClaimParts {
  readonly changes: { anchor: string; now: string; summary: string }[];
  readonly unverified: readonly string[];
  readonly notDone: readonly { what: string; why: string; on: string }[];
}

/** Each field a script computes from a field the turn changed, as unverified names it: the PDF core's `unverified`. */
export function pdfUnverified(view: PdfView, arm: PdfViewSwitches): string[] {
  const touched = new Set(changesOf(view, arm).map((x) => x.field.anchor));
  return notComputedBy(view.state.model, touched).map(
    (f) => `{${f.anchor}} ${viewName(f, arm)}: a script computes it, and it was not run here`,
  );
}

/** Each document's part of the claim the drafts support (kernel/supported.ts), with the summaries the claim gave. */
export function claimParts<X extends Parts>(s: KernelState<X>, sent: unknown): ClaimParts {
  const supported = supportedOf(s);
  return {
    changes: supported.changes.map((c) => ({
      anchor: c.anchor,
      now: c.now ?? "",
      summary: summaryOf(sent, c.anchor),
    })),
    unverified: supported.unverified,
    notDone: supported.notDone,
  };
}

export function pdfClaimFix<X extends Parts>(s: KernelState<X>, sent: unknown): CorrectedCall {
  const p = claimParts(s, sent);
  const input: Record<string, unknown> =
    p.changes.length > 0
      ? { outcome: "edited", changes: p.changes }
      : { outcome: "no_change", why: "already_satisfied" };
  if (p.unverified.length > 0) input["unverified"] = p.unverified;
  if (p.notDone.length > 0) input["notDone"] = p.notDone;
  return { tool: "doc.finish", input };
}
