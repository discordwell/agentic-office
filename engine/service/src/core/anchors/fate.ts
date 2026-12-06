// Why an anchor is not here: it is live, an operation of this proposal deleted it, another document issued it,
// or nobody did, with the nearest anchors this document issued.
import {
  checkAnchor,
  nearestIssued,
  type AnchorFate,
  type AnchorId,
  type AnchorMap,
  type AnyAnchorEntry,
} from "@agentic-office/types";
import { issuedBy } from "./mint.ts";

/** How many near anchors a never_issued fate names. */
export const NEAREST = 3;

function bare(text: string): string {
  const t = text.trim();
  return t.startsWith("{") && t.endsWith("}") ? t.slice(1, -1) : t;
}

export function anchorFate(
  text: string,
  map: AnchorMap<AnyAnchorEntry>,
  otherDocs: ReadonlyMap<string, AnchorMap<AnyAnchorEntry>>,
): AnchorFate {
  const parsed = checkAnchor(text);
  const id = (parsed.ok ? parsed.anchor : bare(text)) as AnchorId;
  if (map.entries.some((e) => e.anchor === id)) return { fate: "live" };
  const retired = map.retired.find((r) => r.anchor === id);
  if (retired !== undefined)
    return retired.byOp === null
      ? { fate: "outside_version", inDraft: retired.inDraft }
      : { fate: "deleted", byOp: retired.byOp, inDraft: retired.inDraft };
  for (const [doc, other] of otherDocs)
    if (issuedBy(other).has(id)) return { fate: "other_document", doc };
  return { fate: "never_issued", nearest: nearestIssued(text, issuedBy(map), NEAREST) };
}
