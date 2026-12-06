// What the deck's input parsers share: an input issue with its path, an anchor checked for its grammar, and a length
// converted, each failure as the invalid_input or anchor_malformed refusal it is. A parse either gives the op or throws
// one of these refusals, which parse.ts returns.
import type {
  DeckNote,
  InputIssue,
  RefusalReason,
  SessionAttachments,
} from "@agentic-office/contracts";
import type { AnchorId, Emu } from "@agentic-office/types";
import { deckAnchor } from "./anchors.ts";
import { lengthOf } from "./lengths.ts";
import type { DeckDraft } from "./types.ts";

/** A parse that cannot go on: its refusal, nothing written. */
export class Refusal extends Error {
  readonly reason: RefusalReason;
  constructor(reason: RefusalReason) {
    super(reason.code);
    this.reason = reason;
  }
}

export interface ParseKit {
  readonly state: DeckDraft;
  readonly notes: DeckNote[];
  readonly attachments: SessionAttachments;
}

export function issue(path: string, problem: string, expected: string): Refusal {
  const i: InputIssue = { path, problem, expected, didYouMean: null };
  return new Refusal({ code: "invalid_input", issues: [i] });
}

export function anchorOf(k: ParseKit, text: string): AnchorId {
  const r = deckAnchor(k.state, text);
  if (!r.ok) throw new Refusal(r.reason);
  return r.anchor;
}

export function lengthAt(k: ParseKit, value: number | string, path: string): Emu {
  const r = lengthOf(value, path);
  if (!r.ok) throw new Refusal({ code: "invalid_input", issues: [r.issue] });
  if (r.note !== null) k.notes.push(r.note);
  return r.emu;
}

/** A required field of an op, or invalid_input naming it. */
export function need<T>(value: T | undefined, path: string, what: string): T {
  if (value === undefined) throw issue(path, "missing", what);
  return value;
}
