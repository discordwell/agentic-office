// A refusal as the kernel returns it: nothing written, the current draft and ledger, the next step from NEXT_STEP
// unless the format has the exact corrected call. A write tool's refusal opens in the ledger unless it is no_change
// or turn_closed, or it resolves no document; a read tool's never does, since it asked for no change. A trial opens
// none.
import {
  NEXT_STEP,
  type OpenRefusal,
  type RefusalReason,
  type Refused,
} from "@agentic-office/contracts";
import type { CallId } from "@agentic-office/types";
import { coreForTool } from "./cores.ts";
import { ledgerOf, type Draft, type KernelState, type Parts } from "./state.ts";

type Tool = OpenRefusal["tool"];
type Input = Readonly<Record<string, unknown>>;

/** invalid_input on a document that does not resolve has doc null, so it never opens either. */
const NEVER_OPEN = new Set<RefusalReason["code"]>([
  "no_change",
  "turn_closed",
  "document_not_found",
]);
/** The formats whose session serves doc.create. */
const CREATES: ReadonlySet<string> = new Set(["docx", "xlsx", "pptx"]);

/** The refusal; `opens` false: a trial's, which records nothing. */
export async function refuse<X extends Parts>(
  s: KernelState<X>,
  doc: Draft<X> | null,
  call: CallId,
  tool: Tool,
  reason: RefusalReason,
  original: Input,
  opens = true,
): Promise<Refused> {
  const core = doc?.core ?? coreForTool(s, tool);
  const facts = core.refusal(reason, tool, original);
  const corrected = facts.corrected;
  if (opens && doc !== null && core.writes.includes(tool) && !NEVER_OPEN.has(reason.code)) {
    const open: OpenRefusal = {
      call,
      tool,
      code: reason.code,
      anchor: facts.anchor,
      asked: facts.asked,
    };
    const tools = new Set([tool, ...(facts.tools ?? [])]);
    doc.refusals.push({ open, closers: new Set(facts.closers), tools, closed: false });
    await s.deps.sidecar.appendJournal(doc.proposal, {
      kind: "refused",
      call,
      tool,
      reason: reason.code,
      anchor: facts.anchor,
      asked: open.asked,
    });
  }
  const base = {
    outcome: "refused" as const,
    written: false as const,
    call,
    draft: doc?.draft ?? ledgerOf(s, null).draft,
    reason,
    changedSinceBase: doc === null ? [] : [...doc.changedSinceBase],
    turn: ledgerOf(s, doc),
  };
  // A session that holds no document has no candidate to choose: doc.create makes one where the session serves it,
  // Word's, a workbook's and a deck's; any other session asks the user for the file.
  const none = reason.code === "document_not_found" && reason.candidates.length === 0;
  const empty = s.cores.some((c) => CREATES.has(c.format)) ? "create_document" : "ask_user";
  return corrected === null
    ? { ...base, next: none ? empty : NEXT_STEP[reason.code], sendInstead: null }
    : { ...base, next: "send_corrected_call", sendInstead: corrected };
}
