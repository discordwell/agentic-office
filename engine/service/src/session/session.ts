// Word's session: the turn kernel (kernel/) over Word's FormatCore (docx/core.ts), with Word's reads. Calls run
// one at a time, in the order they arrive, through the kernel's queue.
import type { DocSession, DocSessionDeps, OpBatch } from "@agentic-office/contracts";
import type { SessionId, ToolActor, TurnId } from "@agentic-office/types";
import { compareOf } from "./compare.ts";
import { createOf } from "./create.ts";
import { wordCore } from "./docx/core.ts";
import type { WordParts } from "./docx/types.ts";
import { write } from "./kernel/doors.ts";
import { openKernel, type Kernel } from "./kernel/kernel.ts";
import { checkOf, outlineOf, readOf, searchOf } from "./reads.ts";
import { WORD_LOOK } from "./docx/render.ts";
import { renderOf } from "./render.ts";
import { reviewOf } from "./review.ts";

export function openDocSession(
  deps: DocSessionDeps,
  session: SessionId,
  turn: TurnId,
  actor: ToolActor,
): DocSession {
  return wordDoors(
    openKernel<WordParts>(deps, [wordCore(deps)], session, turn, actor),
    session,
    turn,
    actor,
  );
}

/** Word's doors on a kernel that holds its core, alone or beside other formats' cores (mixed.ts). */
export function wordDoors(
  k: Kernel<WordParts>,
  session: SessionId,
  turn: TurnId,
  actor: ToolActor,
): DocSession {
  const typed = (batch: OpBatch) => ({ batch });
  return {
    session,
    turn,
    actor,
    outline: (input, call) => k.serial((s) => outlineOf(s, input, call)),
    read: (input, call) => k.serial((s) => readOf(s, input, call)),
    search: (input, call) => k.serial((s) => searchOf(s, input, call)),
    write: (tool, input, call) => k.write(tool, input, call),
    review: (input, call) =>
      k.serial((s) => reviewOf(s, input, call, (raw) => write(s, "doc.review", raw, call))),
    apply: (doc, batch, call) => k.apply(doc, typed(batch), call),
    trial: (doc, batches, call) => k.trial(doc, batches.map(typed), call),
    check: (input, call) => k.serial((s) => checkOf(s, input, call)),
    compare: (input, call) => k.serial((s) => compareOf(s, input, call)),
    create: (input, call) => k.serial((s) => createOf(s, input, call)),
    render: (input, call, o) => k.serial((s) => renderOf(s, input, call, o, WORD_LOOK)),
    finish: (input, call) => k.finish(input, call),
    clientUnknown: (call, cause) => k.clientUnknown(call, cause),
    turnCheck: () => k.turnCheck(),
    closeTurn: (why) => k.closeTurn(why),
    drafts: () => k.drafts(),
  };
}
