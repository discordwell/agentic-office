// Word's session: the turn kernel (kernel/) over Word's FormatCore (docx/core.ts), with Word's reads. A change comes as
// a batch of operations, by apply; calls run one at a time, in the order they arrive, through the kernel's queue.
import type { DocSession, DocSessionDeps } from "@agentic-office/contracts";
import type { SessionId, ToolActor, TurnId } from "@agentic-office/types";
import { wordCore } from "./docx/core.ts";
import type { WordParts } from "./docx/types.ts";
import { documents } from "./kernel/docs.ts";
import { openKernel } from "./kernel/kernel.ts";
import { checkOf, outlineOf, readOf, storiesOf } from "./reads.ts";
import { WORD_LOOK } from "./docx/render.ts";
import { renderOf } from "./render.ts";

export function openDocSession(
  deps: DocSessionDeps,
  session: SessionId,
  turn: TurnId,
  actor: ToolActor,
): DocSession {
  const k = openKernel<WordParts>(deps, [wordCore(deps)], session, turn, actor);
  return {
    session,
    turn,
    actor,
    documents: () => k.serial((s) => documents(s)),
    outline: (input, call) => k.serial((s) => outlineOf(s, input, call)),
    protectedParts: (file) => deps.policy.protectedParts(file),
    read: (input, call) => k.serial((s) => readOf(s, input, call)),
    stories: (doc) => k.serial((s) => storiesOf(s, doc)),
    apply: (doc, batch, call) => k.apply(doc, batch, call),
    trial: (doc, batches, call) => k.trial(doc, batches, call),
    check: (input, call) => k.serial((s) => checkOf(s, input, call)),
    render: (input, call, o) => k.serial((s) => renderOf(s, input, call, o, WORD_LOOK)),
    finish: (input, call) => k.finish(input, call),
    clientUnknown: (call, cause) => k.clientUnknown(call, cause),
    turnCheck: () => k.turnCheck(),
    closeTurn: (why) => k.closeTurn(why),
    drafts: () => k.drafts(),
    states: () => k.states().map((s) => s.doc),
  };
}
