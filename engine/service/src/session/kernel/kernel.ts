// The format-neutral turn kernel: one FormatCore per format the session serves, under the draft and turn
// state machine with the one write path; each draft is its own format's. Calls run one at a time, in the order they
// arrive, so a late answer, a repeat and a kill see one consistent draft and the turn closes once. A format's own tools
// run in the same queue through `serial`.
import type {
  CloseReason,
  DocSession,
  DocSessionDeps,
  DocTurnCheck,
  FinishResult,
  Refused,
  TurnStatement,
} from "@agentic-office/contracts";
import type {
  CallId,
  DraftRev,
  FileId,
  SessionId,
  ToolActor,
  TurnId,
} from "@agentic-office/types";
import { closeTurn } from "./close.ts";
import { applyTyped, parseWrite, trial, trialWrite, write } from "./doors.ts";
import { finishOf, turnCheckOf } from "./finish.ts";
import type { CoreOf, KernelState, Parts } from "./state.ts";
import type { Answer, Applied, WriteCall } from "./write.ts";

export interface Kernel<X extends Parts> {
  write(tool: WriteCall<X>["tool"], input: unknown, call: CallId): Promise<Applied<X> | Refused>;
  /** A write tool's call in the format's terms, as write parses it; nothing is applied. */
  parse(tool: WriteCall<X>["tool"], input: unknown, call: CallId): Promise<X["batch"] | Refused>;
  /** `op`: the op of the batch a refusal is about, when the format's apply named one. */
  apply(
    doc: FileId,
    batch: X["batch"],
    call: CallId,
  ): Promise<Answer<X> & { readonly draft: DraftRev }>;
  trial(
    doc: FileId,
    batches: readonly X["batch"][],
    call: CallId,
  ): Promise<readonly (Applied<X> | Refused)[]>;
  /** A write tool's call, parsed as write parses it, tried as trial tries a batch: nothing is stored. */
  trialWrite(
    tool: WriteCall<X>["tool"],
    input: unknown,
    call: CallId,
  ): Promise<Applied<X> | Refused>;
  finish(input: unknown, call: CallId): Promise<FinishResult>;
  clientUnknown(call: CallId, cause: Parameters<DocSession["clientUnknown"]>[1]): Promise<void>;
  turnCheck(): Promise<DocTurnCheck>;
  closeTurn(why: CloseReason): Promise<TurnStatement>;
  drafts(): readonly {
    readonly file: FileId;
    readonly draft: DraftRev;
    readonly opened: DraftRev;
    save(): Uint8Array;
    saveBase(): Uint8Array;
  }[];
  /** Each document as its last write left it. */
  states(): readonly X["state"][];
  /** Runs a format's own tool in the call queue, on the kernel's state. */
  serial<T>(run: (s: KernelState<X>) => Promise<T>): Promise<T>;
}

export function openKernel<X extends Parts>(
  deps: DocSessionDeps,
  cores: readonly CoreOf<X>[],
  session: SessionId,
  turn: TurnId,
  actor: ToolActor,
): Kernel<X> {
  const s: KernelState<X> = {
    deps,
    cores,
    session,
    turn,
    actor,
    docs: new Map(),
    made: new Set(),
    list: null,
    calls: new Map(),
    unknown: [],
    seq: 0,
    attempts: [],
    unjudged: [],
    searchedAbsent: false,
    repairRound: false,
    closed: null,
    reopened: false,
    commits: [],
  };
  let queue: Promise<unknown> = Promise.resolve();
  const serial = <T>(run: (k: KernelState<X>) => Promise<T>): Promise<T> => {
    const next = queue.then(
      () => run(s),
      () => run(s),
    );
    queue = next.catch(() => undefined);
    return next;
  };
  return {
    write: (tool, input, call) => serial((k) => write(k, tool, input, call)),
    parse: (tool, input, call) =>
      serial(async (k) => {
        const p = await parseWrite(k, tool, input, call);
        return "outcome" in p ? p : p.batch;
      }),
    apply: (doc, batch, call) => serial((k) => applyTyped(k, doc, batch, call)),
    trial: (doc, batches, call) => serial((k) => trial(k, doc, batches, call)),
    trialWrite: (tool, input, call) => serial((k) => trialWrite(k, tool, input, call)),
    finish: (input, call) => serial((k) => finishOf(k, input, call)),
    clientUnknown: (call, cause) =>
      serial(async (k) => {
        k.unknown.push({ call, seq: k.calls.get(call)?.seq ?? ++k.seq });
        const file = k.calls.get(call)?.file ?? null;
        for (const doc of k.docs.values())
          if (file === null || doc.file === file)
            await deps.sidecar.appendJournal(doc.proposal, { kind: "client_unknown", call, cause });
      }),
    turnCheck: () => serial((k) => turnCheckOf(k)),
    closeTurn: (why) => serial((k) => closeTurn(k, why, null)),
    drafts: () =>
      [...s.docs.values()].map((d) => ({
        file: d.file,
        draft: d.draft,
        opened: d.opened,
        save: () => d.core.save(d.state),
        saveBase: () => d.core.save(d.base),
      })),
    states: () => [...s.docs.values()].map((d) => d.state),
    serial,
  };
}
