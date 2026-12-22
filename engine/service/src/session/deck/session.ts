// A deck session: the turn kernel over the deck's FormatCore, with deck.read, doc.search, deck.render, doc.check and
// doc.create in the kernel's queue. The deck tools, the shared text tools and doc.create are served; doc.revert is a
// write of this core, doc.finish the kernel's claim over its drafts. A session that also holds a Word file or a
// workbook holds every core in one kernel (session/mixed.ts), so its turn, ledger and claim are one.
import type {
  CloseReason,
  DeckApplied,
  DeckCheckReport,
  RefusalFacts,
  DeckBatch,
  DeckRenderOutput,
  DocSession,
  DocSessionDeps,
  FinishResult,
  Refused,
  TurnStatement,
} from "@agentic-office/contracts";
import type { RenderAsk, RenderDrawn } from "@agentic-office/contracts/render";
import type { CallId, FileId, SessionId, ToolActor, TurnId } from "@agentic-office/types";
import { openKernel, type Kernel } from "../kernel/kernel.ts";
import { renderOf } from "../render.ts";
import { deckCore } from "./core.ts";
import { DECK_FIELDS } from "./fields.ts";
import { DECK_LOOK } from "./render.ts";
import { createDeckOf, type DeckCreated } from "./create.ts";
import { deckClaimFix } from "./fix.ts";
import {
  deckCheckOf,
  deckReadOf,
  deckRenderOf,
  deckSearchOf,
  type CallRenderer,
  type DeckFound,
  type DeckIconsRead,
  type DeckRead,
} from "./reads.ts";
import type { DeckParts, DeckTool } from "./types.ts";

type CorrectedCall = NonNullable<RefusalFacts["corrected"]>;

export interface DeckSession {
  readonly session: SessionId;
  readonly turn: TurnId;
  readonly actor: ToolActor;
  read(
    input: unknown,
    call: CallId,
    render: CallRenderer,
  ): Promise<DeckRead | DeckIconsRead | Refused>;
  search(input: unknown, call: CallId, render: CallRenderer): Promise<DeckFound | Refused>;
  render(input: unknown, call: CallId): Promise<DeckRenderOutput | Refused>;
  /** doc.render: the deck's slides drawn by the host's converter, with their layout notes. */
  docRender(input: unknown, call: CallId, o: RenderAsk): Promise<RenderDrawn | Refused>;
  write(tool: DeckTool, input: unknown, call: CallId): Promise<DeckApplied | Refused>;
  /** A batch already in the core's terms, at draft `batch.base`: the same one write path, as a replay sends it. */
  apply(
    doc: FileId,
    batch: DeckBatch,
    call: CallId,
  ): Promise<{ readonly result: DeckApplied | Refused; readonly draft: number }>;
  check(input: unknown, call: CallId): Promise<DeckCheckReport | Refused>;
  /** doc.create: a new deck from the core's starter, its draft opened, with its first read and the text of both. */
  create(input: unknown, call: CallId, render: CallRenderer): Promise<DeckCreated | Refused>;
  /** The kernel's finish, and for a claim not accepted, the claim the drafts support, as a call to send back. */
  finish(
    input: unknown,
    call: CallId,
  ): Promise<{ readonly result: FinishResult; readonly fix: CorrectedCall | null }>;
  clientUnknown: DocSession["clientUnknown"];
  turnCheck: DocSession["turnCheck"];
  closeTurn(why: CloseReason): Promise<TurnStatement>;
  drafts: DocSession["drafts"];
}

/** The tool each op but a slide op is sent with; an op not listed is doc.edit's. */
const TOOL_OF: Readonly<Partial<Record<DeckBatch["ops"][number]["op"], DeckTool>>> = {
  place: "deck.place",
  add_table: "deck.table",
  edit_table: "deck.table",
  add_shapes: "deck.shapes",
  add_drawing: "deck.shapes",
  connect: "deck.shapes",
  add_picture: "deck.picture",
  replace_picture: "deck.picture",
  add_master_picture: "deck.picture",
  edit_master_piece: "deck.picture",
  set_drawn_picture: "deck.picture",
  set_drawn_words: "deck.picture",
  chart_data: "deck.chart",
  add_chart: "deck.chart",
  chart_look: "deck.chart",
  set_look: "deck.style",
  match: "deck.style",
  set_theme: "deck.style",
  set_file: "deck.style",
  set_footers: "deck.style",
  set_level: "deck.bullets",
  move_bullets: "deck.bullets",
  insert_paragraphs: "doc.insert",
  delete_units: "doc.delete",
  deck_format_runs: "doc.format",
};

/** The tool a typed batch is sent as, by its first op: what its refusal names. */
function toolOfOps(batch: DeckBatch): DeckTool {
  const op = batch.ops[0]?.op ?? "replace_words";
  if (
    op.endsWith("_slide") ||
    op === "apply_layout" ||
    op === "add_placeholder" ||
    op.startsWith("section_")
  )
    return "deck.slides";
  return TOOL_OF[op] ?? "doc.edit";
}

/** The deck's doors on a kernel that holds its core, alone or beside Word's. */
export function deckDoors(
  k: Kernel<DeckParts>,
  session: SessionId,
  turn: TurnId,
  actor: ToolActor,
): DeckSession {
  return {
    session,
    turn,
    actor,
    read: (input, call, render) => k.serial((s) => deckReadOf(s, input, call, render)),
    search: (input, call, render) => k.serial((s) => deckSearchOf(s, input, call, render)),
    render: (input, call) => k.serial((s) => deckRenderOf(s, input, call)),
    docRender: (input, call, o) =>
      k.serial((s) => renderOf(s, input, call, o, DECK_LOOK, DECK_FIELDS)),
    write: (tool, input, call) => k.write(tool, input, call),
    apply: (doc, batch, call) =>
      k.apply(doc, { tool: toolOfOps(batch), batch, revert: null, input: {} }, call),
    check: (input, call) => k.serial((s) => deckCheckOf(s, input, call)),
    create: (input, call, render) => k.serial((s) => createDeckOf(s, input, call, render)),
    async finish(input, call) {
      const result = await k.finish(input, call);
      const judged = !result.accepted && !("notJudged" in result) && !("invalid" in result);
      return { result, fix: judged ? await k.serial(async (s) => deckClaimFix(s, input)) : null };
    },
    clientUnknown: (call, cause) => k.clientUnknown(call, cause),
    turnCheck: () => k.turnCheck(),
    closeTurn: (why) => k.closeTurn(why),
    drafts: () => k.drafts(),
  };
}

export function openDeckSession(
  deps: DocSessionDeps,
  session: SessionId,
  turn: TurnId,
  actor: ToolActor,
): DeckSession {
  return deckDoors(
    openKernel<DeckParts>(deps, [deckCore(deps)], session, turn, actor),
    session,
    turn,
    actor,
  );
}
